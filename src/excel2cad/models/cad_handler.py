import time

import comtypes
import pywintypes
import win32com.client

from excel2cad.models.types import BlockInfo, CadStateError


class CadHandler:
    def __init__(self, max_retries: int = 5, retry_delay: float = 0.2) -> None:
        self.max_retries = max_retries
        self.retry_delay = retry_delay

    def _get_active_app(self):
        try:
            return win32com.client.GetActiveObject("AutoCAD.Application")
        except pywintypes.com_error as exc:
            raise CadStateError("AutoCAD COM error. Check AutoCAD installation/version.") from exc
        except Exception as exc:
            raise CadStateError("AutoCAD is not running.") from exc

    def connect(self):
        app = self._get_active_app()
        try:
            doc = app.ActiveDocument
        except pywintypes.com_error as exc:
            raise CadStateError("AutoCAD COM error. Check AutoCAD installation/version.") from exc
        if doc is None:
            raise CadStateError("No active AutoCAD document.")
        return app, doc

    def list_block_infos(self, identity_tag: str, allowed_block_names: list) -> list:
        _, doc = self.connect()
        blocks = []
        index = 1
        refs = self._safe_iter_block_refs(doc)
        refs = self._apply_allowed_filter(refs, allowed_block_names)
        for obj in refs:
            attrs = self._get_attributes_map(obj)
            if not attrs:
                continue

            display_name = attrs.get(identity_tag.strip().upper(), "")
            if not display_name:
                display_name = self._first_identity_like_value(attrs)
            if not display_name:
                continue

            ins = obj.InsertionPoint
            x = float(ins[0]) if ins else 0.0
            y = float(ins[1]) if ins else 0.0
            blocks.append(BlockInfo(index=index, name=display_name, x=x, y=y))
            index += 1
        return blocks

    def _get_attributes(self, block_ref):
        if not getattr(block_ref, "HasAttributes", False):
            return []

        attrs = None
        try:
            attrs = block_ref.GetAttributes()
        except (pywintypes.com_error, comtypes.COMError, KeyError, TypeError):
            attrs = None

        if attrs is None:
            try:
                attrs = block_ref.Attributes
            except (pywintypes.com_error, comtypes.COMError, KeyError, TypeError, AttributeError):
                return []

        return attrs

    def _get_attributes_map(self, block_ref) -> dict:
        attrs = self._get_attributes(block_ref)
        if not attrs:
            return {}

        data = {}
        for attr in attrs:
            try:
                tag = str(attr.TagString).strip().upper()
                if not tag:
                    continue
                data[tag] = str(attr.TextString).strip()
            except (pywintypes.com_error, comtypes.COMError, KeyError, TypeError):
                continue
        return data

    def _first_identity_like_value(self, attrs: dict) -> str:
        for key in ("NAME", "PANEL_NAME", "DB_NAME", "TITLE"):
            value = attrs.get(key)
            if value:
                return value
        for value in attrs.values():
            if value:
                return value
        return ""

    def _safe_iter_block_refs(self, doc):
        last_error = None
        for _ in range(self.max_retries):
            try:
                items = []
                spaces = self._get_spaces(doc)
                for space in spaces:
                    try:
                        for obj in self._iter_space_objects(space):
                            if getattr(obj, "ObjectName", "") in (
                                "AcDbBlockReference",
                                "AcDbMInsertBlock",
                            ):
                                items.append(obj)
                    except (pywintypes.com_error, comtypes.COMError, TypeError):
                        continue
                if items:
                    return items

                selection_items = self._iter_selection_set(doc)
                if selection_items:
                    return selection_items

                return items
            except (pywintypes.com_error, comtypes.COMError) as exc:
                last_error = exc
                time.sleep(self.retry_delay)
        raise CadStateError("AutoCAD is busy. Please retry when it is idle.") from last_error

    def _get_spaces(self, doc) -> list:
        spaces = []
        for attr in ("ModelSpace", "PaperSpace"):
            try:
                spaces.append(getattr(doc, attr))
            except (AttributeError, pywintypes.com_error, comtypes.COMError):
                continue

        try:
            blocks = doc.Blocks
            for name in ("*Model_Space", "*Paper_Space", "ModelSpace", "PaperSpace"):
                try:
                    spaces.append(blocks.Item(name))
                except (pywintypes.com_error, comtypes.COMError, AttributeError):
                    continue
        except (pywintypes.com_error, comtypes.COMError, AttributeError):
            pass

        try:
            spaces.append(doc.ActiveLayout.Block)
        except (pywintypes.com_error, comtypes.COMError, AttributeError):
            pass

        return spaces

    def _iter_space_objects(self, space):
        try:
            for obj in space:
                yield obj
            return
        except TypeError:
            pass

        try:
            count = int(space.Count)
        except (AttributeError, pywintypes.com_error, comtypes.COMError, TypeError):
            return

        for index in range(count):
            try:
                yield space.Item(index)
            except (pywintypes.com_error, comtypes.COMError, TypeError):
                continue

    def _iter_selection_set(self, doc) -> list:
        try:
            selection_sets = doc.SelectionSets
        except (pywintypes.com_error, comtypes.COMError, AttributeError):
            return []

        name = "Excel2Cad_Temp"
        try:
            for item in selection_sets:
                if getattr(item, "Name", "") == name:
                    item.Delete()
        except (pywintypes.com_error, comtypes.COMError, TypeError):
            pass

        try:
            selection = selection_sets.Add(name)
            selection.Select(5, 0, 0, [0], ["INSERT"])
            items = [selection.Item(i) for i in range(selection.Count)]
        except (pywintypes.com_error, comtypes.COMError, TypeError):
            items = []
        finally:
            try:
                selection.Delete()
            except Exception:
                pass

        return items

    def _apply_allowed_filter(self, refs: list, allowed_block_names: list) -> list:
        if not allowed_block_names:
            return refs
        allowed = {item.lower() for item in allowed_block_names}
        matched = [ref for ref in refs if self._get_block_name(ref).lower() in allowed]
        return matched if matched else refs

    def _get_block_name(self, block_ref) -> str:
        try:
            name = block_ref.EffectiveName
        except Exception:
            name = block_ref.Name
        return str(name).strip()
