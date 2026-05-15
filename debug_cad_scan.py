import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent
SRC_PATH = PROJECT_ROOT / "src"
if str(SRC_PATH) not in sys.path:
    sys.path.insert(0, str(SRC_PATH))

from excel2cad.models.cad_handler import CadHandler
from excel2cad.models.config_store import ConfigStore
from excel2cad.utils.threading_utils import run_with_com


def safe_get(obj, attr, default=None):
    try:
        return getattr(obj, attr)
    except Exception:
        return default


def run_debug():
    cfg = ConfigStore()
    handler = CadHandler()
    target_name = "DB-B1"

    def scan():
        app, doc = handler.connect()
        print("AutoCAD app:", safe_get(app, "Name", "<unknown>"))
        try:
            print("Doc name:", doc.Name)
        except Exception:
            print("Doc name: <unknown>")
        try:
            print("Active layout:", doc.ActiveLayout.Name)
        except Exception:
            print("Active layout: <unknown>")

        identity_tag = cfg.get_identity_tag()
        allowed = cfg.get_panel_block_names()
        print("Identity tag:", identity_tag)
        print("Allowed block names:", allowed)
        print("Target panel name:", target_name)

        spaces = handler._get_spaces(doc)
        print("Spaces found:", len(spaces))

        total_refs = 0
        name_counts = {}
        with_identity = 0

        for index, space in enumerate(spaces):
            count = safe_get(space, "Count", "<no count>")
            print(f"Space[{index}] count: {count}")
            for obj in handler._iter_space_objects(space):
                if safe_get(obj, "ObjectName", "") not in (
                    "AcDbBlockReference",
                    "AcDbMInsertBlock",
                ):
                    continue
                total_refs += 1
                name = handler._get_block_name(obj)
                key = name.lower()
                name_counts[key] = name_counts.get(key, 0) + 1
                if handler._get_attribute_value(obj, identity_tag):
                    with_identity += 1

        top_names = sorted(name_counts.items(), key=lambda item: item[1], reverse=True)[:10]
        print("Total block refs:", total_refs)
        print("Refs with identity tag:", with_identity)
        print("Top block names:", top_names)

        matches = handler.find_blocks_for_sheet(target_name, identity_tag, allowed)
        print("Matched panels:", len(matches))
        for idx, block in enumerate(matches[:3], start=1):
            tags = []
            try:
                attrs = block.GetAttributes()
            except Exception:
                attrs = []
            for attr in attrs:
                try:
                    tags.append(str(attr.TagString).strip())
                except Exception:
                    continue
            print(f"Panel[{idx}] tag count: {len(tags)}")
            print("Tags:", tags)

        try:
            blocks = doc.Blocks
            xref_count = 0
            block_defs = 0
            for block in blocks:
                block_defs += 1
                is_xref = bool(safe_get(block, "IsXRef", False))
                if is_xref:
                    xref_count += 1
            print("Block definitions:", block_defs)
            print("Xref definitions:", xref_count)
        except Exception:
            print("Blocks collection: <unavailable>")

        selection_refs = handler._iter_selection_set(doc)
        print("SelectionSet block refs:", len(selection_refs))

    run_with_com(scan)


if __name__ == "__main__":
    run_debug()
