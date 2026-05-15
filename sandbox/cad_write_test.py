"""AutoCAD table updater (object-oriented).

Modes:
- increment: increase numeric values by 1 in row blocks
- append: append new row block(s) at the end
- both: increment then append

Config via .env:
CAD_TARGET_DWG=...
CAD_ROW_BLOCK=MCB (optional)
CAD_APPEND_ROWS=1
CAD_MODE=increment|append|both
"""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parents[1]


def _load_env_file(env_path: Path) -> None:
    try:
        if not env_path.exists():
            return
        for raw in env_path.read_text(encoding="utf-8").splitlines():
            line = raw.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, value = line.split("=", 1)
            key = key.strip()
            value = value.strip().strip('"').strip("'")
            if key:
                os.environ[key] = value
    except Exception:
        return


_load_env_file(ROOT_DIR / ".env")

TARGET_DWG = Path(os.getenv("CAD_TARGET_DWG", ""))
ROW_BLOCK_NAME = os.getenv("CAD_ROW_BLOCK", "")
try:
    APPEND_ROWS = max(1, int(os.getenv("CAD_APPEND_ROWS", "1")))
except Exception:
    APPEND_ROWS = 1
MODE = os.getenv("CAD_MODE", "both").strip().lower()

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass


class AutoCadRowUpdater:
    def __init__(self, target_dwg: Path, row_block_name: str, append_rows: int, mode: str) -> None:
        self.target_dwg = target_dwg
        self.row_block_name = row_block_name
        self.append_rows = append_rows
        self.mode = mode
        self.lines: list[str] = []

    def run(self) -> Path:
        self.lines = ["# AutoCAD Modify Table Test"]
        self.lines.append(f"Config: mode={self.mode}, append_rows={self.append_rows}")
        out_dir = Path(__file__).resolve().parent / "out"
        out_dir.mkdir(parents=True, exist_ok=True)
        modified_path = out_dir / "<none>"
        try:
            acad = self._get_acad_app()
            self.lines.append(f"Application Visible: {bool(acad.Visible)}")
            doc = self._get_target_doc(acad)

            self._ensure_modelspace(doc)
            ms = doc.ModelSpace
            count = int(ms.Count) if hasattr(ms, "Count") else 0
            self.lines.append(f"ModelSpace entity count: {count}")

            if self.mode in ("increment", "both"):
                updated = self._increment_in_blocks(doc)
                self.lines.append(f"Text/attribute values incremented: {updated}")

            if self.mode in ("append", "both"):
                appended = self._append_rows(doc)
                self.lines.append(f"Rows appended: {appended}")

            doc.Save()
            try:
                doc.Regen(1)
            except Exception:
                pass
            self.lines.append("Saved changes to active drawing.")
            try:
                modified_path = Path(str(getattr(doc, "FullName", ""))).resolve()
            except Exception:
                modified_path = out_dir / "<unknown>"
        except Exception as exc:
            self.lines.append(f"AutoCAD modify error: {exc}")

        for line in self.lines:
            print(line)
        return modified_path

    def _get_acad_app(self):
        import win32com.client

        try:
            acad = win32com.client.GetActiveObject("AutoCAD.Application")
            self.lines.append("Attached to running AutoCAD instance.")
            return acad
        except Exception:
            acad = win32com.client.Dispatch("AutoCAD.Application")
            self.lines.append("Started or attached via Dispatch('AutoCAD.Application').")
            return acad

    def _get_target_doc(self, acad):
        try:
            doc = acad.ActiveDocument
            name = getattr(doc, "Name", "<unknown>")
            self.lines.append(f"ActiveDocument: {name}")
            if name != "<unknown>":
                return doc
        except Exception:
            pass
        if not str(self.target_dwg).strip():
            raise RuntimeError("CAD_TARGET_DWG is not set. Add it to .env.")
        target = self.target_dwg.resolve()
        self.lines.append(f"Opening target drawing: {target}")
        doc = acad.Documents.Open(str(target))
        try:
            doc.Activate()
        except Exception:
            pass
        return doc

    def _ensure_modelspace(self, doc) -> None:
        try:
            doc.ActiveSpace = 0
            doc.MSpace = True
        except Exception:
            pass

    def _get_attributes(self, ent):
        try:
            return list(ent.GetAttributes())
        except Exception:
            try:
                return list(ent.Attributes)
            except Exception:
                return []

    def _increment_numeric_in_string(self, s: str) -> tuple[str, bool]:
        import re

        m = re.search(r"-?\d+\.?\d*", s)
        if not m:
            return s, False
        token = m.group(0)
        try:
            if "." in token:
                val = float(token)
                new_txt = f"{val + 1.0}"
            else:
                val = int(token)
                new_txt = str(val + 1)
        except Exception:
            return s, False
        new_s = s[:m.start()] + new_txt + s[m.end():]
        return new_s, True

    def _increment_in_blocks(self, doc) -> int:
        try:
            ms = doc.ModelSpace
        except Exception:
            return 0
        total = int(ms.Count) if hasattr(ms, "Count") else 0
        updated = 0
        for i in range(0, total):
            try:
                ent = ms.Item(i)
            except Exception:
                continue
            obj_name = str(getattr(ent, "ObjectName", "")).upper()
            if "ACDBBLOCKREFERENCE" not in obj_name and "INSERT" not in obj_name:
                continue
            for attr in self._get_attributes(ent):
                try:
                    old = getattr(attr, "TextString", None)
                    if old is None:
                        continue
                    new_txt, did = self._increment_numeric_in_string(str(old))
                    if did:
                        attr.TextString = new_txt
                        updated += 1
                except Exception:
                    continue
        return updated

    def _find_row_block_ref(self, doc):
        try:
            ms = doc.ModelSpace
        except Exception:
            return None
        total = int(ms.Count) if hasattr(ms, "Count") else 0
        required_tags = {
            "LINE",
            "CONG_NANG",
            "CONG_NANG_TA",
            "FULL",
            "R",
            "Y",
            "B",
            "CUR",
            "TYPE",
            "POLE",
            "TRIP",
            "BREAK",
            "PHASE",
            "CONDUCTOR",
            "INSTALLATION",
        }
        candidates = []
        for i in range(0, total):
            try:
                ent = ms.Item(i)
            except Exception:
                continue
            obj_name = str(getattr(ent, "ObjectName", "")).upper()
            if "ACDBBLOCKREFERENCE" not in obj_name and "INSERT" not in obj_name:
                continue
            name = self._get_block_ref_name(ent)
            if self.row_block_name and name.upper() != self.row_block_name.upper():
                continue
            tags = self._get_block_attr_tags(ent)
            if not tags:
                continue
            score = len(required_tags.intersection(tags))
            candidates.append((score, ent))
        if not candidates:
            return None
        candidates.sort(key=lambda x: x[0], reverse=True)
        best_score, best_ent = candidates[0]
        if best_score == 0:
            return None
        self.lines.append(f"Row block detected with tag match count: {best_score}.")
        return best_ent

    def _get_block_ref_name(self, ent) -> str:
        try:
            name = getattr(ent, "EffectiveName", None) or getattr(ent, "Name", "")
            return str(name)
        except Exception:
            return ""

    def _get_block_attr_tags(self, ent) -> set[str]:
        tags: set[str] = set()
        for attr in self._get_attributes(ent):
            try:
                tag = str(getattr(attr, "TagString", "")).strip().upper()
                if tag:
                    tags.add(tag)
            except Exception:
                continue
        return tags

    def _get_block_attr_map(self, ent) -> dict[str, str]:
        values: dict[str, str] = {}
        for attr in self._get_attributes(ent):
            try:
                tag = str(getattr(attr, "TagString", "")).strip().upper()
                text = str(getattr(attr, "TextString", ""))
                if tag:
                    values[tag] = text
            except Exception:
                continue
        return values

    def _get_bbox_y_bounds(self, ent):
        try:
            min_pt, max_pt = ent.GetBoundingBox()
            return float(min_pt[1]), float(max_pt[1])
        except Exception:
            return None

    def _get_block_insert_data(self, ent):
        try:
            ins = getattr(ent, "InsertionPoint", None)
            if ins is None:
                return None
            sx = float(getattr(ent, "XScaleFactor", 1.0))
            sy = float(getattr(ent, "YScaleFactor", 1.0))
            sz = float(getattr(ent, "ZScaleFactor", 1.0))
            rot = float(getattr(ent, "Rotation", 0.0))
            return [float(ins[0]), float(ins[1]), float(ins[2])], sx, sy, sz, rot
        except Exception:
            return None

    def _to_point(self, value):
        try:
            import pythoncom
            import win32com.client

            return win32com.client.VARIANT(
                pythoncom.VT_ARRAY | pythoncom.VT_R8,
                [float(value[0]), float(value[1]), float(value[2])],
            )
        except Exception:
            return (float(value[0]), float(value[1]), float(value[2]))

    def _append_rows(self, doc) -> int:
        base_ent = self._find_row_block_ref(doc)
        if base_ent is None:
            self.lines.append("Row block not found for append.")
            return 0
        try:
            ms = doc.ModelSpace
        except Exception:
            return 0
        base_name = self._get_block_ref_name(base_ent)
        try:
            ins = getattr(base_ent, "InsertionPoint", None)
            if ins is None:
                return 0
        except Exception:
            return 0

        # spacing from insertion points
        y_values = []
        total = int(ms.Count) if hasattr(ms, "Count") else 0
        for i in range(0, total):
            try:
                ent = ms.Item(i)
            except Exception:
                continue
            obj_name = str(getattr(ent, "ObjectName", "")).upper()
            if "ACDBBLOCKREFERENCE" not in obj_name and "INSERT" not in obj_name:
                continue
            if base_name and self._get_block_ref_name(ent) != base_name:
                continue
            ins_i = getattr(ent, "InsertionPoint", None)
            if ins_i is None:
                continue
            try:
                y_values.append(float(ins_i[1]))
            except Exception:
                continue
        y_values.sort()
        if len(y_values) >= 2:
            last_y = y_values[0]
            deltas = []
            for i in range(0, len(y_values) - 1):
                deltas.append(abs(y_values[i + 1] - y_values[i]))
            row_spacing = min([d for d in deltas if d > 0], default=0.0)
            if row_spacing <= 0:
                row_spacing = abs(y_values[1] - y_values[0])
        elif y_values:
            last_y = y_values[0]
            bounds = self._get_bbox_y_bounds(base_ent)
            if bounds is None:
                row_spacing = 10.0
            else:
                row_spacing = abs(bounds[1] - bounds[0])
                if row_spacing <= 0:
                    row_spacing = 10.0
        else:
            last_y = float(ins[1])
            bounds = self._get_bbox_y_bounds(base_ent)
            if bounds is None:
                row_spacing = 10.0
            else:
                row_spacing = abs(bounds[1] - bounds[0])
                if row_spacing <= 0:
                    row_spacing = 10.0

        insert_data = self._get_block_insert_data(base_ent)
        if not insert_data:
            return 0
        ins, sx, sy, sz, rot = insert_data
        src_attrs = self._get_block_attr_map(base_ent)

        inserted = 0
        for i in range(0, self.append_rows):
            new_y = last_y - row_spacing * (i + 1)
            new_pt = self._to_point((ins[0], new_y, ins[2]))
            name_candidates = []
            try:
                raw_name = str(getattr(base_ent, "Name", "")).strip()
                if raw_name:
                    name_candidates.append(raw_name)
            except Exception:
                pass
            try:
                eff_name = str(getattr(base_ent, "EffectiveName", "")).strip()
                if eff_name and eff_name not in name_candidates:
                    name_candidates.append(eff_name)
            except Exception:
                pass
            if self.row_block_name and self.row_block_name not in name_candidates:
                name_candidates.append(self.row_block_name)
            last_exc = None
            for name in name_candidates:
                try:
                    new_ent = ms.InsertBlock(new_pt, str(name), float(sx), float(sy), float(sz), float(rot))
                    for attr in self._get_attributes(new_ent):
                        try:
                            tag = str(getattr(attr, "TagString", "")).strip().upper()
                            if tag not in src_attrs:
                                continue
                            new_txt, did = self._increment_numeric_in_string(src_attrs[tag])
                            attr.TextString = new_txt if did else src_attrs[tag]
                        except Exception:
                            continue
                    inserted += 1
                    break
                except Exception as exc:
                    last_exc = exc
                    continue
            if last_exc is not None and inserted == 0:
                self.lines.append(f"Append row failed: {last_exc}")
                break
        return inserted


def main() -> Path:
    updater = AutoCadRowUpdater(
        target_dwg=TARGET_DWG,
        row_block_name=ROW_BLOCK_NAME,
        append_rows=APPEND_ROWS,
        mode=MODE,
    )
    return updater.run()


if __name__ == "__main__":
    print(main())
