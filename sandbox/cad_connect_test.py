"""Simple AutoCAD connection smoke test (read-only).

This script attempts to attach to a running AutoCAD instance (GetActiveObject)
and prints basic application/document information. It does not modify drawings.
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
            if key and key not in os.environ:
                os.environ[key] = value
    except Exception:
        return


_load_env_file(ROOT_DIR / ".env")
TARGET_DWG = Path(os.getenv("CAD_TARGET_DWG", ""))


try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass


def _safe_point(value) -> list[float]:
    try:
        return [float(value[0]), float(value[1]), float(value[2])]
    except Exception:
        return [0.0, 0.0, 0.0]


def _get_attr_texts(ent) -> dict[str, str]:
    attrs: dict[str, str] = {}
    try:
        items = []
        try:
            items = list(ent.GetAttributes())
        except Exception:
            try:
                items = list(ent.Attributes)
            except Exception:
                items = []
        for attr in items:
            try:
                tag = str(getattr(attr, "TagString", "")).strip()
                text = str(getattr(attr, "TextString", "")).strip()
                if tag:
                    attrs[tag] = text
            except Exception:
                continue
    except Exception:
        return {}
    return attrs


def _collect_block_refs(doc) -> list[dict[str, object]]:
    ms = doc.ModelSpace
    total = int(ms.Count) if hasattr(ms, "Count") else 0
    results: list[dict[str, object]] = []
    for i in range(0, total):
        try:
            ent = ms.Item(i)
        except Exception:
            continue
        obj_name = str(getattr(ent, "ObjectName", "")).upper()
        if "ACDBBLOCKREFERENCE" not in obj_name and "INSERT" not in obj_name:
            continue
        try:
            name = getattr(ent, "EffectiveName", None) or getattr(ent, "Name", "")
            handle = getattr(ent, "Handle", "")
            ins = _safe_point(getattr(ent, "InsertionPoint", [0, 0, 0]))
            rot = float(getattr(ent, "Rotation", 0.0))
            sx = float(getattr(ent, "XScaleFactor", 1.0))
            sy = float(getattr(ent, "YScaleFactor", 1.0))
            sz = float(getattr(ent, "ZScaleFactor", 1.0))
            attrs = _get_attr_texts(ent)
            results.append(
                {
                    "name": str(name),
                    "handle": str(handle),
                    "insertion_point": ins,
                    "rotation": rot,
                    "scale": [sx, sy, sz],
                    "attributes": attrs,
                }
            )
        except Exception:
            continue
    return results


def _collect_sample_types(ms, count: int) -> list[str]:
    types: list[str] = []
    for i in range(0, min(count, 5)):
        try:
            ent = ms.Item(i)
            types.append(getattr(ent, "ObjectName", str(type(ent))))
        except Exception:
            types.append("<error>")
    return types


def _write_blocks_json(out_dir: Path, blocks: list[dict[str, object]]) -> Path:
    blocks_path = out_dir / "cad_blocks.json"
    blocks_path.write_text(
        json.dumps(blocks, ensure_ascii=True, indent=2),
        encoding="utf-8",
    )
    return blocks_path


def _get_acad_app(lines: list[str]):
    import win32com.client

    try:
        acad = win32com.client.GetActiveObject("AutoCAD.Application")
        lines.append("Attached to running AutoCAD instance (GetActiveObject).")
        return acad
    except Exception:
        acad = win32com.client.Dispatch("AutoCAD.Application")
        lines.append("Started or attached via Dispatch('AutoCAD.Application').")
        return acad


def _get_target_doc(acad, lines: list[str]):
    try:
        doc = acad.ActiveDocument
        name = getattr(doc, "Name", "<unknown>")
        lines.append(f"ActiveDocument: {name}")
        if name != "<unknown>":
            return doc
    except Exception:
        pass

    if not str(TARGET_DWG).strip():
        raise RuntimeError("CAD_TARGET_DWG is not set. Add it to .env.")
    try:
        target = TARGET_DWG.resolve()
        lines.append(f"Opening target drawing: {target}")
        doc = acad.Documents.Open(str(target))
        try:
            doc.Activate()
        except Exception:
            pass
        return doc
    except Exception as exc:
        raise RuntimeError(f"Unable to open target DWG: {exc}")


def main() -> Path:
    out_dir = Path(__file__).resolve().parent / "out"
    out_dir.mkdir(parents=True, exist_ok=True)

    lines = ["# AutoCAD Connect Test"]
    blocks_path: Path | None = None
    try:
        acad = _get_acad_app(lines)
        lines.append(f"Application Visible: {bool(acad.Visible)}")
        try:
            doc = _get_target_doc(acad, lines)
            try:
                ms = doc.ModelSpace
                count = int(ms.Count) if hasattr(ms, "Count") else 0
                lines.append(f"ModelSpace entity count: {count}")
                # list up to 5 entity types
                types = _collect_sample_types(ms, count)
                if types:
                    lines.append("Sample entity types: " + ", ".join(types))

                blocks = _collect_block_refs(doc)
                lines.append(f"Block references found: {len(blocks)}")
                blocks_path = _write_blocks_json(out_dir, blocks)
                lines.append(f"Block data saved: {blocks_path}")
            except Exception as exc:
                lines.append(f"Unable to read ModelSpace: {exc}")
        except Exception as exc:
            lines.append(f"Unable to access ActiveDocument: {exc}")

    except Exception as exc:
        lines.append(f"AutoCAD connect error: {exc}")

    for l in lines:
        print(l)
    return blocks_path if blocks_path is not None else out_dir


if __name__ == '__main__':
    print(main())
