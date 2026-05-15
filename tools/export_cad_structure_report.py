from datetime import datetime
from pathlib import Path
import sys

PROJECT_ROOT = Path(__file__).resolve().parents[1]
SRC_PATH = PROJECT_ROOT / "src"
if str(SRC_PATH) not in sys.path:
    sys.path.insert(0, str(SRC_PATH))

from excel2cad.models.cad_handler import CadHandler
from excel2cad.models.config_store import ConfigStore
from excel2cad.utils.threading_utils import run_with_com


def generate_report() -> Path:
    config = ConfigStore()
    handler = CadHandler()

    report_dir = PROJECT_ROOT / "docs" / "cad_reports"
    report_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_path = report_dir / f"cad_structure_report_{timestamp}.md"

    lines = []

    def collect():
        app, doc = handler.connect()
        identity_tag = config.get_identity_tag()
        allowed_blocks = config.get_panel_block_names()
        refs = handler._safe_iter_block_refs(doc)

        lines.append(f"# CAD Structure Report ({timestamp})")
        lines.append("")
        lines.append(f"- AutoCAD App: {getattr(app, 'Name', '<unknown>')}")
        lines.append(f"- Active Document: {getattr(doc, 'Name', '<unknown>')}")
        lines.append(f"- Identity Tag: {identity_tag}")
        lines.append(f"- Allowed Block Names: {allowed_blocks}")
        lines.append(f"- Total INSERT refs found: {len(refs)}")
        lines.append("")

        by_name = {}
        for ref in refs:
            name = handler._get_block_name(ref)
            by_name[name] = by_name.get(name, 0) + 1

        lines.append("## Block Reference Counts")
        lines.append("")
        if by_name:
            for name, count in sorted(by_name.items(), key=lambda x: x[1], reverse=True):
                lines.append(f"- {name}: {count}")
        else:
            lines.append("- No block references found.")
        lines.append("")

        candidate_refs = handler._apply_allowed_filter(refs, allowed_blocks)
        lines.append("## Candidate Table Blocks")
        lines.append("")
        lines.append(f"- Candidate refs after filter: {len(candidate_refs)}")
        lines.append("")

        sample_limit = 20
        shown = 0
        for ref in candidate_refs:
            if shown >= sample_limit:
                break
            attrs = handler.get_block_attributes_map(ref)
            if not attrs:
                continue

            shown += 1
            display_name = attrs.get(identity_tag.strip().upper(), "")
            if not display_name:
                display_name = handler._first_identity_like_value(attrs)

            insertion = getattr(ref, "InsertionPoint", None)
            x = float(insertion[0]) if insertion else 0.0
            y = float(insertion[1]) if insertion else 0.0

            lines.append(f"### Table {shown}")
            lines.append(f"- Block Name: {handler._get_block_name(ref)}")
            lines.append(f"- Identity Value: {display_name}")
            lines.append(f"- Position: ({x:.3f}, {y:.3f})")
            lines.append(f"- Attribute Count: {len(attrs)}")
            lines.append("- Attributes:")
            for tag, value in sorted(attrs.items()):
                lines.append(f"  - {tag}: {value}")
            lines.append("")

        if shown == 0:
            lines.append("No candidate table blocks with attributes were found.")
            lines.append("")

    run_with_com(collect)

    report_path.write_text("\n".join(lines), encoding="utf-8")
    return report_path


if __name__ == "__main__":
    output = generate_report()
    print(output)
