import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
resolved_script_dir = str(SCRIPT_DIR.resolve())
cleaned = []
for entry in sys.path:
	if not entry:
		cleaned.append(entry)
		continue
	try:
		if str(Path(entry).resolve()) == resolved_script_dir:
			continue
	except Exception:
		pass
	cleaned.append(entry)
sys.path[:] = cleaned

import pandas as pd

# Pandas will only read text/numbers and ignore VBA/Form Controls.
source_path = SCRIPT_DIR / "excel.xlsm"
output_path = SCRIPT_DIR / "Du_Lieu_Sach.xlsx"

if not source_path.exists():
	print(f"Excel file not found: {source_path}")
	sys.exit(1)

excel = pd.ExcelFile(source_path)
print("Available sheets:", excel.sheet_names)

sheet_name = sys.argv[1] if len(sys.argv) > 1 else "DB-B1"
if sheet_name not in excel.sheet_names:
	print(f"Sheet not found: {sheet_name}")
	sys.exit(1)

df = pd.read_excel(excel, sheet_name=sheet_name)
df.to_excel(output_path, index=False)
print(f"Saved: {output_path}")