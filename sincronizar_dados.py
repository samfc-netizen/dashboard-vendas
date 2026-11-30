from pathlib import Path
import json
import hashlib
from openpyxl import load_workbook

source = Path("METAS.xlsx")
book = load_workbook(source, read_only=True, data_only=True)
out = {"source": source.name, "sha256": hashlib.sha256(source.read_bytes()).hexdigest(), "sheets": []}
for sheet in book:
    rows = []
    for i, row in enumerate(sheet.iter_rows(values_only=True), 1):
        values = list(row)
        while values and values[-1] is None:
            values.pop()
        if values:
            rows.append({"row": i, "values": values})
    out["sheets"].append({"name": sheet.title, "rows": rows})
book.close()
target = Path("dados_ia/metas.json")
target.parent.mkdir(exist_ok=True)
target.write_text(json.dumps(out, ensure_ascii=False, indent=2, default=str, allow_nan=False), encoding="utf-8")
print("Sheets:", len(out["sheets"]))
print("Rows:", sum(len(s["rows"]) for s in out["sheets"]))
