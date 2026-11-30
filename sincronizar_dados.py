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


# Resumos mensais sem dados individualizados.
import pandas as pd
import re
import unicodedata

def parse_number_any(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)

    s = str(v).strip()
    if s == "" or s.lower() in {"nan", "none"}:
        return None

    s = s.replace("\u00a0", " ")
    s = s.replace("R$", "").strip()
    s = s.replace(" ", "")

    s = re.sub(r"[^0-9\.\,\-]", "", s)
    if s in {"", "-", "-.", "-,"}:
        return None

    neg = s.startswith("-")
    s = s.lstrip("-")

    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s and "." not in s:
        s = s.replace(",", ".")
    else:
        pass

    try:
        out = float(s)
        return -out if neg else out
    except Exception:
        return None


def to_float_series(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")
    return series.apply(parse_number_any).astype("float64")


def normalize_dim(series: pd.Series, fallback: str) -> pd.Series:
    s = series.astype("string")
    s = s.fillna("")
    s = s.str.strip()
    s = s.replace(["nan", "NaN", "NONE", "None", "none"], "")
    s = s.where(s != "", other=fallback)
    return s


def canonical_key(text: str) -> str:
    if text is None:
        return ""
    s = str(text).strip().upper()
    s = re.sub(r"\s+", "", s)
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"[^A-Z0-9]", "", s)
    return s



def summarize(path, sheet, kind):
    df = pd.read_excel(path, sheet_name=sheet, engine="openpyxl", na_filter=False)
    df.columns = df.columns.astype(str).str.strip()
    obj = df.select_dtypes(include=["object"]).columns
    df[obj] = df[obj].astype("string")
    if kind == "vendas":
        date_col = "DATA" if "DATA" in df else None
        value_col = next((c for c in df.columns if canonical_key(c) == "VRTOTAL"), None)
    else:
        date_col = pick_first_existing_col(df, ["DATA", "DATA EMISSAO", "DATA EMISSÃO", "DATA EMISSÃO NF", "DATA EMISSAO NF", "DT EMISSAO", "DT EMISSÃO"])
        value_col = pick_first_existing_col(df, ["TOT. DOC", "TOT DOC", "TOT.DOC", "TOTAL DOC", "TOTAL DOCUMENTO", "VALOR DOC", "VALOR DOCUMENTO"])
    if date_col is None or value_col is None:
        raise ValueError(f"Colunas obrigatórias ausentes: {path.name} / {sheet}")
    dates = pd.to_datetime(df[date_col], errors="coerce", dayfirst=True)
    values = to_float_series(df[value_col])
    valid = dates.notna() & values.notna()
    monthly = pd.DataFrame({"mes": dates[valid].dt.strftime("%Y-%m"), "valor": values[valid]}).groupby("mes")["valor"].sum()
    return {"arquivo": path.name, "aba": sheet, "tipo": kind, "coluna_valor": value_col, "sha256": hashlib.sha256(path.read_bytes()).hexdigest(), "registros": len(df), "registros_validos": int(valid.sum()), "datas_invalidas": int(dates.isna().sum()), "valores_invalidos": int(values.isna().sum()), "mensal": {str(k): float(v) for k,v in monthly.items()}}

bases = sorted(p for p in Path(".").glob("*.xlsx") if re.fullmatch(r"BASE\s*\d+(?:\s*-\s*\d+)?", p.stem.strip(), re.I))
if not bases:
    raise ValueError("Nenhuma base de vendas encontrada")
sales = [summarize(p, 0, "vendas") for p in bases]
purchase = Path("COMPRAS.xlsx")
with pd.ExcelFile(purchase, engine="openpyxl") as xls:
    sheets = xls.sheet_names
mov = []
for kind, aliases in [("compras", {"COMPRAS"}), ("devolucoes", {"DEVOLUCOES", "EDVOLUCOES"})]:
    sheet = next((s for s in sheets if canonical_key(s) in aliases), None)
    if sheet is None:
        raise ValueError(f"Aba ausente: {kind}")
    mov.append(summarize(purchase, sheet, kind))
total = {}
for item in sales:
    for month, value in item["mensal"].items():
        total[month] = total.get(month, 0.0) + value
report = {"faturamento_mensal": dict(sorted(total.items())), "fontes_vendas": sales, "movimentacoes_compras": mov}
Path("dados_ia/resumo_mensal.json").write_text(json.dumps(report, ensure_ascii=False, indent=2, allow_nan=False), encoding="utf-8")
print("Resumo mensal gerado")
