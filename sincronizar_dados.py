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



def pick_first_existing_col(df, candidates):
    keys = [canonical_key(x) for x in candidates]
    for col in df.columns:
        if canonical_key(col) in keys:
            return col
    for col in df.columns:
        if any(k and k in canonical_key(col) for k in keys):
            return col
    return None

details = []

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
    if kind == "vendas":
        cost_col = pick_first_existing_col(df, ["CUSTO TT + ST", "CUSTO TT+ST", "CUSTOTT+ST", "CUSTO TOTAL + ST", "CUSTO TOTAL+ST", "CUSTO+ST", "CUSTO + ST", "CUSTO_ST", "CUSTO ST", "CUSTO COM ST", "CUSTO COM ST (NF)"])
        cost = to_float_series(df[cost_col]).astype("float32") if cost_col else pd.Series(float("nan"), index=df.index)
        dims = {"loja": ["LOJA"], "vendedor": ["VENDEDOR"], "marca": ["MARCA"], "segmento": ["SEGMENTO"], "linha": ["LINHA"], "produto": ["CÓD", "COD", "CÓDIGO", "CODIGO", "COD.", "COD PROD", "CODPROD", "COD PRODUTO"]}
        for dim, candidates in dims.items():
            col = pick_first_existing_col(df, candidates)
            if col is None:
                continue
            tmp = pd.DataFrame({"mes": dates[valid].dt.strftime("%Y-%m"), "chave": normalize_dim(df.loc[valid,col], "SEM "+dim.upper()), "fat": values[valid], "custo": cost[valid]})
            g = tmp.groupby(["mes","chave"], as_index=False).agg(fat=("fat","sum"), custo=("custo","sum"), n=("fat","size"))
            g["dim"] = dim
            details.append(g)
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
if details:
    import shutil
    shutil.rmtree("dados_ia/analitico", ignore_errors=True)
    grouped = pd.concat(details, ignore_index=True).groupby(["mes","dim","chave"], as_index=False)[["fat","custo","n"]].sum()
    for (month, dim), group in grouped.groupby(["mes","dim"]):
        folder = Path("dados_ia/analitico") / month / dim
        folder.mkdir(parents=True, exist_ok=True)
        group = group.sort_values("fat", ascending=False)
        for i in range(0, len(group), 200):
            rows = []
            for row in group.iloc[i:i+200].itertuples(index=False):
                rows.append({"chave": row.chave, "faturamento": round(float(row.fat),2), "markup": round(float(row.fat/row.custo),6) if row.custo else None, "registros": int(row.n)})
            (folder / f"{i//200+1:04d}.json").write_text(json.dumps(rows, ensure_ascii=False, allow_nan=False), encoding="utf-8")
    index = [{"mes": m, "dimensao": d, "partes": (len(g)+199)//200, "grupos": len(g)} for (m,d),g in grouped.groupby(["mes","dim"])]
    Path("dados_ia/indice_analitico.json").write_text(json.dumps(index, ensure_ascii=False, indent=2), encoding="utf-8")



# Exportacao adicional: granularidade diaria e campanha, sem alterar os JSON legados.
from datetime import datetime, timezone
import shutil

root = Path("dados_ia")
frames = []
quality = []
aliases = {
    "loja": ["LOJA"], "vendedor": ["VENDEDOR"], "marca": ["MARCA"],
    "segmento": ["SEGMENTO"], "linha": ["LINHA"],
    "produto": ["CÓD", "COD", "CÓDIGO", "CODIGO", "COD.", "COD PROD", "CODPROD", "COD PRODUTO"],
    "descricao": ["DESCRIÇÃO", "DESCRICAO", "DESCR", "DESCRI", "PRODUTO", "DESCRIÇÃO / REFERÊNCIA", "DESCRICAO / REFERENCIA"],
    "cliente": ["CLIENTE", "CLIENTE_NOME", "NOMECLIENTE", "RAZAOSOCIAL", "RAZAO SOCIAL"],
}
for path in bases:
    raw = pd.read_excel(path, sheet_name=0, engine="openpyxl", na_filter=False)
    raw.columns = raw.columns.astype(str).str.strip()
    obj = raw.select_dtypes(include=["object"]).columns
    raw[obj] = raw[obj].astype("string")
    date = pd.to_datetime(raw["DATA"], errors="coerce", dayfirst=True)
    value_col = next(c for c in raw.columns if canonical_key(c) == "VRTOTAL")
    value = to_float_series(raw[value_col])
    valid = date.notna() & value.notna()
    d = pd.DataFrame({"data": date[valid].dt.strftime("%Y-%m-%d"), "faturamento": value[valid]})
    missing = []
    for dim, candidates in aliases.items():
        col = pick_first_existing_col(raw, candidates)
        if col is None:
            missing.append(dim)
            d[dim] = "SEM " + dim.upper()
        else:
            d[dim] = normalize_dim(raw.loc[valid, col], "SEM " + dim.upper())
    for field, candidates in {
        "quantidade": ["QTD"],
        "custo": ["CUSTO TT + ST", "CUSTO TT+ST", "CUSTO TOTAL + ST", "CUSTO TOTAL+ST", "CUSTO+ST", "CUSTO ST", "CUSTO COM ST", "CUSTO COM ST (NF)"]
    }.items():
        col = pick_first_existing_col(raw, candidates)
        if col is None:
            missing.append(field)
        d[field] = to_float_series(raw.loc[valid, col]) if col else float("nan")
    quality.append({"arquivo": path.name, "campos_ausentes": missing,
                    "datas_invalidas": int(date.isna().sum()), "valores_invalidos": int(value.isna().sum()),
                    "quantidades_invalidas": int(d.quantidade.isna().sum()), "custos_invalidos": int(d.custo.isna().sum())})
    frames.append(d)
    del raw
data = pd.concat(frames, ignore_index=True)
del frames
# Mesma descricao canonica por codigo: frequencia, com desempate pela primeira ocorrencia.
data["_ordem"] = range(len(data))
desc = (data.groupby(["produto", "descricao"], sort=False)
        .agg(n=("descricao", "size"), ordem=("_ordem", "min")).reset_index()
        .sort_values(["n", "ordem"], ascending=[False, True]).drop_duplicates("produto"))
data["descricao"] = data.produto.map(desc.set_index("produto").descricao).fillna(data.descricao)
data = data.drop(columns="_ordem")
# Normaliza nomes das nove unidades; outras unidades sao mantidas para auditoria.
names = {"ADE":"ADE","GAMA":"GAMA","LUZIANIA":"LUZIÂNIA","SOFNORTE":"SOFNORTE",
         "CEILANDIA":"CEILÂNDIA","SIA":"SIA","UNAI":"UNAÍ","AGLINDAS":"ÁGUAS LINDAS",
         "AGUASLINDAS":"ÁGUAS LINDAS","GUARA":"GUARÁ"}
data["loja"] = data.loja.map(lambda x: names.get(canonical_key(x), x))
excluded = data.loja.map(lambda x: "UNICA" in canonical_key(x))
data = data.loc[~excluded].copy()
def write_json(path, obj):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, ensure_ascii=False, allow_nan=False, separators=(",", ":")), encoding="utf-8")

def records(frame):
    return json.loads(frame.to_json(orient="records", force_ascii=False, double_precision=10))

def aggregate(frame, keys):
    g = frame.groupby(keys, dropna=False, sort=False).agg(
        faturamento=("faturamento","sum"), quantidade=("quantidade",lambda x:x.sum(min_count=1)),
        custo=("custo",lambda x:x.sum(min_count=1)), registros=("faturamento","size"),
        quantidades_validas=("quantidade","count"), custos_validos=("custo","count")).reset_index()
    g["markup"] = (g.faturamento / g.custo.where(g.custo.ne(0))).where(g.custos_validos.eq(g.registros))
    return g.sort_values("faturamento", ascending=False)

index = []
def publish(folder, frame, dimensions):
    for dim in dimensions:
        keys = [dim] + (["descricao"] if dim == "produto" else [])
        g = aggregate(frame, keys)
        target = folder / dim
        for i in range(0,len(g),100):
            write_json(target / f"{i//100+1:04d}.json", records(g.iloc[i:i+100]))
        index.append({"pasta": str(target.relative_to(root)), "partes": (len(g)+99)//100, "grupos": len(g)})

for folder in ("diario", "periodos", "detalhado"):
    shutil.rmtree(root / folder, ignore_errors=True)
dimensions = ["loja","produto","marca","cliente","vendedor","linha","segmento"]
for day, frame in data.groupby("data", sort=True):
    publish(root / "diario" / day, frame, dimensions)
    # Dados cruzaveis por todas as dimensoes, agrupados sem perder somas.
    keys = ["data","loja","produto","descricao","marca","cliente","vendedor","linha","segmento"]
    g = aggregate(frame, keys)
    target = root / "detalhado" / day
    for i in range(0,len(g),100):
        write_json(target / f"{i//100+1:04d}.json", records(g.iloc[i:i+100]))
    index.append({"pasta": str(target.relative_to(root)), "partes": (len(g)+99)//100, "grupos": len(g)})
bf = data.loc[data.data.between("2026-11-23","2026-11-27") & data.loja.isin(set(names.values()))]
folder = root / "periodos" / "black_friday_2026"
publish(folder, bf, dimensions)
# Rankings especificos, sem excluir registros do faturamento oficial.
products = aggregate(bf.loc[bf.produto.ne("20005")], ["produto","descricao"])
for field in ("faturamento","quantidade"):
    ranked = products.sort_values(field, ascending=False, na_position="last").copy()
    total = ranked[field].sum(min_count=1)
    ranked["participacao_pct"] = ranked[field] / total * 100 if pd.notna(total) and total != 0 else None
    ranked["acumulado_pct"] = ranked["participacao_pct"].cumsum() if pd.notna(total) and total != 0 else None
    write_json(folder / f"top20_produtos_{field}.json", records(ranked.head(20)))
clients = bf.loc[~bf.cliente.map(lambda x: canonical_key(x) in {"AOCONSUMIDOR","SEMCLIENTE"})]
write_json(folder / "top20_clientes.json", records(aggregate(clients, ["cliente"]).head(20)))
write_json(folder / "top10_marcas.json", records(aggregate(bf, ["marca"]).head(10)))
write_json(folder / "lojas_diario.json", records(aggregate(bf, ["data","loja"])))
write_json(root / "indice_diario.json", {"versao":2,"gerado_em_utc":datetime.now(timezone.utc).isoformat(),
    "data_min":data.data.min() if len(data) else None,"data_max":data.data.max() if len(data) else None,
    "fontes":quality,"registros_excluidos_unica":int(excluded.sum()),"arquivos":index})
print("Exportacao diaria e Black Friday concluida")


# Indice anual por cliente, particionado por hash do nome normalizado.
target = root / "clientes_ano"
shutil.rmtree(target, ignore_errors=True)
client_data = data.copy()
client_data["cliente_chave"] = client_data.cliente.map(canonical_key)
client_data["ano"] = client_data.data.str[:4]
for (year, key), frame in client_data.groupby(["ano", "cliente_chave"]):
    if not key:
        continue
    digest = hashlib.sha256(key.encode("utf-8")).hexdigest()
    g = aggregate(frame, ["cliente", "loja", "produto", "descricao", "marca", "linha", "segmento"])
    write_json(target / year / digest[:2] / (digest + ".json"), records(g))
# Indice de nomes para localizar razoes sociais por substring.
for year, frame in client_data.groupby("ano"):
    names_index = frame[["cliente_chave", "cliente"]].drop_duplicates().sort_values("cliente_chave")
    for prefix, group in names_index.groupby(names_index.cliente_chave.str[:2]):
        if prefix:
            write_json(target / year / "indice" / (prefix + ".json"), records(group))
# Consulta de validacao solicitada: LINOX / PRIMER AUTOMOTIVO.
linox = client_data.loc[client_data.cliente_chave.str.contains("LINOX", regex=False) & client_data.ano.eq("2026") & client_data.linha.map(canonical_key).eq("PRIMERAUTOMOTIVO")]
write_json(root / "validacao" / "linox_primer_2026.json", records(aggregate(linox, ["cliente", "loja", "produto", "descricao", "marca", "linha"])))
print("Indice anual por cliente concluido")
