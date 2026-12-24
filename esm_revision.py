"""Centro de revisión: descargas, expediente y evidencias. Solo propone; nunca confirma solo."""
import csv, hashlib, io, json, re, zipfile
from datetime import datetime
from pathlib import Path
import pandas as pd
from fastapi import APIRouter, File, HTTPException, UploadFile
from fastapi.responses import Response

router = APIRouter()
BASE = Path(__file__).parent
TOK = re.compile(r"[0-9A-Fa-f]{8}(?:-[0-9A-Fa-f]{4}){3}-[0-9A-Fa-f]{12}|(?<![\d.,A-Za-z-])\d{7,10}(?![\d,A-Za-z-]|\.\d*[1-9])")
RFC = re.compile(r"\b[A-ZÑ&]{3,4}\d{6}[A-Z0-9]{3}\b")
HOJAS = {"R3": "R1–R3 cadena", "R4": "R4 factura–FI", "R5": "R5 CFDI", "R6": "R6 complementos", "R7": "R7 compensación"}
FALTA = {"R2": "Salida MB51 / VL06O", "R3": "Salida de mercancía o factura de la entrega", "R4": "Documento FI (FBL5N / FB03)",
         "R5": "UUID ligado a la factura SAP", "R6": "XML de complemento (DoctoRelacionado)", "R7": "FBL5N por compensación"}
_IDX = {}

def _app():
    import esm_app
    return esm_app

def _tokens(v):
    return {t.upper() for t in TOK.findall(str(v))}

def _indice(period, block):
    """referencia -> filas. Se reconstruye solo si cambian los resultados."""
    out = BASE / "data" / period / "output"
    firma = tuple(sorted((p.name, p.stat().st_mtime_ns) for p in out.glob("Resultado_*.xlsx")))
    c = _IDX.get((period, block))
    if not c or c[0] != firma:
        df = _app().read_sheet(period, block).reset_index(drop=True)
        idx = {}
        for i, fila in enumerate(df.itertuples(index=False)):
            for v in fila:
                for t in _tokens(v):
                    idx.setdefault(t, set()).add(i)
        c = _IDX[(period, block)] = (firma, df, idx)
    return c[1], c[2]

def _fila(df, i):
    a = _app()
    return {str(k): a.py_value(v) for k, v in df.iloc[i].items() if a.py_value(v) not in (None, "")}

def _seguro(v):
    return "'" + v if isinstance(v, str) and v[:1] in "=+-@" else v

def _excel(hojas, nombre):
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as w:
        for n, d in hojas.items():
            d.map(_seguro).to_excel(w, sheet_name=n[:31], index=False)
    return Response(b.getvalue(), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename={nombre}.xlsx"})

@router.get("/api/descargar")
def descargar(period: str, block: str, status: str = "Pendientes", search: str = "", fmt: str = "xlsx"):
    a = _app(); a.valid_period(period)
    d = a.read_sheet(period, block).copy()
    col = a.block_spec(block).get("status")
    motivo = d[col].astype(str) if col else pd.Series("Por revisar", index=d.index)
    cat = motivo.map(a.category)
    keep = ~cat.isin(["OK", "No aplica"]) if status == "Pendientes" else (cat == status if status != "Todos" else cat.notna())
    if search.strip():
        keep &= d.astype(str).apply(lambda c: c.str.contains(search.strip(), case=False, regex=False)).any(axis=1)
    d = d[keep].assign(Etapa=block, Estado=cat[keep], Motivo=motivo[keep])
    d["Evidencia faltante"] = d["Estado"].map(lambda e: "" if e == "OK" else FALTA.get(block, ""))
    d["Acción recomendada"] = d["Estado"].map({"Por revisar": "Abrir expediente y aportar evidencia", "Probable": "Verificar la coincidencia"}).fillna("")
    if fmt == "csv":
        txt = "\ufeff" + d.map(_seguro).to_csv(index=False, quoting=csv.QUOTE_MINIMAL)
        return Response(txt, media_type="text/csv", headers={"Content-Disposition": f"attachment; filename={block}_{period}.csv"})
    return _excel({block: d}, f"{block}_{status}_{period}".replace(" ", "_"))

def _evidencias(period):
    p = BASE / "data" / period / "evidencias" / "indice.json"
    return p, json.loads(p.read_text(encoding="utf-8")) if p.exists() else []

def _mb51(period, entregas):
    p = BASE / "data" / period / "input" / "MB51.XLSX"
    if not p.exists():
        return None
    k = ("mb51", str(p)); m = p.stat().st_mtime_ns
    if k not in _IDX or _IDX[k][0] != m:
        d = pd.read_excel(p, usecols=["Referencia", "Clase de movimiento"], dtype=str).fillna("")
        d["ref"] = d["Referencia"].str.replace(r"\.0$", "", regex=True).str.lstrip("0")
        _IDX[k] = (m, d)
    d = _IDX[k][1]
    return d[d["ref"].isin(entregas)][["Referencia", "Clase de movimiento"]].head(20).to_dict("records")

@router.get("/api/expediente")
def expediente(period: str, block: str, key: str, formato: str = "json"):
    a = _app(); a.valid_period(period)
    df = a.read_sheet(period, block).reset_index(drop=True)
    i = next((i for i in range(len(df)) if a.row_case_key(block, {a.block_spec(block)["key"]: a.py_value(df.iloc[i].get(a.block_spec(block)["key"])), "Complemento": df.iloc[i].get("Complemento"), "Asignación": df.iloc[i].get("Asignación")}, i) == key), None)
    if i is None:
        raise HTTPException(404, "No se encontró el registro.")
    fila = _fila(df, i)
    claves = re.compile("pedido|entrega|factura|doc|uuid|compensa|asignaci|referencia", re.I)
    refs = set().union(*[_tokens(v) for k, v in fila.items() if claves.search(k) and "cliente" not in k.lower()] or [set()])
    rel = {}
    for b, nombre in HOJAS.items():
        try:
            d, idx = _indice(period, b)
        except HTTPException:
            continue
        hits = sorted(set().union(*[idx.get(r, set()) for r in refs] or [set()]))
        if hits:
            rel[nombre] = {"total": len(hits), "filas": [_fila(d, j) for j in hits[:5]]}
    col = a.block_spec(block).get("status")
    motivo = str(fila.get(col, "Por revisar"))
    cat = a.category(motivo)
    marca = "✓ Conciliación comprobada" if cat == "OK" else "? Coincidencia probable" if cat == "Probable" else "! Diferencia identificada" if re.search("diferen|distinto|no cuadra", motivo, re.I) else "✕ Sin evidencia suficiente"
    entregas = {t.lstrip("0") for k, v in fila.items() if "entrega" in k.lower() and "línea" not in k.lower() for t in _tokens(v)}
    mb = _mb51(period, entregas) if entregas else None
    pruebas = [e["nombre"] for e in _evidencias(period)[1] if refs & set(e["refs"])]
    if formato == "xlsx":
        hojas = {"Registro": pd.DataFrame(list(fila.items()), columns=["Campo", "Valor"])}
        hojas.update({n: pd.DataFrame(r["filas"]) for n, r in rel.items()})
        return _excel(hojas, "expediente_" + re.sub(r"[^\w-]", "_", f"{block}_{key}"))
    return {"registro": fila, "resultado": marca, "motivo": motivo, "relacionados": rel, "mb51": mb, "evidencias": pruebas,
            "falta": "" if cat == "OK" else FALTA.get(block, "")}

def _texto(nombre, data, nivel=0):
    ext = Path(nombre).suffix.lower()
    if ext in (".xml", ".txt", ".csv", ".json"):
        return data.decode("utf-8", "ignore") if data[:2] != b"\xff\xfe" else data.decode("utf-16", "ignore")
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        return "\n".join(" | ".join(str(v) for v in f if v is not None) for h in wb for f in h.iter_rows(values_only=True))
    if ext == ".zip" and nivel == 0:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            if sum(i.file_size for i in z.infolist()) > 200 * 1024 * 1024:
                raise ValueError("ZIP demasiado grande al descomprimir")
            return "\n".join(_texto(i.filename, z.read(i), 1) for i in z.infolist() if not i.is_dir())
    if ext == ".pdf":
        import fitz  # opcional: pip install pymupdf
        with fitz.open(stream=data, filetype="pdf") as doc:
            return "\n".join(p.get_text() for p in doc)
    return ""

@router.post("/api/evidencia")
async def evidencia(period: str, caso: str = "", file: UploadFile = File(...)):
    _app().valid_period(period)
    data = await file.read()
    if not data or len(data) > 100 * 1024 * 1024:
        raise HTTPException(400, "Archivo vacío o mayor a 100 MB.")
    nombre = re.sub(r"[^\w.\- ]", "_", Path(file.filename).name)
    h = hashlib.sha256(data).hexdigest()
    indice, lista = _evidencias(period)
    indice.parent.mkdir(parents=True, exist_ok=True)
    previo = next((e for e in lista if e["sha256"] == h), None)
    nota = ""
    try:
        texto = _texto(nombre, data)
    except ImportError:
        texto, nota = "", "PDF guardado sin leer: falta instalar pymupdf."
    except Exception as e:
        texto, nota = "", f"Guardado, pero no se pudo leer: {e}"
    refs = sorted(_tokens(texto))[:20000]
    if not refs and not nota:
        nota = "Guardado como evidencia pendiente de clasificación (sin referencias legibles)."
    hallazgos = {}
    for b, n in HOJAS.items():
        try:
            _, idx = _indice(period, b)
        except HTTPException:
            continue
        x = [r for r in refs if r in idx]
        if x:
            hallazgos[n] = {"referencias": len(x), "ejemplos": x[:5]}
    if not previo:
        (indice.parent / f"{h[:12]}__{nombre}").write_bytes(data)
        lista.append({"nombre": nombre, "sha256": h, "fecha": datetime.now().isoformat(timespec="seconds"),
                      "caso": caso, "refs": sorted(set(refs) | _tokens(caso.split("|")[-1]))})
        indice.write_text(json.dumps(lista, ensure_ascii=False), encoding="utf-8")
    return {"duplicado": bool(previo), "referencias": len(refs), "rfc": sorted(set(RFC.findall(texto)))[:10], "hallazgos": hallazgos, "nota": nota}
