"""Diagnóstico, PDF bancario y recuperación de datos (rutas que usa centro.js)."""
import io, json, re, zipfile
from datetime import datetime
from pathlib import Path, PurePosixPath
from fastapi import APIRouter, File, HTTPException, UploadFile

router = APIRouter()
BASE = Path(__file__).parent
PISTAS = {"R6": ("Alta", "XML de complementos", "Administrador de XML", "DoctoRelacionado", "Permite ligar complemento y factura"),
          "R5": ("Alta", "UUID por factura SAP", "Área de timbrado", "Factura SAP, UUID", "Permite confirmar R5"),
          "R7": ("Media", "FBL5N por compensación", "FBL5N", "Doc.compensación, Cta.contrapartida", "Completa las compensaciones")}


def _periodo(p):
    if not re.fullmatch(r"\d{4}-\d{2}", p):
        raise HTTPException(400, "Periodo no válido")
    return BASE / "data" / p


@router.get("/api/diagnostico")
def diagnostico(period: str):
    import esm_app as a
    d = _periodo(period)
    a.ensure_period(period)
    cargas = a.read_json(d / "uploads.json", {})
    fuentes = []
    for code, spec in a.FILE_TYPES.items():
        m = cargas.get(code, {})
        hay = (d / "input" / spec["filename"]).exists()
        fuentes.append({"code": code, "label": spec["label"], "uploaded": hay,
                        "file_count": m.get("file_count", int(hay)), "rows": m.get("consolidated_rows")})
    etapas = {}
    for job, spec in a.STAGES.items():
        meta = d / f"stage_{job}.json"
        entradas = [d / "input" / a.FILE_TYPES[c]["filename"] for c in spec["files"]]
        listo = all(p.exists() for p in entradas)
        viejo = meta.exists() and listo and any(p.stat().st_mtime > meta.stat().st_mtime for p in entradas)
        etapas[job] = {"label": spec["label"], "ready": listo, "processed": meta.exists(), "stale": viejo}
    codigos = {"R6": "", "R5": "", "R7": "FBL5N_CTA"}
    return {"period": period, "stages": etapas,
            "available": [f for f in fuentes if f["uploaded"]], "missing": [f for f in fuentes if not f["uploaded"]],
            "recommendations": [dict(zip(("priority", "source", "transaction", "fields", "impact"), v), code=codigos[k])
                                for k, v in PISTAS.items()],
            "cross_period_note": "Cada periodo se procesa por separado; todavía no se ligan documentos entre meses."}


@router.post("/api/upload-bank-pdf")
async def pdf_banco(period: str, file: UploadFile = File(...)):
    try:
        from pypdf import PdfReader
    except ImportError:
        raise HTTPException(500, "Falta la librería pypdf: py -3 -m pip install pypdf")
    d = _periodo(period)
    contenido = await file.read()
    try:
        paginas = PdfReader(io.BytesIO(contenido)).pages
        lineas = [x for p in paginas for x in (p.extract_text() or "").splitlines() if x.strip()]
    except Exception as e:
        raise HTTPException(400, f"No se pudo leer el PDF: {e}")
    destino = d / "input" / "_archived" / "BANCO_PDF"
    destino.mkdir(parents=True, exist_ok=True)
    nombre = Path(file.filename or "estado.pdf").name
    (destino / f"{datetime.now():%Y%m%d_%H%M%S_%f}__{nombre}").write_bytes(contenido)
    salida = d / "bank_pdf_extraction.json"
    datos = json.loads(salida.read_text(encoding="utf-8")) if salida.exists() else {"files": []}
    datos["files"] = [x for x in datos["files"] if x["filename"] != nombre]
    datos["files"].append({"filename": nombre, "pages": len(paginas), "text_chars": sum(map(len, lineas)), "lines": lineas})
    salida.write_text(json.dumps(datos, ensure_ascii=False), encoding="utf-8")
    candidatos = sum(bool(re.search(r"\d{1,3}(,\d{3})*\.\d{2}", x) and re.search(r"\b\d{1,2}[-/ ][A-Z0-9]{2,3}\b", x)) for x in lineas)
    return {"file": {"filename": nombre, "candidate_lines": candidatos}}


@router.post("/api/recover-data-zip")
async def recuperar(period: str, file: UploadFile = File(...)):
    """Copia solo las fuentes del periodo; nunca sobrescribe."""
    destino = _periodo(period) / "input"
    destino.mkdir(parents=True, exist_ok=True)
    r = {"restored": 0, "skipped": 0, "rejected": 0}
    try:
        z = zipfile.ZipFile(io.BytesIO(await file.read()))
    except zipfile.BadZipFile:
        raise HTTPException(400, "El archivo no es un ZIP válido")
    for n in z.namelist():
        partes = PurePosixPath(n.replace("\\\\", "/")).parts
        if len(partes) < 3 or partes[-3:-1] != (period, "input"):
            continue
        nombre = Path(partes[-1]).name
        if Path(nombre).suffix.lower() not in (".xlsx", ".xlsm", ".xls"):
            r["rejected"] += 1
            continue
        datos, p = z.read(n), destino / nombre
        if p.exists():
            if p.read_bytes() == datos:
                r["skipped"] += 1
                continue
            p = p.with_name(f"{p.stem}__recuperado{p.suffix}")
        p.write_bytes(datos)
        r["restored"] += 1
    return r
