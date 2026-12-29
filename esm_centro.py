"""Historial de evidencias y bitácora de validaciones manuales (solo agrega)."""
import csv, hashlib, io, json, re, shutil
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path
from fastapi import APIRouter, HTTPException
from fastapi.responses import FileResponse, Response
from pydantic import BaseModel

BASE = Path(__file__).parent
router = APIRouter()
from esm_revision import router as _rev
router.include_router(_rev)
from esm_rutas import router as _rutas
router.include_router(_rutas)
_POOL, _TAREAS = ThreadPoolExecutor(max_workers=1), {}


def _dir(period):
    if not re.fullmatch(r"\d{4}-\d{2}", period):
        raise HTTPException(400, "Periodo no válido")
    return BASE / "data" / period


@router.get("/centro.js")
def js():
    return FileResponse(BASE / "centro.js", media_type="text/javascript", headers={"Cache-Control": "no-store"})


@router.post("/api/respaldar")
def respaldar(period: str):
    """Copia entradas y resultados por hash antes de reemplazarlos."""
    d, nuevos = _dir(period), 0
    for p in [*d.glob("input/*"), *d.glob("output/*.xlsx")]:
        if not p.is_file():
            continue
        h = hashlib.sha256(p.read_bytes()).hexdigest()[:12]
        destino = d / "historial" / f"{p.stem}__{h}{p.suffix}"
        if not destino.exists():
            destino.parent.mkdir(exist_ok=True)
            shutil.copy2(p, destino)
            nuevos += 1
    return {"copias_nuevas": nuevos}


class Validacion(BaseModel):
    period: str
    etapa: str
    case_id: str
    decision: str
    usuario: str
    motivo: str
    anterior: str = ""
    evidencia: dict = {}


@router.post("/api/validar")
def validar(v: Validacion):
    if v.decision not in ("VALIDADO MANUALMENTE", "RECHAZADO", "SEGUIMIENTO", "REVERTIDA") or not v.usuario.strip() or not v.motivo.strip():
        raise HTTPException(400, "Se requieren usuario, motivo y una decisión válida")
    reg = {**v.model_dump(), "fecha": datetime.now().isoformat(timespec="seconds")}
    with open(_dir(v.period) / "validaciones.jsonl", "a", encoding="utf-8") as f:
        f.write(json.dumps(reg, ensure_ascii=False) + "\n")
    return reg


def leer(period):
    p = _dir(period) / "validaciones.jsonl"
    return [json.loads(x) for x in p.read_text(encoding="utf-8").splitlines()] if p.exists() else []


@router.get("/api/validaciones")
def validaciones(period: str, formato: str = "json"):
    regs = leer(period)
    if formato != "csv":
        return regs
    cols = ["fecha", "usuario", "etapa", "case_id", "anterior", "decision", "motivo", "evidencia"]
    s = io.StringIO()
    w = csv.DictWriter(s, cols, extrasaction="ignore")
    w.writeheader()
    for r in regs:
        w.writerow({k: ("'" + str(x) if str(x)[:1] in "=+-@" else x) for k, x in r.items()})
    return Response("\ufeff" + s.getvalue(), media_type="text/csv",
                    headers={"Content-Disposition": f"attachment; filename=validaciones_{period}.csv"})


@router.get("/api/litros")
def litros(period: str, page: int = 1, evid: int = 0, search: str = ""):
    """Propuestas de R5 por huella de litros para revisión humana."""
    import pandas as pd
    import esm_litros
    d_ = _dir(period)
    p = d_ / "output" / f"Resultado_R5_Litros_{period}.xlsx"
    if not p.exists():
        # El cruce tarda ~1 min: corre aparte y la petición responde de inmediato.
        t = _TAREAS.get(period)
        if t and t.done() and t.exception():
            _TAREAS.pop(period)
            raise HTTPException(400, f"Procesa primero las etapas operativa y fiscal. ({t.exception()})")
        if not t or t.done():
            _TAREAS[period] = _POOL.submit(esm_litros.cruzar, d_ / "input", d_ / "output", period)
        return {"calculando": True, "rows": [], "total": 0, "page": 1, "pages": 0}
    d = pd.read_excel(p, dtype=str)
    d = d.fillna("").astype(str)
    firme = d["Resultado"].eq(esm_litros.OK) & pd.to_numeric(d["Entregas"]).ge(3)
    d = d[firme] if evid else d[~firme].sort_values("UUID por litros", ascending=False)
    if search.strip():
        d = d[d.apply(lambda c: c.str.contains(search.strip(), case=False, regex=False)).any(axis=1)]
    page, total = max(page, 1), len(d)
    rows = d.iloc[(page - 1) * 50: page * 50].to_dict("records")
    for r in rows:
        r["_case_id"] = f'R5|{r["Factura SAP"]}|{r["UUID por litros"] or r["UUID por secuencia"]}'
    return {"rows": rows, "total": total, "page": page, "pages": (total + 49) // 50}
