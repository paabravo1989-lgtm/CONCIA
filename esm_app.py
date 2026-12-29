# -*- coding: utf-8 -*-
"""Aplicación local del Proyecto ESM: carga mensual, conciliación y revisión manual."""
from __future__ import annotations

import json
import os
import re
import shutil
import threading
import uuid
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd
from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel, Field

import esm_trazabilidad
import esm_universo
import esm_resumen
import esm_litros
import esm_carga
import esm_centro

BASE = Path(__file__).resolve().parent
DATA = BASE / "data"
SEED_PERIOD = "2026-12"
SEED_XLSX = BASE / "Resultado_Trazabilidad_ESM.xlsx"
UI_FILE = BASE / "Tablero_ESM_App.html"

BLOCKS = {
    "R1": {"title": "Pedido ↔ Entrega", "sheet": "Cadena por pedido", "status": "R1 Pedido↔Entrega", "key": "Pedido", "client": "Cliente (VL06O)"},
    "R2": {"title": "Entrega ↔ Salida de mercancía", "sheet": "Cadena por pedido", "status": "R2 Entrega↔Salida", "key": "Pedido", "client": "Cliente (VL06O)"},
    "R3": {"title": "Entrega ↔ Factura", "sheet": "Cadena por pedido", "status": "R3 Entrega↔Factura", "key": "Pedido", "client": "Cliente (VL06O)"},
    "R4": {"title": "Factura ↔ Contabilidad FI", "sheet": "R4 Factura-FI", "status": "R4 Factura↔FI", "key": "Factura SD", "client": "Cliente (FBL5N)"},
    "R5": {"title": "Factura SAP ↔ CFDI", "sheet": "R5 Factura-CFDI", "status": "R5 Factura↔CFDI", "key": "UUID CFDI", "client": "Cliente"},
    "R6": {"title": "CFDI ↔ Complemento de pago", "sheet": "R6 CFDI-Complemento", "status": "R6 CFDI↔Complemento", "key": "UUID complemento", "client": "Cliente"},
    "R7": {"title": "Complemento ↔ Depósito / aplicación", "sheet": "R7 Complemento-Deposito", "status": "R7 Complemento↔Depósito", "key": "Doc. DZ", "client": "Cliente (FBL5N)"},
}

EXTRA_BLOCKS = {
    "R4B": {"title": "RV sin factura o fuera del VBFA", "sheet": "R4b RV sin factura", "key": "Doc. FI (RV)", "client": "Cliente", "status": None},
    "R6B": {"title": "Facturas PPD sin complemento", "sheet": "R6b PPD sin complemento", "key": "UUID", "client": "Cliente", "status": None},
    "R7B": {"title": "Complementos sin depósito identificado", "sheet": "R7b Complementos sin depósito", "key": "UUID", "client": "Cliente", "status": None},
}

FILE_TYPES = {
    "SE16N": {"label": "VBFA · SE16N", "description": "Cadena pedido, entrega, salida, factura y cancelación", "required": True, "filename": "SE16N.XLSX", "extensions": [".xlsx", ".xlsm"]},
    "MB51": {"label": "MB51", "description": "Movimientos de mercancía (601 / 602)", "required": True, "filename": "MB51.XLSX", "extensions": [".xlsx", ".xlsm"]},
    "VL06O": {"label": "VL06O", "description": "Entregas y destinatario de mercancía", "required": True, "filename": "VL06O.XLSX", "extensions": [".xlsx", ".xlsm"]},
    "FBL5N": {"label": "FBL5N · clientes", "description": "Partidas individuales y documentos RV / DZ", "required": True, "filename": "fbl5n_contra_partida_y_socio_de_negocio_y_nombre.XLSX", "extensions": [".xlsx", ".xlsm"]},
    "VBRK": {"label": "VBRK · facturación LS01", "description": "Universo de facturas SD para análisis y trazabilidad R4/R5", "required": False, "filename": "VBRK_LS01.XLSX", "extensions": [".xlsx", ".xlsm"]},
    "BANCO": {"label": "Auxiliar banco 110206701", "description": "Auxiliar contable SAP de la cuenta puente", "required": True, "filename": "110206701.XLSX", "extensions": [".xlsx", ".xlsm"]},
    "FBL5N_CTA": {"label": "FBL5N con contrapartida · R7", "description": "FBL5N con Cta.contrapartida, todas las cuentas", "required": True, "filename": "FBL5N_CONTRAPARTIDA.XLSX", "extensions": [".xlsx", ".xlsm"]},
    "CFDI": {"label": "CFDI emitidos · FacturasConceptos", "description": "Reporte SAT de facturas emitidas", "required": True, "filename": "ESM_FacturasConceptos.xlsx", "extensions": [".xlsx", ".xlsm"]},
    "PAGOS": {"label": "Complementos de pago", "description": "Reporte SAT de pagos emitidos", "required": True, "filename": "ESM_Pago.xlsx", "extensions": [".xlsx", ".xlsm"]},
    "VF05": {"label": "VF05", "description": "Detalle de facturación SD (validación adicional)", "required": False, "filename": "vf05.XLS", "extensions": [".xls"]},
    "SDO1": {"label": "SDO1", "description": "Pedidos / documentos de ventas (validación adicional)", "required": False, "filename": "SDO1.XLS", "extensions": [".xls"]},
}

REVIEW_STATES = {"Pendiente", "En revisión SAP", "Validado", "Corregido", "No procede"}
app = FastAPI(title="Proyecto ESM", version="5.3.3")

# R7 se integra como sección del mismo servidor y puerto; no requiere abrir otra aplicación.
try:
    from app import app as r7_review_app
    app.mount("/r7", r7_review_app)
except Exception as _r7_mount_error:
    r7_review_app = None
SHEET_CACHE = {}
QUALITY_CACHE = {}
CACHE_MTIMES = {}

# Trabajos largos fuera del ciclo HTTP: evita que el navegador quede bloqueado.
JOB_EXECUTOR = ThreadPoolExecutor(max_workers=1, thread_name_prefix="esm-stage")
JOBS = {}
JOBS_LOCK = threading.Lock()


def valid_period(period: str) -> str:
    if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period or ""):
        raise HTTPException(400, "El período debe tener formato AAAA-MM.")
    return period


def period_paths(period: str):
    p = DATA / valid_period(period)
    return p, p / "input", p / "output", p / "reviews.json", p / "uploads.json"


def queue_path(period: str) -> Path:
    root, *_ = period_paths(period)
    return root / "manual_queues.json"


def audit_log_path(period: str) -> Path:
    root, *_ = period_paths(period)
    return root / "audit_log.json"



def ensure_period(period: str):
    root, inp, out, reviews, uploads = period_paths(period)
    inp.mkdir(parents=True, exist_ok=True)
    out.mkdir(parents=True, exist_ok=True)
    return root, inp, out, reviews, uploads


def read_json(path: Path, default):
    try:
        return json.loads(path.read_text(encoding="utf-8")) if path.exists() else default
    except Exception:
        return default


def reemplazar(tmp: Path, destino: Path, intentos: int = 20):
    """Windows bloquea el archivo si está abierto (Excel, vista previa, antivirus): reintenta ~10 s."""
    for i in range(intentos):
        try:
            tmp.replace(destino)
            return
        except PermissionError:
            if i == intentos - 1:
                tmp.unlink(missing_ok=True)
                raise PermissionError(f"Cierra '{destino.name}' en Excel (o la vista previa del Explorador) y vuelve a procesar.")
            time.sleep(0.5)


def write_json(path: Path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_suffix(path.suffix + ".tmp")
    temp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    reemplazar(temp, path)


def get_result_path(period: str) -> Path:
    _, _, out, _, _ = ensure_period(period)
    return out / "Resultado_Trazabilidad_ESM.xlsx"


def workbook_available(period: str) -> bool:
    return get_result_path(period).exists()


def category(status: str) -> str:
    s = str(status or "")
    if s == "OK" or s.startswith("OK ·") or s.startswith("OK "):
        return "OK"
    if s.startswith("Probable"):
        return "Probable"
    if s.startswith("No aplica") or s.startswith("Fuera de universo") or s in ("Cancelada en SD", "Complemento cancelado"):
        return "No aplica"
    return "Por revisar"


def py_value(v):
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except Exception:
        pass
    if isinstance(v, (pd.Timestamp, datetime)):
        return v.isoformat()
    if hasattr(v, "item"):
        try:
            return v.item()
        except Exception:
            pass
    return v


def refresh_excel_cache(path: Path):
    signature = path.stat().st_mtime_ns
    key = str(path)
    if CACHE_MTIMES.get(key) != signature:
        for cache in (SHEET_CACHE, QUALITY_CACHE):
            for old_key in list(cache):
                if old_key[0] == key:
                    cache.pop(old_key, None)
        CACHE_MTIMES[key] = signature
    return signature


def read_sheet(period: str, block: str) -> pd.DataFrame:
    if block not in BLOCKS and block not in EXTRA_BLOCKS:
        raise HTTPException(400, "Bloque no válido.")
    path = get_result_path(period)
    spec = block_spec(block)
    # R4 se procesa de forma independiente y su salida vive en Resultado_R4_*.xlsx.
    # Leer la salida propia evita que el tablero consulte las hojas vacías del Excel R1-R3.
    if block == "R4":
        _, _, out, _, _ = period_paths(period)
        r4_path = out / f"Resultado_R4_Factura_FI_{period}.xlsx"
        if r4_path.exists():
            signature = refresh_excel_cache(r4_path)
            cache_key = (str(r4_path), signature, "R4_Control")
            if cache_key not in SHEET_CACHE:
                try:
                    SHEET_CACHE[cache_key] = pd.read_excel(r4_path, sheet_name="R4_Control", dtype=object)
                except Exception as e:
                    raise HTTPException(500, f"No se pudo leer el resultado R4: {e}")
            df = SHEET_CACHE[cache_key].copy()
            if "Resultado R4" in df.columns:
                def _r4_state(value):
                    text = str(value or "").strip().upper()
                    if "IMPORTE CUADRA" in text:
                        return "OK"
                    if "COMBINADO" in text:
                        return "Probable · RV combinado con otros documentos FI"
                    return "Por revisar"
                df["R4 Factura↔FI"] = df["Resultado R4"].map(_r4_state)
            return df
    # R5-R7 publican cada etapa en su propio libro; no leer las hojas vacías del consolidado R1-R3.
    stage_outputs = {
        "R5": ("fiscal", f"Resultado_R5_Factura_CFDI_{period}.xlsx", "R5 Factura-CFDI", "Estado R5"),
        "R6": ("complementos", f"Resultado_R6_Complementos_{period}.xlsx", "R6 CFDI-Complemento", "Estado R6"),
        "R7": ("aplicacion", f"Resultado_R7_Compensacion_{period}.xlsx", "R7 Complemento-Deposito", "Estado R7"),
    }
    if block in stage_outputs:
        _, _, out, _, _ = period_paths(period)
        _, filename, sheetname, status_col = stage_outputs[block]
        stage_path = out / filename
        if stage_path.exists():
            signature = refresh_excel_cache(stage_path)
            cache_key = (str(stage_path), signature, sheetname)
            if cache_key not in SHEET_CACHE:
                SHEET_CACHE[cache_key] = pd.read_excel(stage_path, sheet_name=sheetname, dtype=object)
            df = SHEET_CACHE[cache_key].copy()
            mapping = {"R5": "R5 Factura↔CFDI", "R6": "R6 CFDI↔Complemento", "R7": "R7 Complemento↔Depósito"}
            if block == "R7":
                df[mapping[block]] = df[status_col].map(lambda x: "OK" if str(x).lower().startswith("cuadra") else "Por revisar")
            else:
                df[mapping[block]] = df[status_col]
            if block == "R6" and "UUID complemento" in df.columns and "UUID" not in df.columns:
                df["UUID"] = df["UUID complemento"]
            return df
    if not path.exists():
        raise HTTPException(404, "Este período todavía no tiene una conciliación procesada.")
    signature = refresh_excel_cache(path)
    cache_key = (str(path), signature, spec["sheet"])
    if cache_key in SHEET_CACHE:
        df = SHEET_CACHE[cache_key]
    else:
        try:
            df = pd.read_excel(path, sheet_name=spec["sheet"], dtype=object)
            SHEET_CACHE[cache_key] = df
        except Exception as e:
            raise HTTPException(500, f"No se pudo leer la hoja {spec['sheet']}: {e}")
    if block == "R4" and "Resultado R4" in df.columns:
        # Normaliza el campo del motor R4 al contrato que usa el tablero.
        df = df.copy()
        df["R4 Factura↔FI"] = df["Resultado R4"].map(lambda x:
            "OK" if str(x).strip().lower() in ("ok", "conciliado", "rv único con importe coincidente") or "coincide" in str(x).lower()
            else ("Probable · revisar" if "probable" in str(x).lower() else "Por revisar"))
    if block == "R2" and "Entrega(s)" in df.columns:
        # MB51-Referencia contiene la entrega; normalizar ceros iniciales y comparar
        # contra la entrega de la cadena VBFA. La llave documental exacta confirma
        # existencia del movimiento 601; cantidades/reversas permanecen en el detalle.
        try:
            _, inp, _, _, _ = period_paths(period)
            mb_path = inp / FILE_TYPES["MB51"]["filename"]
            if mb_path.exists():
                mb = pd.read_excel(mb_path, usecols=["Referencia", "Clase de movimiento"], dtype=object)
                def _norm_doc(v):
                    s = re.sub(r"\\.0$", "", str(v or "").strip())
                    s = re.sub(r"\\D", "", s)
                    return s.lstrip("0") or ("0" if s else "")
                refs601 = set(mb.loc[mb["Clase de movimiento"].astype(str).str.strip().eq("601"), "Referencia"].map(_norm_doc))
                def _deliveries(value):
                    return [_norm_doc(x) for x in re.split(r"[,;/| ]+", str(value or "")) if _norm_doc(x)]
                matched = df["Entrega(s)"].map(lambda v: any(x in refs601 for x in _deliveries(v)))
                df = df.copy()
                df.loc[matched, "R2 Entrega↔Salida"] = "OK · Entrega localizada por referencia MB51 (601)"
        except Exception:
            pass
    if spec.get("status") and spec["status"] not in df.columns:
        raise HTTPException(500, f"No se encontró la columna de estatus {spec['status']}.")
    return df


def block_spec(block: str):
    if block in BLOCKS:
        return BLOCKS[block]
    if block in EXTRA_BLOCKS:
        return EXTRA_BLOCKS[block]
    raise HTTPException(400, "Bloque no válido.")


def row_case_key(block: str, row: dict, index: int) -> str:
    spec = block_spec(block)
    key_col = spec["key"]
    key = row.get(key_col)
    if block == "R6" and not key:
        key = row.get("Complemento")
    if block == "R5" and not key:
        key = row.get("Asignación")
    if not key:
        key = f"fila-{index + 1}"
    return str(key).strip()


def quality_rows(period: str):
    path = get_result_path(period)
    if not path.exists():
        return []
    signature = refresh_excel_cache(path)
    cache_key = (str(path), signature)
    if cache_key in QUALITY_CACHE:
        return QUALITY_CACHE[cache_key]
    try:
        df = pd.read_excel(path, sheet_name="Calidad de datos", header=None, dtype=object)
    except Exception:
        return []
    section = "General"
    rows = []
    for _, r in df.iterrows():
        a = py_value(r.iloc[0]) if len(r) > 0 else None
        b = py_value(r.iloc[1]) if len(r) > 1 else None
        c = py_value(r.iloc[2]) if len(r) > 2 else None
        if a in (None, "", "M1 · Integración y calidad de datos"):
            continue
        if str(b) == "Valor" and str(c) == "Lectura":
            section = str(a)
            continue
        if str(a) == "Archivos cargados":
            section = "Archivos cargados"
            continue
        rows.append({"section": section, "label": str(a), "value": b, "note": c})
    QUALITY_CACHE[cache_key] = rows
    return rows


def overview(period: str):
    path = get_result_path(period)
    root, inp, out, review_path, uploads_path = ensure_period(period)
    uploads = read_json(uploads_path, {})
    comments = read_json(review_path, {})
    processed_meta = read_json(root / "processed.json", None)
    independent_outputs = {
        "R4": out / f"Resultado_R4_Factura_FI_{period}.xlsx",
        "R5": out / f"Resultado_R5_Factura_CFDI_{period}.xlsx",
        "R6": out / f"Resultado_R6_Complementos_{period}.xlsx",
        "R7": out / f"Resultado_R7_Compensacion_{period}.xlsx",
    }
    has_independent_output = any(p.exists() for p in independent_outputs.values())
    queues = read_json(queue_path(period), {})
    result = {
        "period": period,
        "has_result": (path.exists() and bool(processed_meta)) or has_independent_output,
        "has_historical_result": path.exists() and not bool(processed_meta) and not has_independent_output,
        "seeded_base": period == SEED_PERIOD and path.exists() and not processed_meta and not has_independent_output,
        "blocks": [],
        "extras": [],
        "quality": [],
        "files": [],
        "review": {"total": len(comments), "en_proceso": 0, "validados": 0, "pendientes": 0},
        "source_note": "",
        "manual_queues": {"manual_completed": sum(1 for x in queues.values() if x.get("queue") == "manual_completed"), "unidentified": sum(1 for x in queues.values() if x.get("queue") == "unidentified")},
    }
    for item in comments.values():
        st = item.get("state", "Pendiente")
        if st in ("En revisión SAP",):
            result["review"]["en_proceso"] += 1
        elif st in ("Validado", "Corregido", "No procede"):
            result["review"]["validados"] += 1
        else:
            result["review"]["pendientes"] += 1
    stage_meta_files = {
        "R1": "stage_operativa.json", "R2": "stage_operativa.json", "R3": "stage_operativa.json",
        "R4": "stage_contabilidad.json", "R5": "stage_fiscal.json",
        "R6": "stage_complementos.json", "R7": "stage_aplicacion.json",
    }
    stage_output_files = {
        "R4": f"Resultado_R4_Factura_FI_{period}.xlsx",
        "R5": f"Resultado_R5_Factura_CFDI_{period}.xlsx",
        "R6": f"Resultado_R6_Complementos_{period}.xlsx",
        "R7": f"Resultado_R7_Compensacion_{period}.xlsx",
    }
    stage_meta = {code: read_json(root / filename, None) for code, filename in stage_meta_files.items()}
    r4_meta = stage_meta["R4"]
    for code, spec in BLOCKS.items():
        stage_ready = (
            bool(stage_meta.get(code))
            and ((code in ("R1", "R2", "R3") and path.exists())
                 or (code in stage_output_files and (out / stage_output_files[code]).exists()))
        )
        if result["has_result"] or stage_ready:
            try:
                df = read_sheet(period, code)
                cats = df[spec["status"]].map(category).value_counts().to_dict()
                counts = {k: int(cats.get(k, 0)) for k in ("OK", "Probable", "No aplica", "Por revisar")}
                total = len(df)
                eligible = max(total - counts["No aplica"], 0)
                pct = round(100 * counts["OK"] / eligible, 1) if eligible else 0
                if code == "R4" and r4_meta:
                    # Cobertura documental R4: vínculo FBL5N (incluye RV y otros FI)
                    # sobre universo VBRK; el detalle conserva la clasificación de cada caso.
                    pct = round(100 * float(r4_meta.get("metrics", {}).get("vinculo_directo_fbl5n", 0)) /
                                max(float(r4_meta.get("metrics", {}).get("facturas_vbrk", total)), 1), 2)
            except HTTPException:
                counts, total, pct = {k: 0 for k in ("OK", "Probable", "No aplica", "Por revisar")}, 0, 0
        else:
            counts, total, pct = {k: 0 for k in ("OK", "Probable", "No aplica", "Por revisar")}, 0, 0
        stage_file = {"R1": "stage_operativa.json", "R2": "stage_operativa.json", "R3": "stage_operativa.json",
                      "R4": "stage_contabilidad.json", "R5": "stage_fiscal.json",
                      "R6": "stage_complementos.json", "R7": "stage_aplicacion.json"}.get(code)
        stage_done = bool(read_json(root / stage_file, None)) if stage_file else False
        meta = stage_meta.get(code) or {}
        metrics = meta.get("metrics", {}) if isinstance(meta, dict) else {}
        result["blocks"].append({"code": code, "title": spec["title"], "total": total, **counts, "pct": pct,
                                 "processed": stage_done or (code in ("R1", "R2", "R3") and result["has_result"]),
                                 "metrics": metrics, "processed_records": int(meta.get("records", total) or 0) if isinstance(meta, dict) else total})

    if result["has_result"]:
        for code, spec in EXTRA_BLOCKS.items():
            try:
                extra_df = read_sheet(period, code)
                result["extras"].append({"code": code, "title": spec["title"], "total": int(len(extra_df))})
            except Exception:
                result["extras"].append({"code": code, "title": spec["title"], "total": 0})
        result["quality"] = quality_rows(period)

    for code, spec in FILE_TYPES.items():
        saved = uploads.get(code)
        _, _, _, _, _ = period_paths(period)
        files = list(inp.glob(spec["filename"]))
        exists = bool(files)
        if saved and saved.get("stored"):
            exists = (inp / saved["stored"]).exists()
        result["files"].append({
            "code": code, "label": spec["label"], "description": spec["description"],
            "required": spec["required"], "uploaded": exists,
            "filename": saved.get("original_name") if saved else (files[0].name if files else None),
            "file_count": saved.get("file_count", 1 if exists else 0) if saved else (1 if exists else 0),
            "uploaded_at": saved.get("uploaded_at") if saved else None,
        })

    if result["seeded_base"]:
        result["source_note"] = "Existe un resultado histórico heredado, pero no se muestra como resultado vigente. Carga y valida las fuentes de cada etapa; el histórico se conserva como respaldo y sólo aparecerán indicadores nuevos después de procesar los archivos actuales."
    elif path.exists():
        when = (processed_meta or {}).get("processed_at", "")
        stages = (processed_meta or {}).get("available_stages", [])
        stage_files = {"R4":"stage_contabilidad.json","R5":"stage_fiscal.json","R6":"stage_complementos.json","R7":"stage_aplicacion.json"}
        completed = [code for code, filename in stage_files.items()
                     if read_json(root / filename, None)
                     and (out / stage_output_files[code]).exists()]
        if stages == ["operativa"] and completed:
            result["source_note"] = "Operación R1–R3 y etapas procesadas: " + ", ".join(completed) + ". Los indicadores reflejan resultados por etapa; los casos probables y pendientes requieren dictamen."
        elif stages == ["operativa"]:
            result["source_note"] = "Resultado vigente: sólo Operación SAP R1–R3. Las etapas R4–R7 se publican de forma independiente al procesarlas; las tablas vacías no significan conciliación al 100%." + (f" · {when}" if when else "")
        else:
            result["source_note"] = "Conciliación procesada para este período" + (f" · {when}" if when else "") + ". Las observaciones manuales se conservan por separado."
    else:
        result["source_note"] = "Carga y valida las etapas por separado. La conciliación integral requiere las fuentes obligatorias de todas las etapas. VF05 y SDO1 son opcionales."
    return result


class CommentIn(BaseModel):
    period: str
    block: str
    record_key: str = Field(min_length=1, max_length=250)
    state: str = "Pendiente"
    analysis: str = Field(default="", max_length=10000)
    sap_reference: str = Field(default="", max_length=500)


class PeriodIn(BaseModel):
    period: str


class QueueActionIn(BaseModel):
    period: str
    block: str
    record_key: str = Field(min_length=1, max_length=250)
    queue: str
    reason: str = Field(default="", max_length=1000)
    evidence: str = Field(default="", max_length=2000)
    related_document: str = Field(default="", max_length=500)
    analysis: str = Field(default="", max_length=10000)



app.include_router(esm_centro.router)

@app.on_event("startup")
def startup():
    # No copiar automáticamente el Excel histórico a un período nuevo.
    # La línea base histórica sólo se conserva si ya existe dentro de data/2026-12.
    out = ensure_period(SEED_PERIOD)[2]
    # Precalcula el resumen para que el primer usuario no espere.
    threading.Thread(target=esm_resumen.resumen, args=(out, SEED_PERIOD), daemon=True).start()


@app.get("/", response_class=HTMLResponse)
def home():
    return HTMLResponse((BASE / "Tablero_Trazabilidad.html").read_text(encoding="utf-8"))

@app.get("/cargas", response_class=HTMLResponse)
def cargas():
    if not UI_FILE.exists():
        raise HTTPException(500, "No se encontró Tablero_ESM_App.html")
    return HTMLResponse(UI_FILE.read_text(encoding="utf-8"))


@app.get("/api/overview")
def api_overview(period: str = SEED_PERIOD):
    return overview(valid_period(period))


@app.post("/api/period")
def create_period(body: PeriodIn):
    period = valid_period(body.period)
    ensure_period(period)
    return overview(period)


STAGES = {
    "operativa": {"label": "Operación SAP · R1–R3", "files": ["SE16N", "MB51", "VL06O"]},
    "contabilidad": {"label": "Contabilidad FI · R4", "files": ["FBL5N", "VBRK"]},
    "fiscal": {"label": "Fiscal · R5", "files": ["CFDI"]},
    "complementos": {"label": "Complementos · R6", "files": ["PAGOS"]},
    "aplicacion": {"label": "Aplicación de cobros · R7", "files": ["FBL5N_CTA"]},
}

# Campos distintivos: evitan aceptar VBRK como si fuera VBFA/SE16N, o un reporte equivocado.
EXPECTED_HEADERS = {
    "SE16N": [{"documento anterior", "tp.doc.anterior"}, {"doc.com.subsig.", "documento subsiguiente", "doc.com.subsig"}],
    "MB51": [{"clase de movimiento", "cl.movimiento", "mov."}, {"material", "material"}],
    "VL06O": [{"entrega", "documento entrega", "entrega"}],
    "FBL5N": [{"nº documento", "no documento", "documento"}, {"clase de documento", "clase"}],
    "VBRK": [{"doc.facturación", "documento de facturación", "doc facturacion"}, {"clase de factura", "clase factura"}],
    "BANCO": [{"nº documento", "no documento", "documento"}, {"importe en moneda local", "importe", "importe en ml"}],
    "FBL5N_CTA": [{"nº documento"}, {"cta.contrapartida"}, {"doc.compensación"}],
    "CFDI": [{"uuid"}, {"rfc receptor", "rfcreceptor"}],
    "PAGOS": [{"uuid"}, {"rfc receptor", "rfcreceptor"}],
}

def _norm_header(value):
    import unicodedata
    value = unicodedata.normalize("NFKD", str(value or "")).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", " ", value).strip()

def inspect_upload(file_code: str, content: bytes, filename: str):
    """Valida que el contenido sea el reporte esperado antes de reemplazar una carga previa."""
    if file_code in ("VF05", "SDO1"):
        return {"valid": True, "note": "Archivo opcional; la estructura se validará durante su lectura."}
    try:
        from io import BytesIO
        book = pd.ExcelFile(BytesIO(content))
        if file_code == "CFDI":
            sheet = "Facturas" if "Facturas" in book.sheet_names else book.sheet_names[0]
            # El SAT coloca encabezados en la fila 3; buscar encabezados reales en las primeras 8 filas.
            raw = pd.read_excel(book, sheet_name=sheet, header=None, nrows=8, dtype=object)
            candidates = []
            for _, row in raw.iterrows():
                vals = [_norm_header(x) for x in row.tolist() if pd.notna(x)]
                if "uuid" in vals and any("rfc receptor" in x for x in vals):
                    candidates = vals; break
            if not candidates:
                raise ValueError("No se localizaron UUID y RFC receptor en la hoja Facturas.")
            return {"valid": True, "sheet": sheet, "note": "Estructura SAT de facturas reconocida."}
        sheet = "XML" if file_code == "PAGOS" and "XML" in book.sheet_names else book.sheet_names[0]
        df = pd.read_excel(book, sheet_name=sheet, nrows=5, dtype=object)
        headers = {_norm_header(c) for c in df.columns}
        missing = []
        for alternatives in EXPECTED_HEADERS.get(file_code, []):
            normalized = {_norm_header(x) for x in alternatives}
            if not (headers & normalized):
                missing.append(" / ".join(sorted(alternatives)))
        # VBRK no es VBFA: rechazo explícito aunque comparta columnas generales.
        if file_code == "SE16N" and any("doc facturacion" in h for h in headers) and not any("documento anterior" in h for h in headers):
            raise ValueError("El archivo parece ser VBRK (facturas), no VBFA/SE16N (flujo documental). Cárgalo en el módulo correspondiente; no se reemplazó ninguna carga.")
        if missing:
            raise ValueError("No coincide con el reporte esperado. Faltan campos distintivos: " + "; ".join(missing))
        return {"valid": True, "sheet": sheet, "note": "Encabezados reconocidos: " + ", ".join(list(df.columns)[:8])}
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(400, f"No se aceptó {filename} como {FILE_TYPES[file_code]['label']}: {exc}")

def detectar_tipo(content: bytes, nombre: str) -> str:
    from io import BytesIO
    if "110206701" in nombre:
        return "BANCO"
    hojas = pd.ExcelFile(BytesIO(content)).sheet_names
    orden = ["CFDI"] if "Facturas" in hojas else ["PAGOS", "SE16N", "VBRK", "MB51", "FBL5N_CTA", "FBL5N", "VL06O"]
    for code in orden:
        try:
            inspect_upload(code, content, nombre)
            return code
        except HTTPException:
            pass
    raise HTTPException(400, f"No reconocí el tipo de reporte de {nombre}. Usa 'Subir información' y elige el tipo.")


@app.post("/api/detectar")
async def detectar(file: UploadFile = File(...)):
    code = detectar_tipo(await file.read(), Path(file.filename or "").name)
    return {"code": code, "label": FILE_TYPES[code]["label"]}


@app.get("/api/seguimiento")
def seguimiento():
    filas = []
    for d in sorted(p for p in DATA.iterdir() if p.is_dir() and re.fullmatch(r"\d{4}-\d{2}", p.name)):
        etapas = esm_resumen.resumen(d / "output", d.name)["etapas"] if (d / "output").exists() else []
        archivos = [{"nombre": f.name, "fecha": datetime.fromtimestamp(f.stat().st_mtime).strftime("%d/%m %H:%M")}
                    for f in sorted((d / "input").glob("*")) if f.is_file()]
        filas.append({"periodo": d.name, "etapas": {e["cod"]: [e["ok"], e["base"], e["pct"]] for e in etapas}, "archivos": archivos})
    return filas


@app.post("/api/upload/{file_code}")
async def upload_file(file_code: str, period: str, file: UploadFile = File(...)):
    """Carga idempotente: conserva originales, rechaza duplicados exactos y consolida cortes."""
    import hashlib
    from io import BytesIO

    period = valid_period(period)
    if file_code not in FILE_TYPES:
        raise HTTPException(404, "Tipo de archivo no reconocido.")
    spec = FILE_TYPES[file_code]
    extension = Path(file.filename or "").suffix.lower()
    if extension not in spec["extensions"]:
        raise HTTPException(400, f"{spec['label']} requiere archivo {', '.join(spec['extensions'])}.")
    content = await file.read()
    if not content:
        raise HTTPException(400, "El archivo está vacío.")
    if len(content) > 150 * 1024 * 1024:
        raise HTTPException(413, "El archivo supera el límite de 150 MB.")
    original_name = Path(file.filename or "archivo").name
    validation = inspect_upload(file_code, content, original_name)

    _, inp, _, _, uploads_path = ensure_period(period)
    uploads = read_json(uploads_path, {})
    previous = uploads.get(file_code, {})
    files_history = previous.get("files", []) if isinstance(previous, dict) else []
    sha256 = hashlib.sha256(content).hexdigest()
    if any(x.get("sha256") == sha256 for x in files_history):
        raise HTTPException(409, f"Este archivo ya fue cargado en {period}. No se duplicó.")

    target = inp / spec["filename"]
    added_rows = None
    total_rows = None
    if target.exists() and extension in (".xlsx", ".xlsm"):
        try:
            temp_target, added_rows, total_rows = esm_carga.consolidar(target, content, file_code)
            reemplazar(temp_target, target)
        except HTTPException:
            raise
        except Exception as exc:
            raise HTTPException(400, f"No se pudo consolidar el archivo: {exc}")
    else:
        temp_target = target.with_suffix(target.suffix + ".tmp")
        temp_target.write_bytes(content)
        reemplazar(temp_target, target)
        if extension in (".xlsx", ".xlsm"):
            try:
                total_rows = len(pd.read_excel(BytesIO(content), dtype=object))
                added_rows = total_rows
            except Exception:
                pass

    archive = inp / "_archived" / file_code
    archive.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    original_copy = archive / f"{stamp}__{original_name}"
    original_copy.write_bytes(content)
    files_history.append({
        "original_name": original_name,
        "stored_original": str(original_copy.relative_to(inp)),
        "uploaded_at": datetime.now().isoformat(timespec="seconds"),
        "size": len(content), "sha256": sha256, "validation": validation,
        "rows_in_file": total_rows, "new_rows": added_rows,
    })
    uploads[file_code] = {
        "original_name": original_name, "stored": spec["filename"],
        "uploaded_at": datetime.now().isoformat(timespec="seconds"),
        "size": len(content), "sha256": sha256, "validation": validation,
        "supersedes_previous": False, "file_count": len(files_history), "files": files_history,
        "consolidated_rows": total_rows,
    }
    write_json(uploads_path, uploads)
    return {"ok": True, "file": {"code": file_code, "label": spec["label"], "filename": original_name,
            "stored": spec["filename"], "size": len(content), "validation": validation,
            "new_rows": added_rows, "consolidated_rows": total_rows, "file_count": len(files_history)},
            "overview": overview(period)}


@app.get("/api/resumen")
def api_resumen(period: str = SEED_PERIOD):
    return esm_resumen.resumen(ensure_period(valid_period(period))[2], period)

@app.post("/api/xml")
async def api_xml(period: str, file: UploadFile = File(...)):
    """Recibe ZIP de XML o ZIP/XLSX con el reporte estructurado DoctoRelacionado."""
    period = valid_period(period)
    inp = ensure_period(period)[1]
    content = await file.read()
    if not content:
        raise HTTPException(400, "El archivo está vacío.")
    import hashlib, re
    ext = Path(file.filename or "").suffix.lower()
    if ext not in (".zip", ".xlsx", ".xlsm"):
        raise HTTPException(400, "Carga un ZIP con XML/Excel DoctoRelacionado o un XLSX directo.")
    digest = hashlib.sha256(content).hexdigest()[:12]
    safe = re.sub(r"[^A-Za-z0-9_.-]+", "_", Path(file.filename or "DoctoRelacionado.zip").name)
    target = inp / f"XML_complementos_{digest}_{safe}"
    tmp = inp / f".XML_complementos_{digest}.tmp{ext}"
    tmp.write_bytes(content)
    try:
        rel, errors = esm_resumen.leer_xml_zip(tmp)
        if rel.empty:
            raise ValueError("No se encontraron relaciones DoctoRelacionado (UUID + IdDocumento).")
    except Exception as exc:
        tmp.unlink(missing_ok=True)
        raise HTTPException(400, f"Archivo de complementos no aceptado: {exc}")
    # Conservar cada corte; nunca reemplazar el archivo anterior.
    if ext == ".zip":
        tmp.replace(target)
    else:
        final = inp / f"XML_complementos_{digest}_{Path(safe).stem}{ext}"
        tmp.replace(final)
        target = final
    return {"ok": True, "period": period, "stored": target.name,
            "relationship_rows": int(len(rel)), "complements": int(rel["UUID complemento"].nunique()),
            "parse_errors": int(errors), "message": "Relaciones DoctoRelacionado leídas y almacenadas. Ejecuta R6 para publicar la conciliación."}

@app.post("/api/confirmar-sociedad")
def api_confirmar(period: str = SEED_PERIOD):
    cfg = read_json(DATA / "config.json", {})
    cfg.update({"sociedad_L001_rfc": "ESM110510CA2", "confirmada_el": datetime.now().isoformat(timespec="seconds")})
    write_json(DATA / "config.json", cfg)
    return _process_fiscal_stage("fiscal", valid_period(period))

@app.post("/api/criterio-litros")
def api_litros(period: str = SEED_PERIOD):
    period = valid_period(period)
    _, inp, out = ensure_period(period)
    try:
        esm_litros.cruzar(inp, out, period)
    except FileNotFoundError:
        raise HTTPException(400, "Procesa primero las etapas operativa y fiscal.")
    cfg = read_json(DATA / "config.json", {})
    cfg["criterio_litros_aceptado"] = datetime.now().isoformat(timespec="seconds")
    write_json(DATA / "config.json", cfg)
    return {"ok": True}

@app.get("/api/stages")
def api_stages(period: str = SEED_PERIOD):
    period = valid_period(period)
    _, inp, _, _, uploads_path = ensure_period(period)
    uploads = read_json(uploads_path, {})
    stage_meta_files = {"operativa":"stage_operativa.json","contabilidad":"stage_contabilidad.json",
                        "fiscal":"stage_fiscal.json","complementos":"stage_complementos.json",
                        "aplicacion":"stage_aplicacion.json"}
    result = []
    for code, spec in STAGES.items():
        files = []
        for fcode in spec["files"]:
            meta = uploads.get(fcode, {})
            files.append({"code": fcode, "label": FILE_TYPES[fcode]["label"],
                          "uploaded": (inp / FILE_TYPES[fcode]["filename"]).exists(),
                          "filename": meta.get("original_name"), "file_count": meta.get("file_count", 1 if (inp / FILE_TYPES[fcode]["filename"]).exists() else 0),
                          "files": meta.get("files", []), "validation": meta.get("validation")})
        result.append({"code": code, "label": spec["label"], "files": files,
                       "ready": all(x["uploaded"] for x in files),
                       "processed": read_json((DATA / period) / stage_meta_files[code], None)})
    return {"period": period, "stages": result,
            "note": "Cada etapa se carga, valida y procesa de forma independiente. Los resultados publicados por etapa se conservan y se muestran en el tablero general."}

@app.post("/api/validate-stage/{stage_code}")
def validate_stage(stage_code: str, body: PeriodIn):
    period = valid_period(body.period)
    if stage_code not in STAGES:
        raise HTTPException(404, "Etapa no reconocida.")
    _, inp, _, _, uploads_path = ensure_period(period)
    uploads = read_json(uploads_path, {})
    spec = STAGES[stage_code]
    checks = []
    for code in spec["files"]:
        path = inp / FILE_TYPES[code]["filename"]
        meta = uploads.get(code, {})
        if not path.exists():
            checks.append({"code": code, "ok": False, "message": "Archivo pendiente de carga."})
            continue
        try:
            data = path.read_bytes()
            result = inspect_upload(code, data, meta.get("original_name", path.name))
            checks.append({"code": code, "ok": True, "message": result.get("note", "Estructura válida.")})
        except Exception as exc:
            checks.append({"code": code, "ok": False, "message": str(exc)})
    return {"stage": stage_code, "label": spec["label"], "ready": all(x["ok"] for x in checks), "checks": checks,
            "next": "La etapa está validada para integrarse al proceso general." if all(x["ok"] for x in checks) else "Corrige los archivos señalados antes de continuar."}


def _process_stage_sync(stage_code: str, body: PeriodIn):
    """Ejecuta el motor real de una etapa sin exigir las fuentes de las demás."""
    period = valid_period(body.period)
    if stage_code == "contabilidad":
        import hashlib, time, uuid
        _, inp, out, _, uploads_path = ensure_period(period)
        required_r4 = ["FBL5N", "VBRK"]
        missing_r4 = [FILE_TYPES[c]["label"] for c in required_r4
                      if not (inp / FILE_TYPES[c]["filename"]).exists()]
        if missing_r4:
            raise HTTPException(400, {"message": "Faltan fuentes para R4 v3.0.", "missing": missing_r4})
        started = time.perf_counter()
        try:
            vbrk_path = inp / FILE_TYPES["VBRK"]["filename"]
            fbl_path = inp / FILE_TYPES["FBL5N"]["filename"]
            en_periodo, fuera = esm_carga.facturas_del_periodo(vbrk_path, fbl_path)
            recorte = out / "_VBRK_periodo.xlsx"
            en_periodo.to_excel(recorte, index=False)
            fbl_r4, derivada = esm_carga.fbl5n_con_factura(fbl_path, out / "_FBL5N_R4.xlsx")
            detail, exceptions, fdetail, metrics = esm_trazabilidad.bloque_r4_v3_archivos(
                str(recorte), str(fbl_r4))
            metrics["factura_tomada_de_asignacion"] = derivada
            metrics["fuera_de_universo"] = fuera
            report = out / f"Resultado_R4_Factura_FI_{period}.xlsx"
            temp_report = report.with_name(report.stem + ".tmp.xlsx")
            with pd.ExcelWriter(temp_report, engine="openpyxl") as writer:
                detail.to_excel(writer, sheet_name="R4_Control", index=False)
                exceptions.to_excel(writer, sheet_name="R4_Excepciones", index=False)
                fdetail.to_excel(writer, sheet_name="FBL5N_Detalle", index=False)
                pd.DataFrame([
                    {"Fuente": "VBRK", "Archivo": vbrk_path.name, "Filas": int(pd.read_excel(vbrk_path, usecols=["Doc.facturación"], dtype=str).shape[0])},
                    {"Fuente": "FBL5N", "Archivo": fbl_path.name, "Filas": int(pd.read_excel(fbl_r4, usecols=["Doc.facturación"], dtype=str).shape[0])},
                ]).to_excel(writer, sheet_name="Control_Fuentes", index=False)
                pd.DataFrame([{"Indicador": k, "Resultado": v} for k, v in metrics.items()]).to_excel(
                    writer, sheet_name="Resumen_R4", index=False)
            reemplazar(temp_report, report)
            uploads = read_json(uploads_path, {})
            sources = {}
            for code, path in [("VBRK", vbrk_path), ("FBL5N", fbl_path)]:
                raw = path.read_bytes()
                digest = hashlib.sha256(raw).hexdigest()
                sources[code] = {"file": path.name, "sha256": digest,
                                 "size": len(raw), "mtime": datetime.fromtimestamp(path.stat().st_mtime).isoformat(timespec="seconds"),
                                 "uploaded_at": uploads.get(code, {}).get("uploaded_at")}
                uploads.setdefault(code, {}).update({"sha256": digest, "size": len(raw),
                    "last_processed_at": datetime.now().isoformat(timespec="seconds")})
            write_json(uploads_path, uploads)
            elapsed = round(time.perf_counter() - started, 3)
            meta = {"run_id": str(uuid.uuid4()), "processed_at": datetime.now().isoformat(timespec="seconds"), "stage": "contabilidad",
                    "stage_label": STAGES["contabilidad"]["label"], "records": metrics["facturas_vbrk"],
                    "metrics": metrics, "sources": sources, "duration_seconds": elapsed,
                    "report": report.name, "rules_version": "R4-v3.0.1"}
            write_json((DATA / period) / "stage_contabilidad.json", meta)
            audit_path = audit_log_path(period)
            audit = read_json(audit_path, [])
            if not isinstance(audit, list): audit = []
            audit.append({"event": "stage_processed", **meta})
            write_json(audit_path, audit)
            return {"ok": True, "period": period, **meta, "report_path": str(report)}
        except HTTPException:
            raise
        except Exception as exc:
            raise HTTPException(500, f"No se pudo procesar R4 v3.0: {type(exc).__name__}: {exc}")
    if stage_code in ("fiscal", "complementos", "aplicacion"):
        return _process_fiscal_stage(stage_code, period)
    if stage_code != "operativa":
        raise HTTPException(501, "Etapa no habilitada.")
    _, inp, out, _, uploads_path = ensure_period(period)
    required = ["SE16N", "MB51", "VL06O"]
    missing = [FILE_TYPES[c]["label"] for c in required if not (inp / FILE_TYPES[c]["filename"]).exists()]
    if missing:
        raise HTTPException(400, {"message": "Faltan fuentes para R1–R3.", "missing": missing})
    try:
        # Importa las tres fuentes usando el mismo lector del motor productivo.
        vbfa_path = inp / FILE_TYPES["SE16N"]["filename"]
        mb51_path = inp / FILE_TYPES["MB51"]["filename"]
        vl06o_path = inp / FILE_TYPES["VL06O"]["filename"]
        vbfa = esm_trazabilidad.leer_vbfa(str(vbfa_path))
        mb51 = pd.read_excel(mb51_path, dtype=str)
        vl06o = pd.read_excel(vl06o_path, dtype=str)
        if vbfa.empty:
            raise ValueError("SE16N se leyó correctamente, pero no contiene relaciones VBFA tipo C para analizar.")
        for col in ["Referencia", "Clase de movimiento", "Ctd.en UM entrada", "Material", "Fe.contabilización"]:
            if col not in mb51.columns:
                raise ValueError(f"MB51 no contiene la columna requerida: {col}.")
        for col in ["Entrega", "Documento compras", "Destinatario mcía."]:
            if col not in vl06o.columns:
                raise ValueError(f"VL06O no contiene la columna requerida: {col}.")
        D = {"vbfa": vbfa, "mb51": mb51, "vl06o": vl06o}
        result = esm_trazabilidad.bloque_cadena(D)
        if result is None or result.empty:
            raise ValueError("El motor no generó registros para R1–R3. Revisa el alcance y filtros de los reportes.")
        result = esm_universo.ajustar_cadena(result, vl06o, mb51)
        univ, _ = esm_universo.universo(inp)
        os.makedirs(out, exist_ok=True)
        # Reporte operativo específico y salida canónica consumida por el tablero.
        xlsx = out / f"Resultado_Operativo_R1_R3_{period}.xlsx"
        canonical = get_result_path(period)
        def write_operational_report(path):
            with pd.ExcelWriter(path, engine="openpyxl") as writer:
                result.to_excel(writer, sheet_name="Cadena por pedido", index=False)
                for col in ["R1 Pedido↔Entrega", "R2 Entrega↔Salida", "R3 Entrega↔Factura"]:
                    summary = result[col].fillna("Sin clasificar").value_counts().rename_axis("Estado").reset_index(name="Registros")
                    summary.to_excel(writer, sheet_name=col[:31].replace("↔", "_"), index=False)
                pd.DataFrame([
                    {"Fuente": "SE16N", "Archivo": vbfa_path.name, "Filas leídas": len(vbfa)},
                    {"Fuente": "MB51", "Archivo": mb51_path.name, "Filas leídas": len(mb51)},
                    {"Fuente": "VL06O", "Archivo": vl06o_path.name, "Filas leídas": len(vl06o)},
                ]).to_excel(writer, sheet_name="Control_Fuentes", index=False)
                univ.to_excel(writer, sheet_name="Universos_y_cobertura", index=False)
        temp_xlsx = xlsx.with_name(xlsx.stem + ".tmp.xlsx")
        write_operational_report(temp_xlsx)
        reemplazar(temp_xlsx, xlsx)
        temp_canonical = canonical.with_name(canonical.stem + ".tmp.xlsx")
        with pd.ExcelWriter(temp_canonical, engine="openpyxl") as writer:
            result.to_excel(writer, sheet_name="Cadena por pedido", index=False)
            empty_specs = {
                "R4 Factura-FI": ["Factura SD", "R4 Factura↔FI"],
                "R5 Factura-CFDI": ["Doc. FI (RV)", "R5 Factura↔CFDI"],
                "R6 CFDI-Complemento": ["UUID", "R6 CFDI↔Complemento"],
                "R7 Complemento-Deposito": ["Doc. DZ", "R7 Complemento↔Depósito"],
                "R4b RV sin factura": ["Doc. FI (RV)", "Motivo"],
                "R6b PPD sin complemento": ["UUID", "Pendiente de complemento"],
                "R7b Complementos sin depósito": ["UUID", "Sin depósito identificado"],
            }
            for sheet, cols in empty_specs.items():
                pd.DataFrame(columns=cols).to_excel(writer, sheet_name=sheet, index=False)
            pd.DataFrame(columns=["Sección", "Valor", "Lectura"]).to_excel(writer, sheet_name="Calidad de datos", index=False)
        reemplazar(temp_canonical, canonical)
        counts = {}
        for key in ["R1 Pedido↔Entrega", "R2 Entrega↔Salida", "R3 Entrega↔Factura"]:
            counts[key] = {str(k): int(v) for k, v in result[key].value_counts(dropna=False).to_dict().items()}
        meta = {
            "processed_at": datetime.now().isoformat(timespec="seconds"),
            "stage": stage_code,
            "records": int(len(result)),
            "sources": {"SE16N": int(len(vbfa)), "MB51": int(len(mb51)), "VL06O": int(len(vl06o))},
            "counts": counts,
            "report": xlsx.name,
        }
        write_json((DATA / period) / "stage_operativa.json", meta)
        processed = read_json((DATA / period) / "processed.json", {})
        if not isinstance(processed, dict): processed = {}
        stages_done = set(processed.get("available_stages", []))
        stages_done.add("operativa")
        stage_results = processed.get("stage_results", {}) if isinstance(processed.get("stage_results", {}), dict) else {}
        stage_results["operativa"] = {"records": meta["records"], "report": xlsx.name}
        processed.update({"processed_at": meta["processed_at"], "period": period,
                          "available_stages": sorted(stages_done), "stage_results": stage_results})
        write_json((DATA / period) / "processed.json", processed)
        return {"ok": True, "period": period, **meta, "report_path": str(xlsx), "canonical_report": canonical.name}
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(500, f"No se pudo procesar R1–R3: {type(exc).__name__}: {exc}")


def _run_stage_job(job_id: str, stage_code: str, body: PeriodIn):
    with JOBS_LOCK:
        JOBS[job_id]["status"] = "running"
        JOBS[job_id]["message"] = "Procesando archivos y construyendo resultados…"
    try:
        result = _process_stage_sync(stage_code, body)
        with JOBS_LOCK:
            JOBS[job_id].update({"status": "completed", "message": "Proceso terminado.", "result": result})
    except HTTPException as exc:
        detail = exc.detail
        with JOBS_LOCK:
            JOBS[job_id].update({"status": "error", "message": str(detail), "http_status": exc.status_code})
    except Exception as exc:
        with JOBS_LOCK:
            JOBS[job_id].update({"status": "error", "message": f"{type(exc).__name__}: {exc}"})


@app.post("/api/process-stage/{stage_code}")
def process_stage(stage_code: str, body: PeriodIn):
    """Encola el procesamiento para que la interfaz pueda consultar su avance."""
    if stage_code not in STAGES:
        raise HTTPException(404, "Etapa no reconocida.")
    period = valid_period(body.period)
    job_id = str(uuid.uuid4())
    with JOBS_LOCK:
        # Mantener un historial acotado en memoria.
        if len(JOBS) > 100:
            for old_id in list(JOBS)[:50]:
                if JOBS[old_id].get("status") in ("completed", "error"):
                    JOBS.pop(old_id, None)
        JOBS[job_id] = {"job_id": job_id, "status": "queued", "stage": stage_code,
                        "period": period, "message": "Trabajo recibido; esperando ejecución."}
    JOB_EXECUTOR.submit(_run_stage_job, job_id, stage_code, body)
    return {"ok": True, "job_id": job_id, "status": "queued", "message": "Procesamiento iniciado."}


@app.get("/api/jobs/{job_id}")
def get_job(job_id: str):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if not job:
            raise HTTPException(404, "No se encontró el trabajo. Si reiniciaste el servidor, vuelve a iniciar el procesamiento.")
        return dict(job)

@app.post("/api/process")
def process_period(body: PeriodIn):
    period = valid_period(body.period)
    _, inp, out, _, _ = ensure_period(period)
    missing = [spec["label"] for code, spec in FILE_TYPES.items()
               if spec["required"] and not (inp / spec["filename"]).exists()]
    if missing:
        raise HTTPException(400, {"message": "Faltan archivos obligatorios.", "missing": missing})
    try:
        # Verificar nuevamente todas las fuentes justo antes del motor.
        for code, meta in FILE_TYPES.items():
            source = inp / meta["filename"]
            if meta["required"] and source.exists():
                inspect_upload(code, source.read_bytes(), source.name)
        result_path = esm_trazabilidad.ejecutar(str(inp), str(out))
        write_json((DATA / period) / "processed.json", {
            "processed_at": datetime.now().isoformat(timespec="seconds"),
            "files": [p.name for p in inp.iterdir() if p.is_file()],
        })
    except Exception as e:
        # Devolver error útil en la interfaz sin ocultar el detalle técnico.
        raise HTTPException(500, f"No se pudo procesar el período: {type(e).__name__}: {e}")
    return {"ok": True, "result": Path(result_path).name, "overview": overview(period)}


@app.get("/api/data")
def api_data(period: str = SEED_PERIOD, block: str = "R1", status: str = "Por revisar",
             search: str = "", page: int = 1, limit: int = 50):
    period = valid_period(period)
    if block not in BLOCKS and block not in EXTRA_BLOCKS:
        raise HTTPException(400, "Bloque no válido.")
    if page < 1:
        page = 1
    limit = min(max(limit, 10), 200)
    df = read_sheet(period, block)
    spec = block_spec(block)
    status_col = spec.get("status")
    df = df.copy()
    if status_col:
        df["__category"] = df[status_col].map(category)
        if status and status != "Todos":
            df = df[df["__category"] == status]
    else:
        df["__category"] = "Por revisar"
        if status not in ("Todos", "Por revisar", ""):
            df = df.iloc[0:0]
    # Los casos enviados a bandejas manuales dejan de aparecer en la cola activa.
    queued = read_json(queue_path(period), {})
    if queued:
        keep = []
        for idx, (_, sr) in enumerate(df.iterrows()):
            raw = {str(k): py_value(v) for k, v in sr.drop(labels=["__category"]).to_dict().items()}
            key = row_case_key(block, raw, idx)
            keep.append(f"{block}|{key}" not in queued)
        df = df.loc[keep]
    if search.strip():
        needle = search.strip().lower()
        mask = df.astype(str).apply(lambda col: col.str.lower().str.contains(needle, na=False, regex=False)).any(axis=1)
        df = df[mask]
    total = len(df)
    start = (page - 1) * limit
    page_df = df.iloc[start:start + limit]
    _, _, _, review_path, _ = period_paths(period)
    comments = read_json(review_path, {})
    rows = []
    for offset, (_, sr) in enumerate(page_df.iterrows(), start=start):
        row = {str(k): py_value(v) for k, v in sr.drop(labels=["__category"]).to_dict().items()}
        record_key = row_case_key(block, row, offset)
        case_id = f"{block}|{record_key}"
        review = comments.get(case_id, {})
        row["_case_key"] = record_key
        row["_case_id"] = case_id
        row["_category"] = sr["__category"]
        row["_review_state"] = review.get("state", "Sin comentario")
        row["_has_comment"] = bool(review.get("analysis") or review.get("sap_reference"))
        row["_review"] = review
        rows.append(row)
    return {"block": block, "title": spec["title"], "status_column": status_col,
            "columns": list(df.columns.drop(labels=["__category"])), "rows": rows, "total": total,
            "page": page, "limit": limit, "pages": (total + limit - 1) // limit}


@app.post("/api/comments")
def save_comment(body: CommentIn):
    period = valid_period(body.period)
    if body.block not in BLOCKS and body.block not in EXTRA_BLOCKS:
        raise HTTPException(400, "Bloque no válido.")
    if body.state not in REVIEW_STATES:
        raise HTTPException(400, "Estado de revisión no válido.")
    _, _, _, review_path, _ = period_paths(period)
    comments = read_json(review_path, {})
    case_id = f"{body.block}|{body.record_key.strip()}"
    if not body.analysis.strip() and not body.sap_reference.strip() and body.state == "Pendiente":
        comments.pop(case_id, None)
    else:
        previous = comments.get(case_id, {})
        comments[case_id] = {
            "block": body.block, "record_key": body.record_key.strip(), "state": body.state,
            "analysis": body.analysis.strip(), "sap_reference": body.sap_reference.strip(),
            "created_at": previous.get("created_at", datetime.now().isoformat(timespec="seconds")),
            "updated_at": datetime.now().isoformat(timespec="seconds"),
        }
    write_json(review_path, comments)
    return {"ok": True, "case_id": case_id, "review": comments.get(case_id), "overview": overview(period)}


@app.get("/api/queues")
def get_queues(period: str = SEED_PERIOD, queue: str = "all"):
    period = valid_period(period)
    data = read_json(queue_path(period), {})
    items = [v for v in data.values() if queue == "all" or v.get("queue") == queue]
    items.sort(key=lambda x: x.get("updated_at", ""), reverse=True)
    return {"period": period, "items": items, "counts": {
        "manual_completed": sum(1 for x in data.values() if x.get("queue") == "manual_completed"),
        "unidentified": sum(1 for x in data.values() if x.get("queue") == "unidentified")}}


@app.post("/api/queues/action")
def queue_action(body: QueueActionIn):
    period = valid_period(body.period)
    if body.block not in BLOCKS and body.block not in EXTRA_BLOCKS:
        raise HTTPException(400, "Bloque no válido.")
    if body.queue not in ("manual_completed", "unidentified", "reopen"):
        raise HTTPException(400, "Acción de bandeja no válida.")
    root, _, _, _, _ = ensure_period(period)
    path = queue_path(period)
    data = read_json(path, {})
    case_id = f"{body.block}|{body.record_key.strip()}"
    previous = data.get(case_id, {})
    now = datetime.now().isoformat(timespec="seconds")
    history = previous.get("history", [])
    event = {"action": body.queue, "reason": body.reason.strip(), "evidence": body.evidence.strip(),
             "related_document": body.related_document.strip(), "analysis": body.analysis.strip(), "at": now}
    history.append(event)
    if body.queue == "reopen":
        data.pop(case_id, None)
        current = None
    else:
        current = {"case_id": case_id, "period": period, "block": body.block,
                   "record_key": body.record_key.strip(), "queue": body.queue,
                   "reason": body.reason.strip(), "evidence": body.evidence.strip(),
                   "related_document": body.related_document.strip(), "analysis": body.analysis.strip(),
                   "created_at": previous.get("created_at", now), "updated_at": now, "history": history}
        data[case_id] = current
    write_json(path, data)
    log = read_json(audit_log_path(period), [])
    log.append({"case_id": case_id, **event, "queue_after": body.queue})
    write_json(audit_log_path(period), log)
    return {"ok": True, "case": current, "counts": get_queues(period)["counts"]}


@app.get("/api/export-audit")
def export_audit(period: str = SEED_PERIOD):
    period = valid_period(period)
    source = get_result_path(period)
    if not source.exists():
        raise HTTPException(404, "No hay resultado procesado para este período.")
    root, inp, out, review_path, uploads_path = ensure_period(period)
    target = out / f"Expediente_Auditoria_ESM_{period}.xlsx"
    queues = read_json(queue_path(period), {})
    reviews = read_json(review_path, {})
    uploads = read_json(uploads_path, {})
    with pd.ExcelWriter(target, engine="openpyxl") as writer:
        # Conserva todas las hojas del resultado fuente sin alterar sus datos.
        xls = pd.ExcelFile(source)
        for sheet in xls.sheet_names:
            df = pd.read_excel(source, sheet_name=sheet, dtype=object)
            safe = sheet[:31]
            df.to_excel(writer, sheet_name=safe, index=False)
        pd.DataFrame([{"Código": k, "Archivo original": v.get("original_name"), "Archivo almacenado": v.get("stored"),
                       "Fecha de carga": v.get("uploaded_at"), "Bytes": v.get("size")} for k,v in uploads.items()]).to_excel(writer, sheet_name="Archivos_cargados", index=False)
        qrows=[]
        for item in queues.values():
            qrows.append({"Periodo":item.get("period"),"Bandeja":item.get("queue"),"Módulo":item.get("block"),
                          "Clave":item.get("record_key"),"Motivo":item.get("reason"),"Evidencia":item.get("evidence"),
                          "Documento relacionado":item.get("related_document"),"Análisis":item.get("analysis"),
                          "Creado":item.get("created_at"),"Actualizado":item.get("updated_at")})
        pd.DataFrame(qrows, columns=["Periodo","Bandeja","Módulo","Clave","Motivo","Evidencia","Documento relacionado","Análisis","Creado","Actualizado"]).to_excel(writer, sheet_name="Bandejas_manuales", index=False)
        hist=[]
        for item in queues.values():
            for ev in item.get("history", []): hist.append({"Clave":item.get("case_id"), **ev})
        pd.DataFrame(hist).to_excel(writer, sheet_name="Historial_manual", index=False)
        pd.DataFrame([{"Caso":k, **v} for k,v in reviews.items()]).to_excel(writer, sheet_name="Revision_manual", index=False)
        pd.DataFrame(read_json(audit_log_path(period), [])).to_excel(writer, sheet_name="Bitacora_auditoria", index=False)
        pd.DataFrame([{"Archivo":p.name,"Bytes":p.stat().st_size,"Fecha modificación":datetime.fromtimestamp(p.stat().st_mtime).isoformat(timespec="seconds")} for p in sorted(inp.glob("*")) if p.is_file()]).to_excel(writer, sheet_name="Inventario_fuentes", index=False)
    return FileResponse(target, filename=target.name, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.get("/api/export")
def export_excel(period: str = SEED_PERIOD):
    period = valid_period(period)
    path = get_result_path(period)
    if not path.exists():
        raise HTTPException(404, "No hay Excel generado para este período.")
    return FileResponse(path, filename=f"Resultado_Trazabilidad_ESM_{period}.xlsx",
                        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.get("/api/export-comments")
def export_comments(period: str = SEED_PERIOD):
    period = valid_period(period)
    _, _, _, review_path, _ = period_paths(period)
    if not review_path.exists():
        raise HTTPException(404, "Todavía no hay comentarios para este período.")
    return FileResponse(review_path, filename=f"Revision_Manual_ESM_{period}.json", media_type="application/json")


def _process_fiscal_stage(stage_code, period):
    """Procesa R5/R6/R7 con fuentes cargadas; conserva estados conservadores."""
    import uuid, time
    _, inp, out, _, uploads_path = ensure_period(period)
    out.mkdir(parents=True, exist_ok=True)
    started = time.perf_counter()
    sheets = {}
    # R6 sólo necesita los reportes SAT y el detalle DoctoRelacionado.
    # No escanear SE16N/SDO1/MB51 de decenas de MB en cada carga de complementos.
    if stage_code == "complementos":
        univ, comunes = pd.DataFrame(), {}
    else:
        univ, comunes = esm_universo.universo(inp)
    cfg = read_json(DATA / "config.json", {})
    if stage_code == "fiscal":
        p = inp / FILE_TYPES["CFDI"]["filename"]
        v = inp / FILE_TYPES["VBRK"]["filename"]
        f = inp / FILE_TYPES["FBL5N"]["filename"]
        if not p.exists() or not v.exists() or not f.exists():
            raise HTTPException(400, "R5 requiere CFDI emitidos, VBRK y FBL5N.")
        raw = pd.read_excel(p, sheet_name="Facturas", header=None, dtype=object)
        header_row = None
        for i in range(min(12, len(raw))):
            vals = {_norm_header(x) for x in raw.iloc[i].tolist() if pd.notna(x)}
            if "uuid" in vals and "rfc emisor" in vals and "rfc receptor" in vals:
                header_row = i; break
        if header_row is None: raise HTTPException(400, "R5: no se localizó encabezado SAT con UUID y RFC.")
        cfdi = pd.read_excel(p, sheet_name="Facturas", header=header_row, dtype=object)
        cfdi.columns = [str(x).strip() for x in cfdi.columns]
        cfdi = cfdi[cfdi.get("UUID", pd.Series(index=cfdi.index,dtype=object)).notna()].copy()
        cfdi["UUID_key"] = cfdi["UUID"].astype(str).str.strip().str.upper()
        cfdi["Total_num"] = pd.to_numeric(cfdi.get("Total"), errors="coerce")
        cfdi["RFC_key"] = cfdi.get("RFC Receptor", pd.Series("",index=cfdi.index)).astype(str).str.strip().str.upper()
        sap, _ = esm_carga.facturas_del_periodo(v, inp / FILE_TYPES["FBL5N"]["filename"])
        sap = sap.reset_index(drop=True)
        sap.columns = [str(x).strip() for x in sap.columns]
        # Maestro de clientes opcional (KNA1: Cliente + RFC) para cruzar pagadores cuyo codigo no es un RFC.
        mapa_rfc = {}
        for nombre in ("KNA1.XLSX", "KNA1_CLIENTES.XLSX", "SE16N_CLIENTES.XLSX"):
            if (inp / nombre).exists():
                kna = pd.read_excel(inp / nombre, dtype=object)
                if {"Cliente", "RFC"} <= set(kna.columns):
                    mapa_rfc.update({str(a).strip().upper(): str(b).strip().upper() for a, b in zip(kna["Cliente"], kna["RFC"]) if pd.notna(b)})
        from esm_r5_secuencia import cruzar_r5
        if cfg.get("sociedad_L001_rfc") != "ESM110510CA2":
            r5 = cfdi.drop(columns=["UUID_key", "Total_num", "RFC_key"]).rename(columns={"RFC Receptor": "RFC Receptor", "Nombre Receptor": "Cliente", "Total": "Total CFDI"})
            r5["Estado R5"] = "Pendiente de evidencia · correspondencia L001 ↔ ESM110510CA2 sin confirmar"
            lado_sap = sap[[c for c in ("Doc.facturación", "Sociedad", "Pagador", "Fecha factura", "Valor neto") if c in sap.columns]]
            metrics = {"cfdi": len(r5), "candidatos_referencia": 0, "confirmados": 0}
        else:
            r5, lado_sap, metrics = cruzar_r5(cfdi, sap, mapa_rfc)
            if comunes.get("R5"):
                col = next(c for c in r5.columns if c.lower().startswith("fecha"))
                fe = pd.to_datetime(r5[col], errors="coerce").dt.normalize()
                fuera = ~fe.between(*comunes["R5"]) & r5["Estado R5"].astype(str).str.startswith("Por revisar")
                r5.loc[fuera, "Estado R5"] = "Fuera de universo"
                metrics["fuera_de_universo"] = int(fuera.sum())
        metrics["clientes_con_rfc_maestro"] = len(mapa_rfc)
        sheets["R5 Factura-CFDI"] = r5
        sheets["R5 Facturas SAP"] = lado_sap
        sheets["R5 Sin candidato"] = r5[r5["Estado R5"].astype(str).str.startswith("Por revisar")]
        report=out/f"Resultado_R5_Factura_CFDI_{period}.xlsx"
    elif stage_code == "complementos":
        # Universo de complementos y CFDI: contempla pagos y facturas de otros periodos.
        def _read_sat_sheet(path, sheet, required):
            raw = pd.read_excel(path, sheet_name=sheet, header=None, dtype=object)
            hdr = None
            req = {_norm_header(x) for x in required}
            for i in range(min(12, len(raw))):
                vals = {_norm_header(x) for x in raw.iloc[i].tolist() if pd.notna(x)}
                if req.issubset(vals):
                    hdr = i
                    break
            if hdr is None:
                raise ValueError(f"No se detectó encabezado SAT en {path.name}/{sheet}.")
            d = pd.read_excel(path, sheet_name=sheet, header=hdr, dtype=object)
            d.columns = [str(x).strip() for x in d.columns]
            return d

        payment_frames, cfdi_states, payment_states = [], {}, {}
        for period_dir in sorted(DATA.glob("20??-??")):
            ip = period_dir / "input"
            pp = ip / FILE_TYPES["PAGOS"]["filename"]
            if pp.exists():
                try:
                    pay_all = _read_sat_sheet(pp, "XML", ["UUID", "RFC Emisor", "RFC Receptor"])
                    pay_all = pay_all[pay_all["UUID"].notna()].copy()
                    payment_frames.append(pay_all)
                    payment_states.update({str(u).strip().upper(): str(st).strip()
                                           for u, st in zip(pay_all["UUID"], pay_all.get("Estado SAT", "")) if pd.notna(u)})
                except Exception:
                    pass
            cp = ip / FILE_TYPES["CFDI"]["filename"]
            if cp.exists():
                try:
                    cf_all = _read_sat_sheet(cp, "Facturas", ["UUID", "RFC Emisor", "RFC Receptor"])
                    cf_all = cf_all[cf_all["UUID"].notna()].copy()
                    cfdi_states.update({str(u).strip().upper(): str(st).strip()
                                        for u, st in zip(cf_all["UUID"], cf_all.get("Estado SAT", "")) if pd.notna(u)})
                except Exception:
                    pass

        if not payment_frames:
            raise HTTPException(400, "R6 requiere al menos un reporte SAT de complementos (ESM_Pago.xlsx).")
        pay = pd.concat(payment_frames, ignore_index=True).drop_duplicates(subset=["UUID"], keep="last")
        pay["UUID"] = pay["UUID"].astype(str).str.strip().str.upper()

        # Acepta XML originales, XLSX directo o libros XLSX contenidos dentro de ZIP.
        relation_files = sorted(p for p in DATA.glob("*/input/XML_complementos*")
                                 if p.is_file() and p.suffix.lower() in (".zip", ".xlsx", ".xlsm"))
        parsed, parse_errors = [], 0
        for src in relation_files:
            rel_part, err = esm_resumen.leer_xml_zip(src)
            parse_errors += int(err)
            if not rel_part.empty:
                rel_part["Fuente relación"] = src.name
                parsed.append(rel_part)
        if parsed:
            rel = pd.concat(parsed, ignore_index=True)
            dedup = [c for c in ("UUID complemento", "UUID factura", "Parcialidad", "ImpPagado") if c in rel.columns]
            rel = rel.drop_duplicates(subset=dedup).reset_index(drop=True)
            r6 = esm_resumen.relacionar(rel, cfdi_states, payment_states)
            # Anotar periodo de carga y mantener importes/parcialidad como evidencia, no inferir por monto total.
            ok = r6["Estado R6"].astype(str).str.startswith("OK")
            fuera = r6["Estado R6"].astype(str).str.startswith("Fuera de universo")
            cancel = r6["Estado R6"].astype(str).str.contains("cancelado", case=False, na=False)
            linked = set(r6["UUID complemento"].astype(str).str.upper())
            missing = pay[~pay["UUID"].isin(linked)].copy()
            if not missing.empty:
                missing = missing.rename(columns={"UUID": "UUID complemento", "MontoTotalPagos": "Monto total pagos",
                                                   "RFC Receptor": "RFC cliente", "Nombre Receptor": "Cliente"})
                missing["Estado R6"] = "Pendiente · complemento sin detalle relacionado"
            sheets["R6 CFDI-Complemento"] = r6
            sheets["R6 Pendientes"] = r6[~ok].copy()
            sheets["Complementos sin relación"] = missing
            metrics = {"complementos_sat": int(pay["UUID"].nunique()),
                       "complementos_con_relacion": int(r6["UUID complemento"].nunique()),
                       "relaciones_doctorelacionado": int(len(r6)),
                       "relaciones_uuid_confirmadas": int(ok.sum()),
                       "facturas_fuera_universo": int(fuera.sum()),
                       "relaciones_canceladas": int(cancel.sum()),
                       "complementos_sin_detalle": int(missing["UUID complemento"].nunique()) if not missing.empty else 0,
                       "xml_o_libros_con_error": parse_errors}
        else:
            # No inventar relaciones si el reporte SAT solo contiene UUID y monto global.
            pay["Estado R6"] = "Pendiente de evidencia · falta DoctoRelacionado"
            pay["Evidencia"] = "El resumen SAT no identifica UUID de factura pagada ni parcialidad."
            r6 = pay.rename(columns={"UUID": "UUID complemento", "MontoTotalPagos": "Monto total pagos",
                                     "RFC Receptor": "RFC cliente", "Nombre Receptor": "Cliente"})
            sheets["R6 CFDI-Complemento"] = r6
            sheets["R6 Pendientes"] = r6.copy()
            sheets["Complementos sin relación"] = r6.copy()
            metrics = {"complementos_sat": int(pay["UUID"].nunique()), "complementos_con_relacion": 0,
                       "relaciones_doctorelacionado": 0, "relaciones_uuid_confirmadas": 0,
                       "facturas_fuera_universo": 0, "relaciones_canceladas": 0,
                       "complementos_sin_detalle": int(pay["UUID"].nunique()), "xml_o_libros_con_error": parse_errors}
        report=out/f"Resultado_R6_Complementos_{period}.xlsx"
    else:
        source = inp / FILE_TYPES["FBL5N_CTA"]["filename"]
        if not source.exists():
            raise HTTPException(400, "R7 requiere FBL5N con Cta.contrapartida y Doc.compensación.")
        groups = esm_universo.r7(source)
        groups["Dictamen"] = "Pendiente de revisión manual"
        groups["Evidencia"] = "FBL5N agrupado por Doc.compensación. Sin sociedad ni ejercicio en el extracto; no acredita depósito bancario ni UUID."
        sheets["R7 Complemento-Deposito"] = groups
        sheets["R7B Complementos sin depósito"] = groups[groups["RV"].eq(0)]
        est = groups["Estado R7"]
        metrics = {"compensaciones": len(groups), "con_rv": int(groups["RV"].gt(0).sum()),
                   "cuadran": int(est.str.startswith("Cuadra").sum()),
                   "con_diferencia": int(est.str.startswith("Pendiente de evidencia").sum()),
                   "sin_rv": int(groups["RV"].eq(0).sum())}
        report=out/f"Resultado_R7_Compensacion_{period}.xlsx"
    sheets["Universos_y_cobertura"] = univ
    tmp=report.with_name(report.stem+".tmp.xlsx")
    with pd.ExcelWriter(tmp,engine="openpyxl") as w:
        for name,df in sheets.items(): df.to_excel(w,sheet_name=name[:31],index=False)
        pd.DataFrame([{"Indicador":k,"Resultado":v} for k,v in metrics.items()]).to_excel(w,sheet_name="Resumen",index=False)
    reemplazar(tmp, report)
    meta={"run_id":str(uuid.uuid4()),"processed_at":datetime.now().isoformat(timespec="seconds"),"stage":stage_code,
          "records":sum(len(x) for k, x in sheets.items() if k != "Universos_y_cobertura"),"metrics":metrics,"report":report.name,
          "duration_seconds":round(time.perf_counter()-started,3)}
    meta_file={"fiscal":"stage_fiscal.json","complementos":"stage_complementos.json","aplicacion":"stage_aplicacion.json"}[stage_code]
    write_json(DATA/period/meta_file,meta)
    return {"ok":True,"period":period,**meta,"report_path":str(report)}
