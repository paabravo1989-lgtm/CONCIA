"""Lectura de XML de complementos (DoctoRelacionado) y resumen del tablero."""
import threading
import io, json, zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
import pandas as pd


def _tag(e):
    return e.tag.rsplit("}", 1)[-1]


def _leer_excel(path):
    """Reporte 'Documentos relacionados' de Admin XML: una fila por factura pagada."""
    if hasattr(path, "read"):
        d = pd.read_excel(path, engine="openpyxl", dtype=str)
    else:
        with open(path, "rb") as fh:
            d = pd.read_excel(fh, engine="openpyxl", dtype=str)
    cols = {"UUID": "UUID complemento", "FechaPago": "FechaPago", "Monto": "Monto", "NumOperacion": "NumOperacion",
            "IdDocumento": "UUID factura", "NumParcialidad": "Parcialidad", "ImpPagado": "ImpPagado",
            "ImpSaldoInsoluto": "SaldoInsoluto", "MonedaDR": "MonedaDR"}
    faltan = [c for c in cols if c not in d.columns]
    if faltan:
        raise ValueError(f"al Excel le faltan columnas: {', '.join(faltan)}")
    d = d.dropna(subset=["UUID", "IdDocumento"])[list(cols)].rename(columns=cols)
    for c in ("UUID complemento", "UUID factura"):
        d[c] = d[c].str.strip().str.upper()
    d["Archivo"] = "Excel Admin XML"
    return d.reset_index(drop=True), 0


def leer_xml_zip(path):
    filas, errores, vistos = [], 0, set()
    with zipfile.ZipFile(path) as z:
        if "xl/workbook.xml" in z.namelist():
            return _leer_excel(path)
        excel = [n for n in z.namelist() if n.lower().endswith(".xlsx") and "doctosrelac" in n.lower()]
        if excel:
            r = pd.concat([_leer_excel(io.BytesIO(z.read(n)))[0] for n in excel], ignore_index=True)
            return r.drop_duplicates(subset=["UUID complemento", "UUID factura", "Parcialidad"]).reset_index(drop=True), 0
        for n in z.namelist():
            if not n.lower().endswith(".xml"):
                continue
            try:
                root = ET.fromstring(z.read(n))
            except ET.ParseError:
                errores += 1
                continue
            if root.get("TipoDeComprobante") != "P":
                continue
            uuid = next((e.get("UUID", "").upper() for e in root.iter() if _tag(e) == "TimbreFiscalDigital"), "")
            if not uuid or uuid in vistos:
                continue
            vistos.add(uuid)
            for pago in (e for e in root.iter() if _tag(e) == "Pago"):
                for d in (e for e in pago if _tag(e) == "DoctoRelacionado"):
                    filas.append({"UUID complemento": uuid, "FechaPago": pago.get("FechaPago"), "Monto": pago.get("Monto"),
                                  "NumOperacion": pago.get("NumOperacion"), "UUID factura": d.get("IdDocumento", "").upper(),
                                  "Parcialidad": d.get("NumParcialidad"), "ImpPagado": d.get("ImpPagado"),
                                  "SaldoInsoluto": d.get("ImpSaldoInsoluto"), "MonedaDR": d.get("MonedaDR"), "Archivo": n})
    return pd.DataFrame(filas), errores


def relacionar(rel, cfdi_estado, pagos_estado):
    """cfdi_estado / pagos_estado: {UUID: 'Vigente' | 'Cancelado' | ...}"""
    def estado(r):
        c, f = pagos_estado.get(r["UUID complemento"]), cfdi_estado.get(r["UUID factura"])
        if c == "Cancelado" or f == "Cancelado":
            return "Por revisar · comprobante cancelado"
        if f is None:
            return "Fuera de universo · factura no incluida en el reporte CFDI"
        if c != "Vigente" or f != "Vigente":
            return "Pendiente de evidencia · vigencia sin verificar"
        return "OK · Confirmada por DoctoRelacionado"
    rel["Estado R6"] = rel.apply(estado, axis=1)
    return rel


def _xl(p, hoja):
    return pd.read_excel(p, sheet_name=hoja) if p.exists() else None


DETALLE = {"R4": ("R4_Factura_FI", "R4_Control", "Resultado R4"),
           "R6": ("R6_Complementos", "R6 CFDI-Complemento", "Estado R6"),
           "R7": ("R7_Compensacion", "R7 Complemento-Deposito", "Estado R7")}


def etapa(cod, nombre, ok, base, nota, cand=0):
    return {"cod": cod, "nombre": nombre, "ok": int(ok), "base": int(base), "cand": int(cand), "nota": nota,
            "pct": round(100 * ok / base, 2) if base else None}


_CACHE, _LOCK = {}, threading.Lock()

def resumen(out, periodo):
    """Solo recalcula si cambió un resultado; si no, responde desde memoria o disco."""
    out = Path(out)
    with _LOCK:
        fuentes = [*sorted(out.glob("Resultado_*.xlsx")), out.parent.parent / "config.json", Path(__file__)]
        firma = [[p.name, p.stat().st_mtime_ns] for p in fuentes if p.exists()]
        disco = out / "resumen_cache.json"
        c = _CACHE.get(str(out))
        if c is None and disco.exists():
            try: c = json.loads(disco.read_text(encoding="utf-8"))
            except ValueError: c = None
        if not c or c["firma"] != firma:
            c = {"firma": firma, "datos": _calcular(out, periodo)}
            disco.write_text(json.dumps(c, ensure_ascii=False, default=int), encoding="utf-8")
        _CACHE[str(out)] = c
        return c["datos"]

def _calcular(out, periodo):
    out, e = Path(out), []
    op = _xl(out / f"Resultado_Operativo_R1_R3_{periodo}.xlsx", "Cadena por pedido")
    if op is not None:
        r1, r2, r3 = op["R1 Pedido↔Entrega"], op["R2 Entrega↔Salida"], op["R3 Entrega↔Factura"]
        a = ~r1.str.startswith("No aplica")
        e.append(etapa("R1", "Pedido → Entrega", r1[a].eq("OK").sum(), a.sum(), "Líneas de pedido"))
        m = r2.str.startswith(("Movimiento MB51", "OK"))
        e.append(etapa("R2", "Entrega → Salida MB51", m.sum(), (~r2.str.startswith(("No aplica", "Fuera"))).sum(),
                       f"{r2.str.startswith('Fuera').sum():,} fuera de universo. Coincide por referencia 601"))
        a = ~r3.str.startswith("No aplica")
        e.append(etapa("R3", "Entrega → Factura", r3.eq("OK").sum(), a.sum(),
                       f"{r3.str.startswith('Pendiente').sum():,} sin salida; {r3.eq('Entregado sin facturar').sum():,} sin facturar"))
    d = _xl(out / f"Resultado_R4_Factura_FI_{periodo}.xlsx", "R4_Control")
    if d is not None:
        s = d["Resultado R4"].astype(str).str.upper()
        e.append(etapa("R4", "Factura → FI", s.str.contains("IMPORTE CUADRA").sum(), len(d), "Solo cuenta importe coincidente",
                       s.str.contains("COMBINADO").sum()))
    p = out / f"Resultado_R5_Factura_CFDI_{periodo}.xlsx"
    d = _xl(p, "R5 Facturas SAP")
    if d is not None:
        k = dict(_xl(p, "Resumen").values)
        e.append(etapa("R5", "Factura SAP → CFDI", k.get("confirmados", 0), len(d),
                       "Sin confirmar: requiere UUID en SAP" if k.get("candidatos_referencia") else "Falta confirmar L001 ↔ ESM110510CA2",
                       k.get("candidatos_referencia", 0)))
    d = _xl(out / f"Resultado_R5_Litros_{periodo}.xlsx", "R5 Litros")
    r5 = next((x for x in e if x["cod"] == "R5"), None)
    if d is not None and r5:
        igual = d["Resultado"].eq("Huella de litros e importe")
        firme = igual & d["Entregas"].ge(3)
        otros = d["UUID por secuencia"].notna() | igual
        cfg = out.parent.parent / "config.json"
        acepta = cfg.exists() and "criterio_litros_aceptado" in json.loads(cfg.read_text(encoding="utf-8"))
        ok = int(firme.sum()) if acepta else 0
        r5.update(ok=ok, cand=int(otros.sum()) - ok, pct=round(100 * ok / r5["base"], 2),
                  nota="Conciliado por litros e importe (3+ entregas)" if acepta else f"{int(firme.sum())} por litros, pendientes de aceptar")
    d = _xl(out / f"Resultado_R6_Complementos_{periodo}.xlsx", "R6 CFDI-Complemento")
    if d is not None:
        s = d["Estado R6"].astype(str)
        xml = "UUID factura" in d
        k = _xl(out / f"Resultado_R6_Complementos_{periodo}.xlsx", "Resumen")
        sin = int(dict(k.values).get("sin_xml", 0)) if k is not None and xml else 0  # sin XML cuenta como pendiente
        if xml:
            sx = _xl(out / f"Resultado_R6_Complementos_{periodo}.xlsx", "Complementos sin XML")
            sin = 0 if sx is None else len(sx)
            por = d.assign(e=s).groupby("UUID complemento")["e"]
            ok = por.apply(lambda x: x.str.startswith("OK").all())
            fuera = por.apply(lambda x: x.str.startswith(("OK", "Fuera")).all() and x.str.startswith("Fuera").any())
            e.append(etapa("R6", "CFDI → Complemento", ok.sum(), len(ok) - fuera.sum() + sin,
                           f"Por UUID relacionado; {int(fuera.sum())} con facturas fuera del reporte CFDI; {sin} sin detalle"))
        else:
            e.append(etapa("R6", "CFDI → Complemento", s.str.startswith("OK").sum(), len(d), "Faltan los XML de complementos"))
    d = _xl(out / f"Resultado_R7_Compensacion_{periodo}.xlsx", "R7 Complemento-Deposito")
    if d is not None:
        s = d["Estado R7"].astype(str)
        e.append(etapa("R7", "Compensación DZ ↔ RV", s.eq("Cuadra contablemente").sum(), len(d),
                       f"{s.str.startswith('Pendiente').sum()} con neto ≠ 0; {s.eq('DZ sin compensar').sum()} DZ sin compensar"))
    for x in e:
        arch, hoja, col = DETALLE.get(x["cod"], (None, None, None))
        if arch:
            d = _xl(out / f"Resultado_{arch}_{periodo}.xlsx", hoja)
            x["det"] = d[col].astype(str).value_counts().head(4).to_dict() if d is not None and col in d else {}
    b = {x["cod"]: x for x in e}
    cfdi = _xl(out / f"Resultado_R5_Factura_CFDI_{periodo}.xlsx", "R5 Factura-CFDI")
    v = lambda c, k="base": b[c][k] if c in b else None
    ind = [["Líneas de pedido", v("R1")], ["Entregas VL06O", v("R2")], ["Salidas MB51", v("R2", "ok")],
           ["Facturas SAP", v("R4")], ["CFDI", None if cfdi is None else len(cfdi)], ["Grupos DZ", v("R7")]]
    return {"periodo": periodo, "etapas": e, "indicadores": ind}
