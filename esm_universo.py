"""Control de universos y R7 calculado desde FBL5N (sin cuentas fijas)."""
import re
from pathlib import Path
import pandas as pd
import openpyxl

# fuente: (archivo, columna de fecha, columnas cuyos valores describen el alcance)
FUENTES = {
    "VL06O": ("VL06O.XLSX", "Fecha puesta dis.Mat", []),
    "MB51": ("MB51.XLSX", "Fe.contabilización", ["Sociedad", "Centro", "Almacén", "Clase de movimiento"]),
    "SE16N": ("SE16N.XLSX", "Creado el", []),
    "VBRK": ("VBRK_LS01.XLSX", "Fecha factura", ["Sociedad", "Organización ventas"]),
    "FBL5N": ("fbl5n_contra_partida_y_socio_de_negocio_y_nombre.XLSX", "Fecha de documento", []),
    "FBL5N_CTA": ("FBL5N_CONTRAPARTIDA.XLSX", "Fecha de documento", ["Cta.contrapartida"]),
    "CFDI": ("ESM_FacturasConceptos.xlsx", "Fecha Emision", ["RFC Emisor"]),
    "PAGOS": ("ESM_Pago.xlsx", "Fecha Emision", ["RFC Emisor"]),
}
MODULOS = {"R2": ["VL06O", "MB51"], "R3": ["VL06O", "SE16N"], "R4": ["VBRK", "FBL5N"],
           "R5": ["VBRK", "CFDI"], "R6": ["CFDI", "PAGOS"], "R7": ["FBL5N_CTA"]}
_CACHE = {}


def _leer(path, fecha, alcance):
    key = (str(path), path.stat().st_mtime_ns)
    if key in _CACHE:
        return _CACHE[key]
    wb = openpyxl.load_workbook(path, read_only=True)
    ws = wb["Facturas"] if "Facturas" in wb.sheetnames else wb.worksheets[0]
    ws.reset_dimensions()
    idx, filas, fmin, fmax = None, 0, None, None
    vals = {c: set() for c in alcance}
    for row in ws.iter_rows(values_only=True):
        if idx is None:
            if fecha in row:
                idx = {c: row.index(c) for c in [fecha] + alcance if c in row}
            continue
        d = row[idx[fecha]] if idx[fecha] < len(row) else None
        d = pd.to_datetime(d, errors="coerce") if d not in (None, "") else pd.NaT
        if pd.isna(d):
            continue
        d = d.normalize()
        filas += 1
        fmin = d if fmin is None or d < fmin else fmin
        fmax = d if fmax is None or d > fmax else fmax
        for c in alcance:
            if c in idx and idx[c] < len(row) and row[idx[c]] not in (None, ""):
                vals[c].add(str(row[idx[c]]))
    wb.close()
    obs = "; ".join(f"{c}: {', '.join(sorted(v)[:12])}" for c, v in vals.items() if v)
    _CACHE[key] = (filas, fmin, fmax, obs)
    return _CACHE[key]


def universo(inp):
    """Rango por fuente y periodo común por módulo."""
    rangos, filas = {}, []
    for nombre, (archivo, fecha, alcance) in FUENTES.items():
        p = Path(inp) / archivo
        if not p.exists():
            filas.append({"Tipo": "Fuente", "Nombre": nombre, "Estado": "Pendiente de evidencia · falta archivo"})
            continue
        n, a, b, obs = _leer(p, fecha, alcance)
        rangos[nombre] = (a, b)
        filas.append({"Tipo": "Fuente", "Nombre": nombre, "Archivo": archivo, "Filas con fecha": n,
                      "Campo de fecha": fecha, "Desde": a, "Hasta": b, "Valores observados": obs,
                      "Filtros de extracción": "No declarados en el archivo",
                      "Estado": "Leída" if a is not None else "Pendiente de evidencia · sin fechas"})
    comunes = {}
    for mod, req in MODULOS.items():
        faltan = [f for f in req if f not in rangos or rangos[f][0] is None]
        if faltan:
            filas.append({"Tipo": "Módulo", "Nombre": mod, "Estado": "Pendiente de evidencia · falta " + ", ".join(faltan)})
            continue
        a, b = max(rangos[f][0] for f in req), min(rangos[f][1] for f in req)
        comunes[mod] = (a, b) if a <= b else None
        filas.append({"Tipo": "Módulo", "Nombre": mod, "Archivo": " + ".join(req), "Desde": a, "Hasta": b,
                      "Estado": "Periodo común" if a <= b else "Sin periodo común"})
    for f in ["LIKP", "LIPS", "VBRP", "BKPF", "BSEG/ACDOCA", "Estados de cuenta bancarios", "XML de complementos", "KNA1 completo"]:
        filas.append({"Tipo": "Fuente", "Nombre": f, "Estado": "Pendiente de evidencia · no cargada"})
    return pd.DataFrame(filas), comunes


def _doc(v):
    return re.sub(r"\D", "", re.sub(r"\.0$", "", str(v))).lstrip("0")


def ajustar_cadena(res, vl06o, mb51):
    """No marca como pendiente lo que no está en el universo ni como entregado lo que no tiene salida."""
    en_vl = set(vl06o["Entrega"].dropna().map(_doc))
    en_mb = set(mb51.loc[mb51["Clase de movimiento"].astype(str).str.strip().eq("601"), "Referencia"].dropna().map(_doc))
    r2, r3 = "R2 Entrega↔Salida", "R3 Entrega↔Factura"
    ents = res["Entrega(s)"].fillna("").map(lambda s: [_doc(x) for x in re.findall(r"\d{6,}", str(s))])
    fuera = ents.map(lambda l: bool(l) and not any(x in en_vl or x in en_mb for x in l))
    sin_salida = res[r2].eq("Entrega sin salida contabilizada")
    res.loc[sin_salida & fuera, r2] = "Fuera de universo · entrega no incluida en VL06O ni MB51"
    res.loc[sin_salida & res[r3].eq("Entregado sin facturar"), r3] = "Pendiente de evidencia · sin salida identificada"
    return res


def r7(path):
    """Agrupa por Doc.compensación todas las cuentas de contrapartida del extracto."""
    d = pd.read_excel(path, dtype=str).fillna("")
    faltan = {"Nº documento", "Clase de documento", "Importe en moneda local", "Doc.compensación", "Cta.contrapartida"} - set(d.columns)
    if faltan:
        raise ValueError("FBL5N sin columnas: " + ", ".join(sorted(faltan)))
    d = d[d["Nº documento"].str.strip() != ""].copy()
    d["imp"] = pd.to_numeric(d["Importe en moneda local"], errors="coerce").fillna(0)
    d["llave"] = d["Doc.compensación"].where(d["Doc.compensación"] != "", "SIN-" + d["Nº documento"])
    out = []
    for llave, g in d.groupby("llave", sort=True):
        dz, rv = g[g["Clase de documento"] == "DZ"], g[g["Clase de documento"] == "RV"]
        if dz.empty:
            continue
        neto = round(g["imp"].sum(), 2)
        if llave.startswith("SIN-"):
            estado = "DZ sin compensar"
        elif abs(neto) <= 0.01:
            estado = "Cuadra contablemente" if len(rv) else "Cuadra sin RV en el extracto"
        else:
            estado = "Pendiente de evidencia · neto distinto de cero (validar en BSEG)"
        une = lambda s: ", ".join(sorted({x for x in s if x}))
        out.append({"Doc.compensación": "" if llave.startswith("SIN-") else llave, "Doc. DZ": une(dz["Nº documento"]),
                    "Cliente (FBL5N)": une(g.get("Nombre", pd.Series(dtype=str))),
                    "Cuentas contrapartida DZ": une(dz["Cta.contrapartida"]),
                    "Importe DZ": round(dz["imp"].sum(), 2), "Importe RV": round(rv["imp"].sum(), 2),
                    "Otras clases": une(g.loc[~g["Clase de documento"].isin(["DZ", "RV"]), "Clase de documento"]),
                    "Neto del grupo": neto, "RV": rv["Nº documento"].nunique(), "Estado R7": estado})
    return pd.DataFrame(out)
