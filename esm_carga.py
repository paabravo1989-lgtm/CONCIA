"""Consolidación por documento y universo de facturas por periodo."""
from io import BytesIO
import pandas as pd

LLAVES = {"FBL5N": "Nº documento", "FBL5N_CTA": "Nº documento", "VBRK": "Doc.facturación", "VL06O": "Entrega",
          "MB51": "Documento material", "CFDI": "UUID", "PAGOS": "UUID"}


def _partes(df, llave):
    """Separa títulos, encabezado y datos de una hoja leída sin encabezado."""
    for i in range(min(10, len(df))):
        fila = [str(x).strip() for x in df.iloc[i]]
        if llave is None or llave in fila:
            datos = df.iloc[i + 1:].copy()
            datos.columns = fila
            return df.iloc[:i], fila, datos
    raise ValueError(f"No se encontró la columna {llave}")


def consolidar(destino, contenido, codigo):
    """El archivo nuevo sustituye los documentos que trae; los demás se conservan."""
    llave = LLAVES.get(codigo)
    if codigo in ("FBL5N", "FBL5N_CTA"):
        junto = unir_fbl5n(pd.read_excel(destino, dtype=object), pd.read_excel(BytesIO(contenido), dtype=object))
        antes = len(pd.read_excel(destino, usecols=[llave]))
        tmp = destino.with_name(destino.stem + ".tmp.xlsx")
        junto.to_excel(tmp, index=False)
        return tmp, len(junto) - antes, len(junto)
    viejo = pd.read_excel(destino, sheet_name=None, header=None, dtype=object)
    nuevo = pd.read_excel(BytesIO(contenido), sheet_name=None, header=None, dtype=object)
    if len(viejo) == 1 and len(nuevo) == 1:
        nuevo = {next(iter(viejo)): next(iter(nuevo.values()))}
    if set(viejo) != set(nuevo):
        raise ValueError("Las hojas no coinciden con lo ya cargado")
    salida, antes, total = {}, 0, 0
    for hoja, df in viejo.items():
        titulos, cols, a = _partes(df, llave)
        _, cols_n, b = _partes(nuevo[hoja], llave)
        if set(cols) != set(cols_n) or len(cols) != len(set(cols)):
            raise ValueError("Las columnas no coinciden con lo ya cargado")
        b = b[cols]
        if llave:
            ka, kb = a[llave].astype(str).str.strip().str.upper(), b[llave].astype(str).str.strip().str.upper()
            vacio = ["", "NAN", "NONE"]
            a, b = a[~ka.isin(vacio) & ~ka.isin(set(kb))], b[~kb.isin(vacio)]
            junto = pd.concat([a, b], ignore_index=True)
        else:
            junto = pd.concat([a, b], ignore_index=True).drop_duplicates()
        if not salida:
            antes, total = len(df) - len(titulos) - 1, len(junto)
        salida[hoja] = (titulos, cols, junto)
    tmp = destino.with_name(destino.stem + ".tmp.xlsx")
    with pd.ExcelWriter(tmp, engine="openpyxl") as w:
        for hoja, (titulos, cols, junto) in salida.items():
            cabeza = pd.DataFrame(titulos.values.tolist() + [cols])
            cabeza.to_excel(w, sheet_name=hoja, header=False, index=False)
            junto.to_excel(w, sheet_name=hoja, header=False, index=False, startrow=len(cabeza))
    return tmp, total - antes, total


def facturas_del_periodo(vbrk, fbl5n):
    """Devuelve (facturas dentro del rango contable, cuántas quedan fuera de universo)."""
    v = pd.read_excel(vbrk, dtype=object)
    f = pd.to_datetime(pd.read_excel(fbl5n, usecols=["Fecha de documento"])["Fecha de documento"], errors="coerce").dropna()
    d = pd.to_datetime(v["Fecha factura"], errors="coerce").dt.normalize()
    dentro = d.between(f.min().normalize(), f.max().normalize())
    return v[dentro], int((~dentro).sum())


def fbl5n_con_factura(fbl5n, destino):
    """Si el FBL5N no trae Doc.facturación, la toma de Asignación en las partidas RV."""
    d = pd.read_excel(fbl5n, dtype=object)
    tiene = "Doc.facturación" in d.columns and d["Doc.facturación"].notna().any()
    if tiene and "Referencia" in d.columns:
        return fbl5n, False
    if "Referencia" not in d.columns:
        d["Referencia"] = ""
    if tiene:
        d.to_excel(destino, index=False)
        return destino, False
    a = d["Asignación"].astype(str).str.strip()
    es = d["Clase de documento"].astype(str).str.strip().eq("RV") & a.str.fullmatch(r"0*\d{8}")
    d["Doc.facturación"] = a.str.lstrip("0").where(es)
    d.to_excel(destino, index=False)
    return destino, True


def _por_partida(d):
    """Llave por partida: documento, clase, importe y número de repetición."""
    d = d[d["Nº documento"].notna() & d["Nº documento"].astype(str).str.strip().ne("")].copy()
    imp = pd.to_numeric(d["Importe en moneda local"], errors="coerce").round(2)
    base = d["Nº documento"].astype(str).str.strip() + "|" + d["Clase de documento"].astype(str).str.strip() + "|" + imp.astype(str)
    d.index = base + "|" + d.groupby(base).cumcount().astype(str)
    return d


def unir_fbl5n(viejo, nuevo):
    """Une cortes con distinto diseño: lo nuevo manda y sus vacíos se completan con lo anterior."""
    a, b = _por_partida(viejo), _por_partida(nuevo)
    for d in (a, b):
        d.replace(r"^\s*$", None, regex=True, inplace=True)
    columnas = list(a.columns) + [c for c in b.columns if c not in a.columns]
    return b.combine_first(a)[columnas].reset_index(drop=True)
