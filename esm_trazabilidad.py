# -*- coding: utf-8 -*-
"""
PROYECTO ESM - Trazabilidad Comercial / Fiscal / Contable
Del pedido al depósito: SAP, SAT y Banco.

Uso:   python esm_trazabilidad.py [carpeta_con_archivos] [carpeta_salida]

Cada BLOQUE valida una relación del diagrama y deja su lista de
pendientes / diferencias:

  R1  Pedido        <-> Entrega            (VBFA  C->J)
  R2  Entrega       <-> Salida mercancía   (VBFA R / MB51 mov. 601)
  R3  Entrega       <-> Factura SD         (VBFA  C->M, descontando canceladas N)
  R4  Factura SD    <-> Contabilidad FI    (FBL5N RV, Asignación = factura)
  R5  Factura SAP   <-> CFDI SAT           (probable: cliente + importe + fecha)
  R6  CFDI          <-> Complemento pago   (requiere XML DoctoRelacionado)
  R7  Complemento   <-> Depósito / aplicación DZ en banco

Salida: Resultado_Trazabilidad_ESM.xlsx  y  Tablero_ESM.html
"""
import sys, os, re, glob, json, time, unicodedata, warnings
import numpy as np
import pandas as pd

warnings.filterwarnings("ignore")

# ----------------------------------------------------------------- parámetros
IVA = 1.16
BANDA_IVA = 0.005            # ratio RV/neto dentro de 1.16 +- 0.5 %  -> OK
BANDA_COMB = (1.14, 1.19)    # ratio típico de combustibles (IEPS) -> "Revisar impuestos"
TOL_IMPORTE = 0.01           # tolerancia de importes (pesos)
VENTANA_CFDI_DIAS = 15       # factura SAP vs CFDI
VENTANA_PAGO_DIAS = 10       # depósito SAP vs complemento
CACHE = True


def log(m):
    print(time.strftime("%H:%M:%S"), m, flush=True)


# ------------------------------------------------------------------ utilidades
def norm_nombre(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().upper()
    return re.sub(r"[^A-Z0-9 ]", "", s).strip()


def num(s):
    return pd.to_numeric(s, errors="coerce")


def buscar(carpeta, patron, excluir=None):
    fs = sorted(glob.glob(os.path.join(carpeta, patron)))
    if excluir:
        fs = [f for f in fs if not re.search(excluir, os.path.basename(f), re.I)]
    # preferir el archivo sin sufijo _1 (copias)
    fs.sort(key=lambda f: (re.search(r"_\d+\.", os.path.basename(f)) is not None, f))
    return fs[0] if fs else None


def cache_leer(nombre, fn, carpeta_cache, fuente=None):
    """Cachea por huella del archivo fuente; invalida sólo el reporte que cambió."""
    p = os.path.join(carpeta_cache, nombre + ".pkl")
    meta_path = os.path.join(carpeta_cache, nombre + ".json")
    signature = None
    if fuente and os.path.exists(fuente):
        st = os.stat(fuente)
        signature = {"path": os.path.abspath(fuente), "size": st.st_size, "mtime_ns": st.st_mtime_ns}
    try:
        meta = json.load(open(meta_path, encoding="utf-8")) if os.path.exists(meta_path) else {}
    except Exception:
        meta = {}
    if CACHE and os.path.exists(p) and signature is not None and meta.get("source") == signature:
        return pd.read_pickle(p)
    d = fn()
    if CACHE:
        d.to_pickle(p)
        if signature is not None:
            with open(meta_path, "w", encoding="utf-8") as fh:
                json.dump({"source": signature}, fh, ensure_ascii=False, indent=2)
    return d


# =========================================================== M1: carga de datos
def leer_vbfa(f):
    """Lector rápido de SE16N XLSX: XML streaming + selección de campos.

    Evita que openpyxl/pandas materialicen 42 columnas y >300 mil filas. Se
    conserva fallback a openpyxl si lxml no está disponible.
    """
    import zipfile
    import re as _re
    log("M1 · Lectura SE16N optimizada")
    try:
        from lxml import etree
        with zipfile.ZipFile(f) as zf:
            # Shared strings: el archivo SAP almacena las celdas como índices.
            shared = []
            with zf.open("xl/sharedStrings.xml") as sf:
                for _, elem in etree.iterparse(sf, events=("end",), tag="{*}si"):
                    shared.append("".join(t.text or "" for t in elem.iter() if t.tag.endswith("}t")))
                    elem.clear()
            with zf.open("xl/worksheets/sheet1.xml") as xf:
                row_iter = etree.iterparse(xf, events=("end",), tag="{*}row")
                header = None
                idx = {}
                selected = []
                wanted = {
                    "ped": "Documento anterior", "pos": "Posición anterior", "sub": "Doc.com.subsig.",
                    "pos_sub": "Posición siguiente", "tp": "Tp.doc.subsiguiente", "cant": "Cantidad",
                    "um": "Unidad medida base", "valor": "Valor referenciado", "tp_ant": "Tp.doc.anterior",
                    "creado": "Creado el", "hora": "Hora", "clmov": "Clase de movimiento",
                    "fktyp": "Tipo de factura", "mat": "Material",
                }
                def col_index(cell_ref):
                    letters = _re.match(r"([A-Z]+)", cell_ref).group(1)
                    n = 0
                    for ch in letters: n = n * 26 + ord(ch) - 64
                    return n - 1
                keep_letters = {"A", "B", "C", "D", "E", "F", "G", "H", "J", "M", "N", "O", "P", "V"}
                key_order = ["ped", "pos", "sub", "pos_sub", "tp", "cant", "um", "valor", "tp_ant", "creado", "hora", "clmov", "fktyp", "mat"]
                for row_no, (_, row) in enumerate(row_iter, start=1):
                    vals = {}
                    for cell in row:
                        if not cell.tag.endswith("}c"): continue
                        ref = cell.get("r", "")
                        if not ref or ref[0] not in keep_letters: continue
                        ci = col_index(ref)
                        typ = cell.get("t")
                        v = cell.find("{*}v")
                        if typ == "s" and v is not None and v.text is not None:
                            value = shared[int(v.text)]
                        elif typ == "inlineStr":
                            value = "".join(t.text or "" for t in cell.iter() if t.tag.endswith("}t"))
                        else:
                            value = v.text if v is not None else None
                        vals[ci] = value
                    if header is None:
                        header = vals
                        for key, label in wanted.items():
                            match = next((i for i, v in header.items() if v == label), None)
                            if match is None: raise ValueError(f"SE16N no contiene la columna requerida: {label}.")
                            idx[key] = match
                    elif vals.get(idx["tp_ant"]) == "C":
                        selected.append(tuple(vals.get(idx[k]) for k in key_order))
                    if row_no % 50000 == 0:
                        log(f"M1 · SE16N: {row_no:,} filas leídas; {len(selected):,} relaciones tipo C.")
                    row.clear()
                    while row.getprevious() is not None:
                        del row.getparent()[0]
        d = pd.DataFrame.from_records(selected, columns=key_order)
        d = d.drop(columns=["tp_ant"])
    except ImportError:
        from openpyxl import load_workbook
        wb = load_workbook(f, read_only=True, data_only=True)
        try:
            ws = wb[wb.sheetnames[0]]
            rows = ws.iter_rows(values_only=True)
            headers = next(rows, None)
            names = [str(x).strip() if x is not None else "" for x in headers or []]
            wanted = {"ped":"Documento anterior", "pos":"Posición anterior", "sub":"Doc.com.subsig.",
                      "pos_sub":"Posición siguiente", "tp":"Tp.doc.subsiguiente", "cant":"Cantidad",
                      "um":"Unidad medida base", "valor":"Valor referenciado", "tp_ant":"Tp.doc.anterior",
                      "creado":"Creado el", "hora":"Hora", "clmov":"Clase de movimiento",
                      "fktyp":"Tipo de factura", "mat":"Material"}
            idx = {k:names.index(v) for k,v in wanted.items()}
            selected=[]
            for row in rows:
                if row[idx["tp_ant"]] == "C":
                    selected.append({k:row[i] for k,i in idx.items() if k not in ("tp_ant", "hora")} | {"hora":row[idx["hora"]]})
        finally: wb.close()
        d = pd.DataFrame.from_records(selected)
    if d.empty:
        return pd.DataFrame(columns=["ped", "pos", "sub", "pos_sub", "tp", "cant", "um", "valor", "creado", "ts", "clmov", "fktyp", "mat"])
    d["cant"] = num(d["cant"])
    d["valor"] = num(d["valor"])
    d["ts"] = pd.to_datetime(d["creado"], errors="coerce") + pd.to_timedelta(
        d["hora"].fillna("00:00:00").astype(str), errors="coerce")
    d["pos"] = d["pos"].astype(str).str.strip()
    return d[["ped", "pos", "sub", "pos_sub", "tp", "cant", "um", "valor", "creado", "ts", "clmov", "fktyp", "mat"]]


def leer_tsv_sap(f):
    """Exports de SAP en texto UTF-16 con encabezado (SDO1)."""
    txt = open(f, encoding="utf-16").read().splitlines()
    hi = [i for i, l in enumerate(txt) if "Documento" in l and "Pos." in l][0]
    hdr = [h.strip() or f"c{i}" for i, h in enumerate(txt[hi].split("\t"))]
    rows = []
    for l in txt[hi + 1:]:
        if not l.strip():
            continue
        r = l.split("\t")
        r = (r + [""] * len(hdr))[:len(hdr)]
        rows.append(r)
    return pd.DataFrame(rows, columns=hdr)


def leer_vf05(f):
    txt = open(f, encoding="utf-16").read().splitlines()
    rows = [l.split("\t") for l in txt if l.startswith("\t") and len(l.split("\t")) > 20
            and l.split("\t")[1].strip().isdigit()]
    d = pd.DataFrame(rows).iloc[:, :33]
    d = d[[1, 2, 6, 7, 14, 17, 22]]
    d.columns = ["factura", "pos", "clfac", "neto", "pagador", "material", "cant"]
    d["factura"] = d["factura"].str.strip()
    d["pos"] = d["pos"].str.strip()
    d["neto"] = num(d["neto"].str.replace(",", ""))
    return d


def cargar(carpeta, cache_dir):
    log("M1 · Carga de datos")
    os.makedirs(cache_dir, exist_ok=True)
    D, info = {}, {}
    f = buscar(carpeta, "SE16N*.XLSX")
    D["vbfa"] = cache_leer("vbfa", lambda: leer_vbfa(f), cache_dir, f); info["VBFA (SE16N)"] = os.path.basename(f)
    f = buscar(carpeta, "MB51*.XLSX")
    D["mb51"] = cache_leer("mb51", lambda: pd.read_excel(f, dtype=str), cache_dir, f); info["MB51"] = os.path.basename(f)
    f = buscar(carpeta, "VL06O*.XLSX")
    D["vl06o"] = cache_leer("vl06o", lambda: pd.read_excel(f, dtype=str), cache_dir, f); info["VL06O"] = os.path.basename(f)
    f = buscar(carpeta, "*socio_de_negocio*.XLSX")
    D["fbl5n"] = cache_leer("fbl5n", lambda: pd.read_excel(f, dtype=str), cache_dir, f); info["FBL5N"] = os.path.basename(f)
    f = buscar(carpeta, "11020*.XLSX")
    D["banco"] = cache_leer("banco", lambda: pd.read_excel(f, dtype=str), cache_dir, f); info["Auxiliar banco"] = os.path.basename(f)
    f = buscar(carpeta, "*FacturasConceptos*.xlsx")
    D["cfdi"] = cache_leer("cfdi", lambda: pd.read_excel(f, sheet_name="Facturas", header=2, dtype=str), cache_dir, f)
    info["CFDI emitidos"] = os.path.basename(f)
    f = buscar(carpeta, "*Pago*.xlsx", excluir="Facturas")
    D["pago"] = cache_leer("pago", lambda: pd.read_excel(f, dtype=str), cache_dir, f); info["Complementos de pago"] = os.path.basename(f)
    f = buscar(carpeta, "vf05*.XLS")
    D["vf05"] = cache_leer("vf05", lambda: leer_vf05(f), cache_dir, f) if f else None
    if f: info["VF05"] = os.path.basename(f)
    f = buscar(carpeta, "SDO1*.XLS")
    D["sdo1"] = cache_leer("sdo1", lambda: leer_tsv_sap(f), cache_dir, f) if f else None
    if f: info["SDO1"] = os.path.basename(f)
    D["_info"] = info
    return D


# ================================================ Facturas canceladas (VBFA N)
def marcar_canceladas(vbfa):
    """En el VBFA la factura cancelada sigue como 'M' y aparece un documento 'N'
    (cancelación) en la misma posición de pedido. Se empareja cada N con la
    última M no cancelada creada antes (pila LIFO por posición de pedido)."""
    m = vbfa[vbfa.tp == "M"].copy()
    n = vbfa[vbfa.tp == "N"].copy()
    m["cancelada"] = False
    m["doc_cancel"] = ""
    if len(n):
        claves = set(zip(n.ped, n.pos))
        ev = pd.concat([m[["ped", "pos", "sub", "ts"]].assign(t="M"),
                        n[["ped", "pos", "sub", "ts"]].assign(t="N")])
        ev = ev[[(a, b) in claves for a, b in zip(ev.ped, ev.pos)]].sort_values(["ped", "pos", "ts", "t"])
        cancel = {}
        for (ped, pos), g in ev.groupby(["ped", "pos"], sort=False):
            pila = []
            for t, doc in zip(g.t, g["sub"]):
                if t == "M":
                    pila.append(doc)
                elif pila:
                    cancel[(ped, pos, pila.pop())] = doc
        k = list(zip(m.ped, m.pos, m["sub"]))
        m["doc_cancel"] = [cancel.get(x, "") for x in k]
        m["cancelada"] = m["doc_cancel"] != ""
    return m, n


# ======================================================================= BLOQUES
def bloque_cadena(D):
    """R1, R2 y R3 a nivel pedido (una fila por pedido)."""
    log("R1-R3 · Pedido, entrega, salida y factura")
    v = D["vbfa"]
    m, n = marcar_canceladas(v)
    D["_m"], D["_n"] = m, n
    j = v[v.tp == "J"]
    r = v[(v.tp == "R") & (v.clmov == "601")]

    lin = v[v.tp.isin(["J", "M", "R"])][["ped", "pos"]].drop_duplicates()
    lin = lin.merge(j.groupby(["ped", "pos"]).agg(ent=("sub", "first"), cant_ent=("cant", "sum"),
                                                  um=("um", "first"), gi601=("clmov", lambda s: (s == "601").any())).reset_index(),
                    how="left")
    lin["tiene_ent"] = lin.ent.notna()
    vig = m[~m.cancelada]
    lin = lin.merge(vig.groupby(["ped", "pos"]).agg(n_vig=("sub", "nunique"), cant_fac=("cant", "sum"),
                                                    facturas=("sub", lambda s: ", ".join(sorted(set(s))))).reset_index(), how="left")
    lin = lin.merge(m[m.cancelada].groupby(["ped", "pos"]).agg(n_canc=("sub", "nunique")).reset_index(), how="left")
    lin[["n_vig", "n_canc", "cant_fac", "cant_ent"]] = lin[["n_vig", "n_canc", "cant_fac", "cant_ent"]].fillna(0)
    lin["facturas"] = lin["facturas"].fillna("")
    fktyp = m.groupby(["ped", "pos"]).fktyp.first().rename("fktyp").reset_index()
    lin = lin.merge(fktyp, how="left")

    # --- estatus por línea
    NA_PED = "No aplica (facturación por pedido, sin entrega)"

    def est_r1(x):
        if x.tiene_ent:
            return "OK"
        if x.fktyp == "A":
            return NA_PED
        return "Facturado sin entrega" if (x.n_vig + x.n_canc) > 0 else "Sin entrega"
    lin["e1"] = lin.apply(est_r1, axis=1)

    def est_r3(x):
        if not x.tiene_ent:
            if x.n_vig > 1:
                return "Doble facturación vigente"
            if x.fktyp == "A":
                return "Cancelada sin refacturar" if (x.n_vig == 0 and x.n_canc > 0) else NA_PED
            return "Facturado sin entrega" if x.n_vig > 0 else "Sin entrega"
        if x.n_vig > 1:
            return "Doble facturación vigente"
        if x.n_vig == 0:
            return "Cancelada sin refacturar" if x.n_canc > 0 else "Entregado sin facturar"
        if abs(x.cant_fac - x.cant_ent) > 0.0005:
            return "Cantidad facturada <> entregada"
        return "OK"
    lin["e3"] = lin.apply(est_r3, axis=1)
    D["_lin"] = lin

    prio1 = ["Sin entrega", "Facturado sin entrega", "OK", NA_PED]
    prio3 = ["Doble facturación vigente", "Cancelada sin refacturar", "Cantidad facturada <> entregada",
             "Entregado sin facturar", "Facturado sin entrega", "Sin entrega", "OK", NA_PED]

    def peor(s, prio):
        for p in prio:
            if (s == p).any():
                return p
        return "OK"

    ped = lin.groupby("ped").agg(lineas=("pos", "size"), lin_con_entrega=("tiene_ent", "sum"),
                                 entregas=("ent", lambda s: ", ".join(sorted(set(s.dropna())))),
                                 lin_facturadas=("n_vig", lambda s: int((s > 0).sum())),
                                 lin_canceladas=("n_canc", lambda s: int((s > 0).sum())),
                                 facturas_vigentes=("facturas", lambda s: ", ".join(sorted(set(", ".join(s).split(", ")) - {""})))).reset_index()
    ped["R1 Pedido↔Entrega"] = lin.groupby("ped").e1.apply(lambda s: peor(s, prio1)).values
    ped["R3 Entrega↔Factura"] = lin.groupby("ped").e3.apply(lambda s: peor(s, prio3)).values

    # --- R2 por entrega: VBFA(601) vs MB51
    mb = D["mb51"].copy()
    mb["ent"] = mb["Referencia"].str.lstrip("0")
    mb["cl"] = mb["Clase de movimiento"]
    mb["q"] = num(mb["Ctd.en UM entrada"])
    m601 = mb[mb.cl == "601"].groupby("ent").q.sum().abs().rename("q_mb51")
    m602 = mb[mb.cl == "602"].groupby("ent").q.sum().abs().rename("q_602")
    jl = j[["ped", "pos", "sub", "clmov"]].rename(columns={"sub": "ent"})
    # alcance del reporte MB51: sus materiales y su fecha de corte
    mats_mb = set(mb["Material"].dropna())
    corte = pd.to_datetime(mb["Fe.contabilización"], errors="coerce").max()
    r_in = r[r.mat.isin(mats_mb) & (pd.to_datetime(r.creado, errors="coerce") <= corte)]
    rl = r_in.groupby(["ped", "pos"]).cant.sum().rename("cant_r601").reset_index()
    rt = r.groupby(["ped", "pos"]).cant.sum().rename("cant_todo").reset_index()
    jl = jl.merge(rl, how="left").merge(rt, how="left")
    jl[["cant_r601", "cant_todo"]] = jl[["cant_r601", "cant_todo"]].fillna(0)
    jl["gi"] = jl.clmov == "601"
    ent = jl.groupby("ent").agg(ped=("ped", "first"), gi=("gi", "any"), cant_r601=("cant_r601", "sum"),
                                cant_todo=("cant_todo", "sum")).reset_index()
    D["_corte_mb51"] = corte
    ent["en_vl"] = ent["ent"].isin(set(D["vl06o"]["Entrega"].str.lstrip("0")))
    ent = ent.merge(m601, left_on="ent", right_index=True, how="left").merge(m602, left_on="ent", right_index=True, how="left")
    ent["q_mb51"] = ent.q_mb51.fillna(0)
    ent["q_602"] = ent.q_602.fillna(0)

    def est_r2(x):
        if x.q_mb51 == 0 and x.q_602 == 0:
            if x.en_vl and x.cant_r601 > 0:
                return "Sin movimiento 601 en MB51"
            if x.cant_todo > 0:
                return "No aplica (fuera del alcance de VL06O/MB51)"
            return "No aplica (sin material de stock)" if x.gi else "Entrega sin salida contabilizada"
        if x.q_602 > 0:
            return "Salida revertida (602)" if x.q_602 >= x.q_mb51 - 0.0005 else "Salida con reversa parcial (602)"
        if x.cant_r601 <= 0:
            return "Movimiento MB51 sin salida en VBFA"
        if abs(x.q_mb51 - x.cant_r601) > 0.001:
            return "Cantidad MB51 <> VBFA"
        return "OK"
    ent["R2 Entrega↔Salida"] = ent.apply(est_r2, axis=1)
    D["_ent"] = ent
    # entregas sin pedido en VBFA (MB51 huérfanos)
    huerf = mb[(mb.cl == "601") & (~mb.ent.isin(set(j["sub"])))]
    D["_mb_huerfanos"] = huerf

    prio2 = ["Sin movimiento 601 en MB51", "Cantidad MB51 <> VBFA", "Movimiento MB51 sin salida en VBFA", "Salida con reversa parcial (602)",
             "Salida revertida (602)", "Entrega sin salida contabilizada", "OK",
             "No aplica (fuera del alcance de VL06O/MB51)", "No aplica (sin material de stock)"]
    e2 = ent.groupby("ped")["R2 Entrega↔Salida"].apply(lambda s: peor(s, prio2)).rename("R2 Entrega↔Salida")
    ped = ped.merge(e2, left_on="ped", right_index=True, how="left")
    ped["R2 Entrega↔Salida"] = ped["R2 Entrega↔Salida"].fillna("No aplica (sin entrega)")
    ped = ped.rename(columns={"ped": "Pedido", "lineas": "Líneas", "lin_con_entrega": "Líneas con entrega",
                              "entregas": "Entrega(s)", "lin_facturadas": "Líneas facturadas vigentes",
                              "lin_canceladas": "Líneas con factura cancelada", "facturas_vigentes": "Factura(s) vigente(s)"})
    # cliente de la entrega (VL06O)
    vl = D["vl06o"].copy()
    vl["ent"] = vl["Entrega"].str.lstrip("0")
    cli = vl.groupby("Documento compras")["Destinatario mcía."].first()
    cli.index = cli.index.str.lstrip("0")
    ped["Cliente (VL06O)"] = ped["Pedido"].map(cli)
    cols = ["Pedido", "Cliente (VL06O)", "Líneas", "Líneas con entrega", "Entrega(s)", "Líneas facturadas vigentes",
            "Líneas con factura cancelada", "Factura(s) vigente(s)", "R1 Pedido↔Entrega", "R2 Entrega↔Salida", "R3 Entrega↔Factura"]
    return ped[cols]


def bloque_r4(D):
    """Factura SD <-> FI (FBL5N RV)."""
    log("R4 · Factura SD ↔ contabilidad FI")
    m = D["_m"]
    inv = m.groupby("sub").agg(lineas=("pos_sub", "size"), cancel=("cancelada", "sum"),
                               neto_total=("valor", "sum"), pedidos=("ped", "nunique"),
                               creada=("creado", "min"), fktyp=("fktyp", "first")).reset_index()
    vig = m[~m.cancelada].groupby("sub").valor.sum().rename("neto_vigente")
    inv = inv.merge(vig, left_on="sub", right_index=True, how="left")
    inv["neto_vigente"] = inv.neto_vigente.fillna(0)
    inv["estatus_sd"] = np.where(inv.cancel == 0, "Vigente", np.where(inv.cancel == inv.lineas, "Cancelada", "Parcialmente cancelada"))

    f = D["fbl5n"].copy()
    f = f[f["Clase de documento"].notna()]
    f["imp"] = num(f["Importe en moneda local"])
    rv = f[f["Clase de documento"] == "RV"].copy()
    rv["fac"] = rv["Asignación"].str.lstrip("0")
    rvc = rv.dropna(subset=["fac"]).groupby("fac").agg(doc_fi=("Nº documento", "first"), importe_rv=("imp", "sum"),
                                                       fecha_rv=("Fecha de documento", "first"), cliente=("Nombre", "first"),
                                                       compens=("Doc.compensación", "first"), n_rv=("imp", "size")).reset_index()
    inv = inv.merge(rvc, left_on="sub", right_on="fac", how="left")
    inv["ratio"] = inv.importe_rv / inv.neto_vigente.replace(0, np.nan)

    def est(x):
        if pd.isna(x.doc_fi):
            return "Sin RV en FBL5N (revisar alcance del reporte)" if x.estatus_sd != "Cancelada" else "Cancelada en SD"
        if x.estatus_sd == "Cancelada":
            return "Cancelada en SD pero con RV en FBL5N"
        if x.n_rv > 1:
            return "RV duplicado para la misma factura"
        if pd.isna(x.ratio):
            return "Neto vigente = 0"
        if abs(x.ratio - IVA) <= BANDA_IVA:
            return "OK"
        if BANDA_COMB[0] <= x.ratio <= BANDA_COMB[1]:
            return "Revisar impuestos (IEPS / mezcla)"
        return "Diferencia de importe"
    inv["R4 Factura↔FI"] = inv.apply(est, axis=1)
    inv["Compensación"] = np.where(inv.doc_fi.isna(), "", np.where(inv.compens.notna(), "Compensada", "Abierta"))
    out = inv.rename(columns={"sub": "Factura SD", "creada": "Creada", "fktyp": "Tipo fact. (L=entrega, A=pedido)",
                              "estatus_sd": "Estatus SD", "neto_vigente": "Neto vigente SD", "doc_fi": "Doc. FI (RV)",
                              "importe_rv": "Importe RV (FBL5N)", "ratio": "Ratio RV/Neto", "cliente": "Cliente (FBL5N)",
                              "compens": "Doc. compensación", "lineas": "Líneas", "pedidos": "Pedidos"})
    cols = ["Factura SD", "Creada", "Tipo fact. (L=entrega, A=pedido)", "Estatus SD", "Líneas", "Pedidos", "Neto vigente SD",
            "Doc. FI (RV)", "Cliente (FBL5N)", "Importe RV (FBL5N)", "Ratio RV/Neto", "Compensación", "Doc. compensación", "R4 Factura↔FI"]
    out = out[cols]

    # RV sin factura en el VBFA / sin Asignación
    sin = rv[~rv.fac.isin(set(inv["sub"])) | rv.fac.isna()].copy()
    sin["Motivo"] = np.where(sin.fac.isna(), "RV sin número de factura (posible anticipo)", "Factura RV no aparece en VBFA")
    sin = sin[["Nº documento", "Asignación", "Fecha de documento", "Nombre", "Cta.contrapartida", "imp", "Doc.compensación", "Motivo"]]
    sin.columns = ["Doc. FI (RV)", "Asignación", "Fecha", "Cliente", "Cta. contrapartida", "Importe", "Doc. compensación", "Motivo"]
    D["_rv"], D["_rv_sin"] = rv, sin
    return out, sin


def _rfc_cliente(nombre_to_rfc, n):
    return nombre_to_rfc.get(norm_nombre(n), "")


def bloque_r5(D, r4):
    """Factura SAP (RV) <-> CFDI. Heurístico: cliente + importe + fecha."""
    log("R5 · Factura SAP ↔ CFDI")
    cf = D["cfdi"].copy()
    cf["tot"] = num(cf["Total"]).round(2)
    cf["fe"] = pd.to_datetime(cf["Fecha Emision"].str[:10], errors="coerce")
    cf["nn"] = cf["Nombre Receptor"].map(norm_nombre)
    cfi = cf[cf.TipoComprobante.str.startswith("I", na=False)]
    rv = D["_rv"].copy()
    rv["imp"] = rv.imp.round(2)
    rv["fe"] = pd.to_datetime(rv["Fecha de documento"], errors="coerce")
    rv["nn"] = rv["Nombre"].map(norm_nombre)
    mm = rv.merge(cfi[["UUID", "Serie", "Folio", "nn", "tot", "fe", "Estado SAT", "Metodo de Pago", "RFC Receptor"]],
                  left_on=["nn", "imp"], right_on=["nn", "tot"], how="left", suffixes=("", "_c"))
    mm["dd"] = (mm.fe_c - mm.fe).dt.days
    mm = mm[mm.UUID.isna() | (mm.dd.abs() <= VENTANA_CFDI_DIAS)]
    g = mm.groupby("Nº documento")
    res = g.agg(n=("UUID", lambda s: s.notna().sum()), uuid=("UUID", lambda s: ", ".join(s.dropna()) if s.notna().sum() <= 3 else "varios"),
                serie_folio=("Folio", lambda s: ", ".join(s.dropna().astype(str)[:3])), rfc=("RFC Receptor", "first"),
                estado=("Estado SAT", "first"), metodo=("Metodo de Pago", "first"), dd=("dd", "min")).reset_index()
    base = rv[["Nº documento", "Asignación", "Fecha de documento", "Nombre", "imp", "Doc.compensación"]].merge(res, on="Nº documento", how="left")
    base["n"] = base.n.fillna(0)

    def est(x):
        if pd.isna(x["Asignación"]):
            return "RV sin número de factura"
        if x.n == 0:
            return "Sin CFDI probable"
        if x.n == 1:
            return "CFDI cancelado en SAT" if x.estado == "Cancelado" else "Probable (1 CFDI)"
        return "Ambiguo (varios CFDI)"
    base["R5 Factura↔CFDI"] = base.apply(est, axis=1)
    out = base.rename(columns={"Nº documento": "Doc. FI (RV)", "Fecha de documento": "Fecha", "Nombre": "Cliente",
                               "imp": "Importe RV", "n": "CFDI candidatos", "uuid": "UUID candidato", "serie_folio": "Folio CFDI",
                               "rfc": "RFC receptor", "estado": "Estado SAT", "metodo": "Método pago", "dd": "Días CFDI−RV",
                               "Doc.compensación": "Doc. compensación"})
    out = out[["Doc. FI (RV)", "Asignación", "Fecha", "Cliente", "Importe RV", "CFDI candidatos", "UUID candidato", "Folio CFDI",
               "RFC receptor", "Método pago", "Estado SAT", "Días CFDI−RV", "Doc. compensación", "R5 Factura↔CFDI"]]
    D["_cfi"] = cfi
    return out


def bloque_r6(D):
    """CFDI (PPD) <-> complemento de pago. Sin DoctoRelacionado solo es indicativo."""
    log("R6 · CFDI ↔ complemento de pago")
    p = D["pago"].copy()
    p["monto"] = num(p["MontoTotalPagos"]).round(2)
    p["fe"] = pd.to_datetime(p["Fecha Emision"].str[:10], errors="coerce")
    cfi = D["_cfi"]
    ppd = cfi[(cfi["Metodo de Pago"] == "PPD") & (cfi["Estado SAT"] != "Cancelado")]
    por_rfc = ppd.groupby("RFC Receptor").agg(n_ppd=("UUID", "size"), suma_ppd=("tot", "sum"))
    p = p.merge(por_rfc, left_on="RFC Receptor", right_index=True, how="left")
    un = ppd[["RFC Receptor", "tot"]].copy(); un["k"] = 1
    uno = un.groupby(["RFC Receptor", "tot"]).size().rename("n_unico").reset_index()
    p = p.merge(uno, left_on=["RFC Receptor", "monto"], right_on=["RFC Receptor", "tot"], how="left")

    def est(x):
        if x["Estado SAT"] == "Cancelado":
            return "Complemento cancelado"
        if pd.isna(x.n_ppd):
            return "Sin factura PPD del RFC"
        if x.n_unico == 1:
            return "Probable (monto = 1 factura PPD)"
        return "Requiere XML (DoctoRelacionado)"
    p["R6 CFDI↔Complemento"] = p.apply(est, axis=1)
    out = p.rename(columns={"RFC Receptor": "RFC receptor", "Nombre Receptor": "Cliente", "fe": "Fecha", "monto": "Monto del pago",
                            "n_ppd": "Facturas PPD del RFC", "suma_ppd": "Suma PPD del RFC"})
    out["Complemento"] = out["Serie"].fillna("") + "-" + out["Folio"].fillna("")
    out = out[["Complemento", "UUID", "Fecha", "RFC receptor", "Cliente", "Estado SAT", "Monto del pago",
               "Facturas PPD del RFC", "Suma PPD del RFC", "R6 CFDI↔Complemento"]]
    # PPD sin ningún complemento del RFC
    rfc_con_pago = set(D["pago"]["RFC Receptor"])
    sp = ppd[~ppd["RFC Receptor"].isin(rfc_con_pago)][["Serie", "Folio", "UUID", "Fecha Emision", "RFC Receptor", "Nombre Receptor", "tot"]].copy()
    sp.columns = ["Serie", "Folio", "UUID", "Fecha emisión", "RFC receptor", "Cliente", "Total"]
    return out, sp


def bloque_r7(D):
    """Complemento <-> depósito (DZ en la cuenta bancaria) y aplicación a facturas.
    El grupo de compensación del DZ (columna Doc.compensación del DZ en FBL5N) reúne
    las facturas RV, otros documentos (DG, AB, DA) y los pagos que se cerraron juntos."""
    log("R7 · Complemento ↔ depósito ↔ aplicación")
    b = D["banco"].copy()
    b["imp"] = num(b["Importe en moneda local"]).round(2)
    b["fe"] = pd.to_datetime(b["Fecha de documento"], errors="coerce")
    dz = b[b["Clase de documento"] == "DZ"].copy()
    f = D["fbl5n"][D["fbl5n"]["Clase de documento"].notna()].copy()
    f["imp"] = num(f["Importe en moneda local"])
    f["clase"] = f["Clase de documento"]
    f["grupo"] = f["Doc.compensación"]
    fdz = f[f.clase == "DZ"].drop_duplicates("Nº documento").set_index("Nº documento")
    dz["grupo"] = dz["Nº documento"].map(fdz["grupo"])
    dz["en_fbl5n"] = dz["Nº documento"].isin(fdz.index)
    dz["cliente_fbl5n"] = dz["Nº documento"].map(fdz["Nombre"])

    fg = f.dropna(subset=["grupo"])
    g_rv = fg[fg.clase == "RV"].groupby("grupo").agg(
        n_rv=("imp", "size"), rv_sum=("imp", "sum"),
        facturas=("Asignación", lambda s: ", ".join(sorted(x.lstrip("0") for x in s.dropna()))))
    g_ot = fg[fg.clase.isin(["DG", "AB", "DA", "SA"])].groupby("grupo").imp.sum().rename("otros_sum")
    g_dz = fg[fg.clase == "DZ"].groupby("grupo").agg(n_dz=("imp", "size"), dz_sum=("imp", "sum"))
    g_tot = fg.groupby("grupo").imp.sum().rename("balance")
    for g in (g_rv, g_ot, g_dz, g_tot):
        dz = dz.merge(g, left_on="grupo", right_index=True, how="left")
    for c in ["n_rv", "rv_sum", "otros_sum", "n_dz", "dz_sum", "balance"]:
        dz[c] = dz[c].fillna(0)
    dz["facturas"] = dz.facturas.fillna("")

    p = D["pago"].copy()
    p["monto"] = num(p["MontoTotalPagos"]).round(2)
    p["fe"] = pd.to_datetime(p["Fecha Emision"].str[:10], errors="coerce")
    p["rfc9"] = p["RFC Receptor"].str[:9]
    dz["rfc9"] = dz["Cta.contrapartida"].str[:9]

    def buscar_compl(base, col_monto):
        t = base[["Nº documento", "fe", "rfc9"]].assign(m=base[col_monto].round(2))
        mm = t.merge(p[["UUID", "Folio", "monto", "fe", "rfc9", "Estado SAT"]], left_on="m", right_on="monto",
                     how="left", suffixes=("", "_p"))
        mm["dd"] = (mm.fe_p - mm.fe).dt.days
        mm = mm[mm.UUID.isna() | mm.dd.between(-VENTANA_PAGO_DIAS, 30)]
        mm["rfc_ok"] = mm.rfc9 == mm.rfc9_p
        return mm.groupby("Nº documento").agg(
            n=("UUID", lambda s: s.notna().sum()), compl=("Folio", lambda s: ", ".join(s.dropna().astype(str)[:3])),
            uuid=("UUID", lambda s: ", ".join(s.dropna()[:2])), rfc_ok=("rfc_ok", lambda s: bool(s.any())),
            dd=("dd", "min"))

    g1 = buscar_compl(dz, "imp")
    dz["monto_grupo"] = np.where(dz.n_dz > 1, -dz.dz_sum, np.nan)
    g2 = buscar_compl(dz[dz.n_dz > 1].assign(monto_grupo=lambda d: d.monto_grupo), "monto_grupo")
    dz = dz.merge(g1, left_on="Nº documento", right_index=True, how="left")
    dz["n"] = dz.n.fillna(0)
    dz["via_grupo"] = False
    falta = (dz.n == 0) & (dz.n_dz > 1)
    for c in ["n", "compl", "uuid", "rfc_ok", "dd"]:
        dz.loc[falta, c] = dz.loc[falta, "Nº documento"].map(g2[c])
    dz["via_grupo"] = falta & dz["n"].fillna(0).gt(0)
    dz["n"] = dz.n.fillna(0)

    def est(x):
        if not x.en_fbl5n:
            return "DZ no aparece en FBL5N"
        if pd.isna(x.grupo):
            return "Pendiente de aplicar (partida abierta)"
        if abs(x.balance) > TOL_IMPORTE:
            return "Compensación incompleta (partidas fuera del extracto FBL5N)"
        if x.n_rv == 0:
            return "Compensado sin facturas (anticipo u otros documentos)"
        if abs(x.otros_sum) > TOL_IMPORTE:
            return "Aplicado con ajustes (DG/AB/DA)"
        if x.n == 0:
            return "Aplicado, sin complemento de pago"
        if x.n > 1:
            return "Aplicado, complemento ambiguo"
        if not bool(x.rfc_ok):
            return "Aplicado, complemento de otro RFC"
        return "OK"
    dz["R7 Complemento↔Depósito"] = dz.apply(est, axis=1)
    dz["banco_comp"] = np.where(dz["Doc.compensación"].notna(), "Sí (" + dz["Doc.compensación"].fillna("") + ")", "No")
    out = dz.rename(columns={"Nº documento": "Doc. DZ", "Cta.contrapartida": "Cliente (cód.)", "imp": "Importe depósito",
                             "fe": "Fecha", "facturas": "Facturas compensadas", "n_rv": "No. facturas",
                             "rv_sum": "Suma facturas RV", "otros_sum": "Otros docs (DG/AB/DA)", "n_dz": "Pagos en el grupo",
                             "balance": "Balance del grupo", "compl": "Folio complemento", "uuid": "UUID complemento",
                             "dd": "Días compl.−depósito", "n": "Complementos candidatos", "cliente_fbl5n": "Cliente (FBL5N)",
                             "banco_comp": "Línea bancaria compensada (SA)", "grupo": "Doc. compensación"})
    out["Complemento por suma del grupo"] = np.where(out["via_grupo"], "Sí", "")
    out = out[["Doc. DZ", "Fecha", "Cliente (cód.)", "Cliente (FBL5N)", "Importe depósito", "Doc. compensación", "Pagos en el grupo",
               "Facturas compensadas", "No. facturas", "Suma facturas RV", "Otros docs (DG/AB/DA)", "Balance del grupo",
               "Complementos candidatos", "Folio complemento", "UUID complemento", "Complemento por suma del grupo",
               "Días compl.−depósito", "Línea bancaria compensada (SA)", "R7 Complemento↔Depósito"]].copy()
    out["Facturas compensadas"] = out["Facturas compensadas"].fillna("")

    usados = set(p[p.Folio.astype(str).isin(set(sum([str(x).split(", ") for x in out["Folio complemento"].fillna("")], [])))].UUID)
    sd = p[~p.UUID.isin(usados) & (p["Estado SAT"] != "Cancelado")][["Serie", "Folio", "UUID", "fe", "RFC Receptor", "Nombre Receptor", "monto"]].copy()
    sd.columns = ["Serie", "Folio", "UUID", "Fecha", "RFC receptor", "Cliente", "Monto"]
    sd["Nota"] = "Sin depósito DZ en la cuenta cargada (puede ser otro banco)"
    sa = b[b["Clase de documento"] == "SA"].imp.sum()
    D["_cuadre_banco"] = {"dz": float(dz.imp.sum()), "sa": float(sa), "n_dz": int(len(dz))}
    return out, sd


# ===================================================================== SALIDAS
def ejecutar(carpeta, salida):
    """Ejecuta la conciliación con los archivos de una carpeta de período."""
    os.makedirs(salida, exist_ok=True)
    cache_dir = os.path.join(salida, "_cache")
    # El cache se conserva; cada fuente se invalida por tamaño y fecha de modificación.
    os.makedirs(cache_dir, exist_ok=True)
    D = cargar(carpeta, cache_dir)

    ped = bloque_cadena(D)
    r4, r4_sin = bloque_r4(D)
    r5 = bloque_r5(D, r4)
    r6, r6_ppd = bloque_r6(D)
    r7, r7_sin = bloque_r7(D)

    bloques = [
        ("R1", "Pedido ↔ Entrega", "Cadena por pedido", ped, "R1 Pedido↔Entrega", "SAP VBFA (SE16N)"),
        ("R2", "Entrega ↔ Salida de mercancía", "Cadena por pedido", ped, "R2 Entrega↔Salida", "VBFA + MB51 (601)"),
        ("R3", "Entrega ↔ Factura", "Cadena por pedido", ped, "R3 Entrega↔Factura", "VBFA sin facturas canceladas (N)"),
        ("R4", "Factura ↔ Contabilidad FI", "R4 Factura-FI", r4, "R4 Factura↔FI", "VBFA + FBL5N (RV)"),
        ("R5", "Factura SAP ↔ CFDI", "R5 Factura-CFDI", r5, "R5 Factura↔CFDI", "FBL5N + CFDI (heurístico)"),
        ("R6", "CFDI ↔ Complemento de pago", "R6 CFDI-Complemento", r6, "R6 CFDI↔Complemento", "CFDI + Pagos (falta XML)"),
        ("R7", "Complemento ↔ Depósito / aplicación", "R7 Complemento-Deposito", r7, "R7 Complemento↔Depósito", "Banco 110206701 + FBL5N + Pagos"),
    ]
    from esm_salida import escribir_excel, escribir_html
    res = escribir_excel(os.path.join(salida, "Resultado_Trazabilidad_ESM.xlsx"), D, bloques,
                         extra={"r4_sin": r4_sin, "r6_ppd": r6_ppd, "r7_sin": r7_sin})
    escribir_html(os.path.join(salida, "Tablero_ESM.html"), D, bloques, res)
    log("Listo: " + salida)
    return os.path.join(salida, "Resultado_Trazabilidad_ESM.xlsx")


def main():
    carpeta = sys.argv[1] if len(sys.argv) > 1 else "."
    salida = sys.argv[2] if len(sys.argv) > 2 else os.path.join(carpeta, "salida_esm")
    ejecutar(carpeta, salida)


if __name__ == "__main__":
    main()


def _norm_doc_r4(value):
    """Normaliza identificadores SAP sin convertirlos a número."""
    if pd.isna(value):
        return ""
    s = str(value).strip().upper()
    s = re.sub(r"\.0$", "", s)
    s = re.sub(r"\s+", "", s)
    return s.lstrip("0") or ("0" if s else "")


def bloque_r4_v3_archivos(vbrk_path, fbl5n_path):
    """
    R4 v3.0 independiente: VBRK.Doc.facturación ↔ FBL5N.Doc.facturación.
    Mantiene todas las facturas VBRK y todas las partidas FBL5N relacionadas.
    No interpreta vínculo documental como pago/compensación.
    """
    log("R4 v3.0 · VBRK ↔ FBL5N por Doc.facturación")
    v = pd.read_excel(vbrk_path, dtype=str)
    f = pd.read_excel(fbl5n_path, dtype=str)
    required_v = ["Doc.facturación", "Sociedad", "Organización ventas", "Fecha factura",
                  "Clase de factura", "Tipo doc.comercial", "Moneda del documento",
                  "Valor neto", "Importe del impuesto", "Pagador", "Solicitante",
                  "Status contabilidad", "Anulada", "Doc.factur.anulado"]
    required_f = ["Doc.facturación", "Nº documento", "Clase de documento",
                  "Fecha de documento", "Importe en moneda local", "Moneda local",
                  "Doc.compensación", "Asignación", "Referencia"]
    miss_v = [c for c in required_v if c not in v.columns]
    miss_f = [c for c in required_f if c not in f.columns]
    if miss_v or miss_f:
        raise ValueError(f"Esquema R4 incompleto. VBRK faltantes={miss_v}; FBL5N faltantes={miss_f}")

    v = v.copy()
    f = f.copy()
    v["_key"] = v["Doc.facturación"].map(_norm_doc_r4)
    f["_key"] = f["Doc.facturación"].map(_norm_doc_r4)
    v["_neto"] = pd.to_numeric(v["Valor neto"].astype(str).str.replace(",", "", regex=False), errors="coerce")
    v["_iva"] = pd.to_numeric(v["Importe del impuesto"].astype(str).str.replace(",", "", regex=False), errors="coerce")
    v["_total"] = (v["_neto"] + v["_iva"]).round(2)
    f["_importe"] = pd.to_numeric(f["Importe en moneda local"].astype(str).str.replace(",", "", regex=False), errors="coerce")
    f_valid = f[f["_key"].ne("")].copy()

    # Agregados documentales: clases y documentos FI sin perder contrapartidas.
    agg = f_valid.groupby("_key", dropna=False).agg(
        Registros_FBL5N=("Nº documento", "count"),
        Documentos_FI=("Nº documento", lambda s: ", ".join(pd.unique(s.dropna().astype(str)))),
        Clases_FI=("Clase de documento", lambda s: ", ".join(pd.unique(s.dropna().astype(str)))),
        Documentos_compensacion=("Doc.compensación", lambda s: ", ".join(pd.unique(s.dropna().astype(str)))),
        Asignaciones_FBL5N=("Asignación", lambda s: ", ".join(pd.unique(s.dropna().astype(str)))),
        Referencias_FBL5N=("Referencia", lambda s: ", ".join(pd.unique(s.dropna().astype(str)))),
    )
    rv = f_valid[f_valid["Clase de documento"].astype(str).str.strip().eq("RV")].copy()
    rv_agg = rv.groupby("_key").agg(
        Documentos_RV=("Nº documento", lambda s: ", ".join(pd.unique(s.dropna().astype(str)))),
        Registros_RV=("Nº documento", "count"),
        Importe_RV=(" _importe" if " _importe" in rv.columns else "_importe", "sum"),
        Monedas_RV=("Moneda local", lambda s: ", ".join(pd.unique(s.dropna().astype(str)))),
        Fechas_RV=("Fecha de documento", lambda s: ", ".join(pd.unique(s.dropna().astype(str)))),
    )
    out = v.merge(agg, left_on="_key", right_index=True, how="left")
    out = out.merge(rv_agg, left_on="_key", right_index=True, how="left")
    out["Moneda_FI"] = out["Monedas_RV"].fillna("")
    out["Moneda_coincide"] = out.apply(
        lambda r: bool(str(r.get("Moneda del documento", "")).strip())
        and set(x.strip() for x in str(r.get("Moneda_FI", "")).split(",") if x.strip())
        == {str(r.get("Moneda del documento", "")).strip()}, axis=1)
    out["Diferencia_RV_vs_VBRK"] = (pd.to_numeric(out["Importe_RV"], errors="coerce") - out["_total"]).round(2)
    out["Clases_FI_lista"] = out["Clases_FI"].fillna("")
    out["Tiene_vinculo_directo"] = out["Registros_FBL5N"].notna()
    out["Tiene_RV"] = pd.to_numeric(out["Registros_RV"], errors="coerce").fillna(0).gt(0)
    out.loc[out["Tiene_RV"] & ~out["Moneda_coincide"], "Diferencia_RV_vs_VBRK"] = pd.NA
    out["N_clases_FI"] = out["Clases_FI_lista"].map(lambda s: len([x for x in s.split(", ") if x]))
    out["Resultado_R4"] = "SIN VÍNCULO DIRECTO EN FBL5N"
    out.loc[out["Tiene_vinculo_directo"] & ~out["Tiene_RV"], "Resultado_R4"] = "VÍNCULO FBL5N SIN DOCUMENTO RV"
    out.loc[out["Tiene_RV"] & (out["N_clases_FI"] > 1), "Resultado_R4"] = "RV COMBINADO CON OTROS DOCUMENTOS FI"
    out.loc[out["Tiene_RV"] & (out["N_clases_FI"] == 1) & out["Diferencia_RV_vs_VBRK"].abs().le(0.01), "Resultado_R4"] = "RV ENCONTRADO – IMPORTE CUADRA"
    out.loc[out["Tiene_RV"] & ~out["Moneda_coincide"], "Resultado_R4"] = "REVISAR MONEDA: NO COMPARAR IMPORTES"
    out.loc[out["Tiene_RV"] & (out["N_clases_FI"] == 1) & out["Diferencia_RV_vs_VBRK"].abs().gt(0.01), "Resultado_R4"] = "RV ENCONTRADO – DIFERENCIA DE IMPORTE"
    out.loc[out["Tiene_RV"] & (out["N_clases_FI"] == 1) & out["_total"].isna(), "Resultado_R4"] = "RV ENCONTRADO – TOTAL VBRK NO DISPONIBLE"

    # Excepciones específicas: conservar cancelación y documento de referencia.
    out["Observacion_R4"] = ""
    out.loc[out["Resultado_R4"].eq("SIN VÍNCULO DIRECTO EN FBL5N"), "Observacion_R4"] = "Revisar alcance FBL5N, anulación o relación documental"
    out.loc[out["Anulada"].fillna("").astype(str).str.upper().isin(["X", "SI", "SÍ", "1"]), "Observacion_R4"] = "Factura marcada como anulada en VBRK"
    out.loc[out["Doc.factur.anulado"].notna() & out["Doc.factur.anulado"].astype(str).str.strip().ne(""), "Observacion_R4"] = (
        "Documento de anulación relacionado: " + out["Doc.factur.anulado"].fillna("").astype(str)
    )

    columns = {
        "Doc.facturación": "Factura SAP", "Sociedad": "Sociedad", "Organización ventas": "Organización ventas",
        "Fecha factura": "Fecha factura", "Clase de factura": "Clase de factura",
        "Tipo doc.comercial": "Tipo doc.comercial", "Pagador": "Pagador", "Solicitante": "Solicitante",
        "Moneda del documento": "Moneda documento SAP", "_neto": "Neto VBRK", "_iva": "IVA VBRK", "_total": "Total VBRK",
        "Status contabilidad": "Status contabilidad", "Anulada": "Anulada",
        "Doc.factur.anulado": "Doc.factur.anulado", "Documentos_FI": "Documentos FI",
        "Clases_FI": "Clases documento FI", "Registros_FBL5N": "Registros FBL5N",
        "Documentos_RV": "Documentos FI (RV)", "Registros_RV": "Registros RV",
        "Importe_RV": "Importe RV", "Monedas_RV": "Monedas FI", "Moneda_coincide": "Moneda coincide",
        "Fechas_RV": "Fechas FI",
        "Diferencia_RV_vs_VBRK": "Diferencia RV vs VBRK", "Documentos_compensacion": "Documentos compensación",
        "Asignaciones_FBL5N": "Asignaciones FBL5N", "Referencias_FBL5N": "Referencias FBL5N",
        "Resultado_R4": "Resultado R4", "Observacion_R4": "Observación R4"
    }
    detail = out.rename(columns=columns)
    keep = list(columns.values())
    detail = detail[[c for c in keep if c in detail.columns]].copy()
    detail["Factura SAP"] = detail["Factura SAP"].astype(str)
    exceptions = detail[~detail["Resultado R4"].eq("RV ENCONTRADO – IMPORTE CUADRA")].copy()
    linked = int(out["Tiene_vinculo_directo"].sum())
    rv_count = int(out["Tiene_RV"].sum())
    combined = int((out["Tiene_RV"] & (out["N_clases_FI"] > 1)).sum())
    no_rv = int((out["Tiene_vinculo_directo"] & ~out["Tiene_RV"]).sum())
    exact_single = int((out["Tiene_RV"] & (out["N_clases_FI"] == 1) & out["Diferencia_RV_vs_VBRK"].abs().le(0.01)).sum())
    metrics = {
        "facturas_vbrk": int(len(out)), "vinculo_directo_fbl5n": linked,
        "cobertura_documental": round(linked / len(out), 6) if len(out) else 0,
        "facturas_con_rv": rv_count, "rv_unico_importe_cuadra": exact_single,
        "rv_combinado_otros_fi": combined, "vinculo_sin_rv": no_rv,
        "sin_vinculo_directo": int((~out["Tiene_vinculo_directo"]).sum()),
        "excepciones": int(len(exceptions))
    }
    return detail, exceptions, f_valid, metrics
