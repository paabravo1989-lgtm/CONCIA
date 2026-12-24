"""R5 por huella de litros: entregas SAP contra conceptos del CFDI."""
import re, collections
from pathlib import Path
import pandas as pd

OK = "Huella de litros e importe"


def _n(x):
    return str(x).strip().lstrip("0")


def _pre(p):
    return p[:9] if re.match(r"^[A-ZÑ&]{3}\d{6}", p) else p[:10]


def cruzar(inp, out, periodo):
    inp, out = Path(inp), Path(out)
    v = pd.read_excel(inp / "VL06O.XLSX", dtype=str).fillna("")
    lit = collections.defaultdict(list)
    for e, q in zip(v["Entrega"], v["Cantidad entrega"]):
        if e:
            lit[_n(e)].append(round(float(q), 3))
    op = pd.read_excel(out / f"Resultado_Operativo_R1_R3_{periodo}.xlsx", sheet_name="Cadena por pedido", dtype=str).fillna("")
    ent, mixto = collections.defaultdict(set), set()
    for es, fs in zip(op["Entrega(s)"], op["Factura(s) vigente(s)"]):
        f, e = [_n(x) for x in re.findall(r"\d{8,10}", fs)], [_n(x) for x in re.findall(r"\d{8,10}", es)]
        if len(f) == 1:
            ent[f[0]].update(e)
        else:
            mixto.update(f)
    cfdi = inp / "ESM_FacturasConceptos.xlsx"
    c = pd.read_excel(cfdi, sheet_name="Conceptos", header=None, dtype=str).fillna("")
    h = c.index[c.apply(lambda r: "UUID" in r.values, axis=1)][0]
    c.columns = c.iloc[h]
    c = c.iloc[h + 1:]
    c = c[(c["Estado SAT"] == "Vigente") & c["TipoComprobante"].str.startswith("I")].copy()
    c["q"] = pd.to_numeric(c["Cantidad"], errors="coerce").round(3)
    tot = pd.read_excel(cfdi, sheet_name="Facturas", header=2, dtype=str)
    tot = dict(zip(tot["UUID"].str.upper(), pd.to_numeric(tot["Total"], errors="coerce")))
    cf, idx = {}, collections.defaultdict(list)
    for u, g in c.groupby("UUID"):
        u, huella = u.upper(), tuple(sorted(g["q"]))
        cf[u] = (g["RFC Receptor"].iloc[0], f'{g["Serie"].iloc[0]}-{g["Folio"].iloc[0]}')
        idx[huella].append(u)
    sap = pd.read_excel(out / f"Resultado_R5_Factura_CFDI_{periodo}.xlsx", sheet_name="R5 Facturas SAP", dtype=str).fillna("")
    filas = []
    for _, r in sap.iterrows():
        n, es = _n(r["Doc.facturación"]), ent.get(_n(r["Doc.facturación"]), set())
        res, uuid = "Sin entregas ligadas", ""
        if es and (n in mixto or any(e not in lit for e in es)):
            res = "Entregas incompletas"
        elif es:
            huella = tuple(sorted(q for e in es for q in lit[e]))
            total = pd.to_numeric(r.get("Total SAP"), errors="coerce")
            m = [u for u in idx.get(huella, []) if cf[u][0].startswith(_pre(r["Pagador"])) and abs(tot.get(u, float("nan")) - total) <= 1]
            res = OK if len(m) == 1 else "Varios CFDI con la misma huella" if m else "Huella distinta"
            uuid = m[0] if len(m) == 1 else ""
        prev = r.get("UUID candidato", "").upper()
        if res == OK and prev and prev != uuid:
            res = "Contradice al candidato por secuencia"
        filas.append({"Factura SAP": n, "Pagador": r["Pagador"], "Total SAP": r.get("Total SAP"), "Entregas": len(es),
                      "UUID por litros": uuid, "CFDI": cf[uuid][1] if uuid else "", "Resultado": res, "UUID por secuencia": prev})
    d = pd.DataFrame(filas)
    dup = d["UUID por litros"].ne("") & d["UUID por litros"].duplicated(keep=False)
    d.loc[dup, "Resultado"] = "Un CFDI reclamado por varias facturas"
    d.to_excel(out / f"Resultado_R5_Litros_{periodo}.xlsx", sheet_name="R5 Litros", index=False)
    return d
