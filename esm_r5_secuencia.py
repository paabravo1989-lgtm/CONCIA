"""R5 · Factura SAP <-> CFDI por secuencia (sin UUID en SAP).

Nivel 2/3 de la estrategia jerarquica. Nunca produce "OK": solo "Probable" con evidencia,
"Por revisar" o "No aplica". La confirmacion definitiva requiere UUID/folio fiscal de SAP.

Idea: el timbrado se hace en orden de factura, por lo que dentro de una serie
    Doc.facturacion - Folio = constante ("offset") en tramos consecutivos.
Un offset es *estable* si lo respaldan >= MIN_ANCLAS facturas distintas con RFC + fecha + total.
Cada factura se busca solo en los offsets estables y se valida contra RFC, fecha y total.
"""
import numpy as np
import pandas as pd

TOL_TOTAL = 1.00          # pesos; absorbe redondeo SAP (neto + IVA) vs CFDI
VENTANA_DIAS = (-30, 10)  # ventana ampliada: CFDI puede anteceder hasta 30 días; exige RFC+total únicos   # dias CFDI - factura: se observan CFDI emitidos hasta ~10 dias ANTES de la factura SAP
MIN_ANCLAS = 3
BANDA = 8                 # tolerancia (folios) alrededor de un offset estable: facturas contiguas se timbran en otro orden
GENERICOS = ("XAXX", "XEXX")

P_SEC = "Probable · secuencia + RFC + fecha + total"
P_DIR = "Probable · RFC + fecha + total únicos (sin secuencia)"
R_TOT = "Por revisar · secuencia y RFC coinciden, total distinto"
R_MULT = "Por revisar · varios candidatos"
R_DUP = "Por revisar · CFDI reclamado por varias facturas"
P_ORD = "Probable · RFC + fecha + total; asignación por orden entre importes iguales"
R_SIN = "Por revisar · sin CFDI candidato"
N_PER = "No aplica · fuera del periodo SAP cargado"
N_CAN = "No aplica · CFDI cancelado"
N_ANU = "No aplica · factura anulada en SAP"
N_SER = "No aplica · serie sin vínculos verificables con las facturas SAP cargadas"


def _norm_cfdi(cfdi):
    c = cfdi.copy()
    c["Serie"] = c["Serie"].astype(str).str.strip().str.upper()
    c["fol"] = pd.to_numeric(c["Folio"], errors="coerce")
    c["f"] = pd.to_datetime(c["Fecha Emision"], errors="coerce").dt.normalize()
    c["tot"] = pd.to_numeric(c["Total"], errors="coerce")
    c["moneda"] = c.get("Moneda", pd.Series("", index=c.index)).astype(str).str.strip().str.upper()
    c["rfc"] = c["RFC Receptor"].astype(str).str.strip().str.upper()
    c["r9"] = c["rfc"].str[:9]
    c["cancelado"] = c.get("Estado SAT", pd.Series("", index=c.index)).astype(str).str.lower().str.contains("cancel")
    c["ingreso"] = c.get("TipoComprobante", pd.Series("I", index=c.index)).astype(str).str.upper().str.startswith("I")
    return c


def _norm_sap(sap, mapa_rfc=None):
    s = sap.copy()
    s["inv"] = pd.to_numeric(s["Doc.facturación"], errors="coerce")
    s["fd"] = pd.to_datetime(s["Fecha factura"], errors="coerce").dt.normalize()
    s["tot"] = (pd.to_numeric(s["Valor neto"], errors="coerce") + pd.to_numeric(s["Importe del impuesto"], errors="coerce")).round(2)
    s["moneda"] = s.get("Moneda del documento", pd.Series("", index=s.index)).astype(str).str.strip().str.upper()
    s["pagador"] = s["Pagador"].astype(str).str.strip().str.upper()
    rfc_map = {str(k).strip().upper(): str(v).strip().upper() for k, v in (mapa_rfc or {}).items() if pd.notna(v)}
    s["rfc_clave"] = s["pagador"].map(rfc_map).fillna(s["pagador"])
    s["r9"] = s["rfc_clave"].str[:9]
    s["rfc_de_maestro"] = s["pagador"].isin(rfc_map)
    s["anulada"] = s.get("Anulada", pd.Series("", index=s.index)).astype(str).str.upper().str.strip().eq("X")
    s["generico"] = s["r9"].str.startswith(GENERICOS)
    return s


def cruzar_r5(cfdi, sap, mapa_rfc=None, tol=TOL_TOTAL, ventana=VENTANA_DIAS, min_anclas=MIN_ANCLAS, banda=BANDA):
    c, s = _norm_cfdi(cfdi), _norm_sap(sap, mapa_rfc)
    f0, f1 = s.fd.min() + pd.Timedelta(days=ventana[0]), s.fd.max() + pd.Timedelta(days=ventana[1])
    activo = s[~s.anulada & s.inv.notna()]

    # 1) pares candidatos: mismo RFC (completo si viene del maestro, prefijo 9 si no) y fecha en ventana
    base = c[c.ingreso & ~c.cancelado & c.fol.notna() & c.f.between(f0, f1)]
    p = activo.merge(base, on="r9", suffixes=("", "_c"))
    p = p[[str(a).startswith(b) if m else True for a, b, m in zip(p.rfc, p.rfc_clave, p.rfc_de_maestro)]]
    p["dias"] = (p.f - p.fd).dt.days
    p = p[p.dias.between(*ventana)].copy()
    # Nunca comparar importes de monedas distintas; si alguna fuente no informa moneda,
    # se conserva como candidato sujeto a revisión y queda documentado en la evidencia.
    p["moneda_ok"] = (
        p["moneda"].fillna("").astype(str).str.upper().eq("") |
        p["moneda_c"].fillna("").astype(str).str.upper().eq("") |
        p["moneda"].fillna("").astype(str).str.upper().eq(p["moneda_c"].fillna("").astype(str).str.upper())
    )
    p = p[p.moneda_ok].copy()
    p["off"] = (p.inv - p.fol).astype("int64")
    p["dif"] = (p.tot - p.tot_c).round(2)
    p["exacto"] = p.dif.abs() <= tol

    # 2) offsets estables: respaldados por >= min_anclas facturas distintas (no genericas) con total exacto
    anclas = p[p.exacto & ~p.generico].groupby(["Serie", "off"]).inv.nunique()
    estables = set(anclas[anclas >= min_anclas].index)
    series_con_vinculo = {k[0] for k in estables}
    por_serie = {}
    for a, b in estables:
        por_serie.setdefault(a, []).append(b)
    p["en_secuencia"] = [any(abs(o - e) <= banda for e in por_serie.get(a, ())) for a, o in zip(p.Serie, p.off)]

    # 3) clasificar cada factura
    res = {}
    for inv, g in p.groupby("inv"):
        seq = g[g.en_secuencia]
        ex = seq[seq.exacto]
        if len(ex) == 1:
            res[inv] = (ex.iloc[0], P_SEC, "secuencia")
        elif len(ex) > 1:
            res[inv] = (ex.iloc[0], R_MULT, "secuencia")
        elif len(seq):
            res[inv] = (seq.loc[seq.dif.abs().idxmin()], R_TOT, "secuencia")
        else:
            d = g[g.exacto & ~g.generico]
            res[inv] = (d.iloc[0], P_DIR, "directo") if len(d) == 1 else (None, R_MULT if len(d) > 1 else R_SIN, "")
    # CFDI reclamado por varias facturas -> degradar
    reclam = pd.Series({k: v[0].UUID for k, v in res.items() if v[0] is not None and v[1].startswith("Probable")})
    dup = set(reclam[reclam.duplicated(keep=False)].index)
    # Facturas con el mismo cliente e importe que comparten candidatos: se asignan por orden
    # (factura ascendente <-> folio ascendente) solo si hay exactamente tantos CFDI como facturas.
    if dup:
        cand = p[p.inv.isin(dup) & p.exacto & p.en_secuencia]
        padre = {}
        def raiz(x):
            while padre.setdefault(x, x) != x:
                padre[x] = padre[padre[x]]; x = padre[x]
            return x
        for i, u in zip(cand.inv, cand.UUID):
            padre[raiz(("i", i))] = raiz(("u", u))
        comp = {}
        for i, u in zip(cand.inv, cand.UUID):
            comp.setdefault(raiz(("i", i)), (set(), set()))
            comp[raiz(("i", i))][0].add(i); comp[raiz(("i", i))][1].add(u)
        ordenadas = set()
        for invs, uus in comp.values():
            if len(invs) == len(uus):
                sub = cand[cand.inv.isin(invs)].drop_duplicates("UUID").sort_values("fol")
                for i, (_, q) in zip(sorted(invs), sub.iterrows()):
                    par = cand[(cand.inv == i) & (cand.UUID == q.UUID)]
                    if len(par):
                        res[i] = (par.iloc[0], P_ORD, "secuencia + orden"); ordenadas.add(i)
        dup -= ordenadas
    # 'directo' sin secuencia debe ser unico tambien por el lado del CFDI
    cnt = p[p.exacto & ~p.generico].groupby("UUID").inv.nunique()

    filas = []
    for _, r in s.iterrows():
        inv = r.inv
        if r.anulada:
            est, ev, cand, met, off, dif, uuid = N_ANU, "Factura con marca de anulación en VBRK", "", "", "", "", ""
        elif inv in res:
            q, est, met = res[inv]
            cand = uuid = off = dif = ""
            ev = "Sin pares RFC+fecha" if q is None else ""
            if q is not None:
                uuid, off, dif = q.UUID, int(q.off), q.dif
                cand = f"{q.Serie}-{int(q.fol)}"
                if (inv in dup and est != P_ORD) or (est == P_DIR and cnt.get(q.UUID, 0) > 1):
                    est = R_DUP
                ev = (f"Serie {q.Serie}, folio {int(q.fol)}; factura−folio={off}; RFC {q.rfc}; "
                      f"CFDI {int(q.dias):+d} d vs factura; total SAP {r.tot:,.2f} vs CFDI {q.tot_c:,.2f} (dif {dif:+.2f}); moneda {r.moneda or 'no informada'}")
        else:
            est, ev, cand, met, off, dif, uuid = R_SIN, "Sin CFDI con mismo RFC y fecha en ventana", "", "", "", "", ""
        filas.append({"Doc.facturación": inv, "Fecha factura": r.fd, "Pagador": r.pagador, "Total SAP": r.tot,
                      "CFDI candidato (serie-folio)": cand, "UUID candidato": uuid, "Método": met,
                      "Offset factura−folio": off, "Dif. total": dif, "Estado R5": est, "Evidencia": ev})
    lado_sap = pd.DataFrame(filas)

    # 4) lado CFDI (hoja principal existente)
    asign = lado_sap[lado_sap["UUID candidato"].astype(str).ne("")].set_index("UUID candidato")
    filas_c = []
    for _, r in c.iterrows():
        u = r.UUID
        if r.cancelado:
            est, ev = N_CAN, "Estado SAT: cancelado"
        elif not r.f is pd.NaT and not (f0 <= r.f <= f1):
            est, ev = N_PER, f"Fuera de {f0:%Y-%m-%d} a {f1:%Y-%m-%d} (periodo de facturas SAP cargadas)"
        elif u in asign.index:
            a = asign.loc[u]; a = a.iloc[0] if isinstance(a, pd.DataFrame) else a
            est, ev = a["Estado R5"], a["Evidencia"]
        elif r.Serie not in series_con_vinculo and r.ingreso:
            est, ev = N_SER, "Ningún offset estable en esta serie con las facturas SAP cargadas (puede ser otra organización o sucursal)"
        else:
            est, ev = "Por revisar · sin factura SAP candidata", "Serie con vínculos verificables, pero este CFDI no cruza con ninguna factura cargada"
        filas_c.append({"UUID CFDI": u, "Serie": r.Serie, "Folio": r.get("Folio"), "RFC Receptor": r["RFC Receptor"],
                        "Cliente": r.get("Nombre Receptor"), "Fecha emisión": r["Fecha Emision"],
                        "Subtotal": r.get("SubTotal"), "IVA": r.get("IVA 16 Importe"), "Total CFDI": r.get("Total"),
                        "Estado SAT": r.get("Estado SAT"),
                        "Doc.facturación candidato": (asign.loc[u, "Doc.facturación"] if u in asign.index and not isinstance(asign.loc[u, "Doc.facturación"], pd.Series) else ""),
                        "Estado R5": est, "Evidencia": ev})
    lado_cfdi = pd.DataFrame(filas_c)

    vc = lado_sap["Estado R5"].value_counts()
    metrics = {"cfdi": len(lado_cfdi), "facturas_sap": len(lado_sap),
               "candidatos_referencia": int(vc.get(P_SEC, 0) + vc.get(P_DIR, 0) + vc.get(P_ORD, 0)),
               "probables_orden": int(vc.get(P_ORD, 0)),
               "probables_secuencia": int(vc.get(P_SEC, 0)), "probables_directo": int(vc.get(P_DIR, 0)),
               "total_distinto": int(vc.get(R_TOT, 0)), "varios_candidatos": int(vc.get(R_MULT, 0) + vc.get(R_DUP, 0)),
               "sin_cfdi": int(vc.get(R_SIN, 0)), "anuladas": int(vc.get(N_ANU, 0)),
               "offsets_estables": len(estables), "series_con_vinculo": ",".join(sorted(series_con_vinculo)),
               "confirmados": 0, "pendientes_validacion": int(len(lado_sap) - vc.get(N_ANU, 0))}
    return lado_cfdi, lado_sap, metrics
