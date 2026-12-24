# -*- coding: utf-8 -*-
"""Salidas del programa ESM: libro Excel por bloques y tablero HTML."""
import html
import numpy as np
import pandas as pd
from xlsxwriter.utility import xl_col_to_name

AZUL = "#1F3864"
FUENTE = "Arial"


def categoria(est):
    e = str(est)
    if e == "OK":
        return "OK"
    if e.startswith("Probable"):
        return "Probable"
    if e.startswith("No aplica") or e in ("Cancelada en SD", "Complemento cancelado"):
        return "No aplica"
    return "Por revisar"


def _fmt(wb):
    f = {}
    f["h"] = wb.add_format({"bold": True, "font_name": FUENTE, "font_color": "white", "bg_color": AZUL,
                            "border": 1, "text_wrap": True, "valign": "vcenter"})
    f["t"] = wb.add_format({"bold": True, "font_name": FUENTE, "font_size": 16, "font_color": AZUL})
    f["s"] = wb.add_format({"font_name": FUENTE, "font_size": 10, "font_color": "#595959"})
    f["n"] = wb.add_format({"font_name": FUENTE})
    f["b"] = wb.add_format({"font_name": FUENTE, "bold": True})
    f["int"] = wb.add_format({"font_name": FUENTE, "num_format": "#,##0"})
    f["intb"] = wb.add_format({"font_name": FUENTE, "num_format": "#,##0", "bold": True})
    f["m"] = wb.add_format({"font_name": FUENTE, "num_format": "#,##0.00"})
    f["r"] = wb.add_format({"font_name": FUENTE, "num_format": "0.0000"})
    f["p"] = wb.add_format({"font_name": FUENTE, "num_format": "0.0%", "bold": True})
    f["ok"] = wb.add_format({"bg_color": "#C6EFCE", "font_color": "#006100"})
    f["pr"] = wb.add_format({"bg_color": "#FFEB9C", "font_color": "#7F6000"})
    f["bad"] = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006"})
    f["na"] = wb.add_format({"bg_color": "#EDEDED", "font_color": "#595959"})
    f["nota"] = wb.add_format({"font_name": FUENTE, "italic": True, "font_color": "#7F7F7F", "text_wrap": True, "valign": "top"})
    return f


def _hoja_df(wb, f, nombre, df, col_estatus=None, anchos=None):
    ws = wb.add_worksheet(nombre)
    df = df.copy()
    for c in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[c]):
            df[c] = df[c].dt.strftime("%Y-%m-%d")
    df = df.astype(object).where(df.notna(), "")
    for j, c in enumerate(df.columns):
        ws.write(0, j, c, f["h"])
    ws.set_row(0, 32)
    vals = df.values.tolist()
    for i, row in enumerate(vals, start=1):
        for j, v in enumerate(row):
            if isinstance(v, (np.floating, float)):
                ws.write_number(i, j, float(v), f["m"]) if v == v else ws.write_blank(i, j, None)
            elif isinstance(v, (np.integer, int)):
                ws.write_number(i, j, int(v), f["int"])
            elif isinstance(v, (np.bool_, bool)):
                ws.write(i, j, "Sí" if v else "No", f["n"])
            else:
                ws.write(i, j, v, f["n"])
    for j, c in enumerate(df.columns):
        w = min(48, max(11, int(df[c].astype(str).str.len().quantile(0.9)) + 2 if len(df) else 12, len(str(c)) + 2))
        ws.set_column(j, j, w)
    ws.freeze_panes(1, 1)
    if len(df):
        ws.autofilter(0, 0, len(df), len(df.columns) - 1)
    if col_estatus:
        for cols in ([col_estatus] if isinstance(col_estatus, str) else col_estatus):
            j = list(df.columns).index(cols)
            rng = (1, j, max(len(df), 1), j)
            ws.conditional_format(*rng, {"type": "cell", "criteria": "==", "value": '"OK"', "format": f["ok"]})
            ws.conditional_format(*rng, {"type": "text", "criteria": "begins with", "value": "Probable", "format": f["pr"]})
            ws.conditional_format(*rng, {"type": "text", "criteria": "begins with", "value": "No aplica", "format": f["na"]})
            ws.conditional_format(*rng, {"type": "text", "criteria": "not containing", "value": "zzzz", "format": f["bad"]})
            # el orden importa: las reglas anteriores tienen prioridad sobre la roja
    return ws


def escribir_excel(path, D, bloques, extra):
    wb = __import__("xlsxwriter").Workbook(path, {"nan_inf_to_errors": True})
    f = _fmt(wb)
    tablero = wb.add_worksheet("Tablero")  # se llena al final
    # ---- hojas de datos
    hojas = {}
    vistos = {}
    for cod, rel, hoja, df, col, fuente in bloques:
        if hoja not in vistos:
            _hoja_df(wb, f, hoja, df, col_estatus=[c for c in df.columns if c.startswith("R") and "↔" in c])
            vistos[hoja] = df
        hojas[cod] = (hoja, df, col)
    _hoja_df(wb, f, "R4b RV sin factura", extra["r4_sin"])
    _hoja_df(wb, f, "R6b PPD sin complemento", extra["r6_ppd"])
    _hoja_df(wb, f, "R7b Complementos sin depósito", extra["r7_sin"])

    # ---- pendientes consolidados
    pend = []
    def add(cod, df, col, ref, cli, imp, det):
        d = df[df[col].map(categoria) == "Por revisar"]
        pend.append(pd.DataFrame({"Bloque": cod, "Referencia": d[ref].astype(str).values,
                                  "Cliente": d[cli].values if cli else "",
                                  "Importe": d[imp].values if imp else np.nan,
                                  "Estatus": d[col].values, "Detalle": d[det].astype(str).values if det else ""}))
    for cod in ("R1", "R2", "R3"):
        hoja, df, col = hojas[cod]
        add(cod, df, col, "Pedido", "Cliente (VL06O)", None, "Entrega(s)")
    hoja, df, col = hojas["R4"]; add("R4", df, col, "Factura SD", "Cliente (FBL5N)", "Importe RV (FBL5N)", "Doc. FI (RV)")
    hoja, df, col = hojas["R5"]; add("R5", df, col, "Doc. FI (RV)", "Cliente", "Importe RV", "Asignación")
    hoja, df, col = hojas["R6"]; add("R6", df, col, "Complemento", "Cliente", "Monto del pago", "UUID")
    hoja, df, col = hojas["R7"]; add("R7", df, col, "Doc. DZ", "Cliente (FBL5N)", "Importe depósito", "Facturas compensadas")
    pend = pd.concat(pend, ignore_index=True)
    _hoja_df(wb, f, "Pendientes", pend, col_estatus="Estatus")

    # ---- calidad de datos (M1)
    cal = calidad(D, hojas)
    ws = wb.add_worksheet("Calidad de datos")
    ws.set_column(0, 0, 46); ws.set_column(1, 1, 22); ws.set_column(2, 2, 90)
    ws.write(0, 0, "M1 · Integración y calidad de datos", f["t"])
    r = 2
    for tit, filas in cal:
        ws.write(r, 0, tit, f["h"]); ws.write(r, 1, "Valor", f["h"]); ws.write(r, 2, "Lectura", f["h"]); r += 1
        for a, b, c in filas:
            ws.write(r, 0, a, f["n"])
            if isinstance(b, (int, float, np.integer, np.floating)):
                ws.write_number(r, 1, float(b), f["int"] if float(b).is_integer() else f["m"])
            else:
                ws.write(r, 1, b, f["n"])
            ws.write(r, 2, c, f["nota"]); r += 1
        r += 1

    # ---- tablero con fórmulas
    ws = tablero
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 7); ws.set_column(1, 1, 38); ws.set_column(2, 8, 14); ws.set_column(9, 9, 30)
    ws.write(0, 0, "PROYECTO ESM · Trazabilidad Comercial – Fiscal – Contable", f["t"])
    ws.write(1, 0, "Del pedido al depósito: SAP, SAT y Banco. Cada bloque cuenta con COUNTIF sobre su hoja de detalle.", f["s"])
    hdr = ["Bloque", "Relación", "Total", "Conciliado (OK)", "Probable", "No aplica", "Por revisar", "% conciliado", "Fuente", "Hoja de detalle"]
    for j, h in enumerate(hdr):
        ws.write(3, j, h, f["h"])
    res = {}
    fila = 4
    for cod, rel, hoja, df, col, fuente in bloques:
        n = len(df)
        j = list(df.columns).index(col)
        cl = xl_col_to_name(j)
        rng = f"'{hoja}'!${cl}$2:${cl}${n + 1}"
        cats = df[col].map(categoria).value_counts()
        tot = n; ok = int(cats.get("OK", 0)); pr = int(cats.get("Probable", 0)); na = int(cats.get("No aplica", 0))
        rev = tot - ok - pr - na
        ws.write(fila, 0, cod, f["b"]); ws.write(fila, 1, rel, f["n"])
        ws.write_formula(fila, 2, f"=COUNTA({rng})", f["int"], tot)
        ws.write_formula(fila, 3, f'=COUNTIF({rng},"OK")', f["int"], ok)
        ws.write_formula(fila, 4, f'=COUNTIF({rng},"Probable*")', f["int"], pr)
        ws.write_formula(fila, 5, f'=COUNTIF({rng},"No aplica*")+COUNTIF({rng},"Cancelada en SD")+COUNTIF({rng},"Complemento cancelado")', f["int"], na)
        ws.write_formula(fila, 6, f"=C{fila + 1}-D{fila + 1}-E{fila + 1}-F{fila + 1}", f["int"], rev)
        ws.write_formula(fila, 7, f"=IF(C{fila + 1}-F{fila + 1}=0,0,D{fila + 1}/(C{fila + 1}-F{fila + 1}))", f["p"],
                         (ok / (tot - na)) if tot - na else 0)
        ws.write(fila, 8, fuente, f["n"]); ws.write(fila, 9, hoja, f["n"])
        res[cod] = {"rel": rel, "total": tot, "ok": ok, "probable": pr, "na": na, "revisar": rev,
                    "estatus": df[col].value_counts().to_dict(), "hoja": hoja, "fuente": fuente}
        fila += 1
    ws.conditional_format(4, 7, fila - 1, 7, {"type": "data_bar", "bar_color": "#63BE7B", "min_type": "num", "min_value": 0, "max_type": "num", "max_value": 1})
    ws.write(fila + 1, 0, "Probable = cruce por cliente + importe + fecha (sin llave directa). Por revisar = diferencia o pendiente a trabajar en la hoja 'Pendientes'.", f["s"])

    # detalle por estatus
    fila += 3
    ws.write(fila, 0, "Detalle por estatus", f["t"]); fila += 1
    for j, h in enumerate(["Bloque", "Estatus", "Registros"]):
        ws.write(fila, j, h, f["h"])
    fila += 1
    for cod, rel, hoja, df, col, fuente in bloques:
        n = len(df); j = list(df.columns).index(col); cl = xl_col_to_name(j)
        rng = f"'{hoja}'!${cl}$2:${cl}${n + 1}"
        for est, cnt in df[col].value_counts().items():
            ws.write(fila, 0, cod, f["b"]); ws.write(fila, 1, est, f["n"])
            ws.write_formula(fila, 2, f'=COUNTIF({rng},B{fila + 1})', f["int"], int(cnt)); fila += 1
    ws.activate(); ws.set_first_sheet()
    wb.close()
    res["_calidad"] = cal
    return res


def calidad(D, hojas):
    v = D["vbfa"]
    m, n = D["_m"], D["_n"]
    out = []
    arch = [(k, val, "") for k, val in D["_info"].items()]
    out.append(("Archivos cargados", arch))
    filas = []
    filas.append(("VBFA: documentos de pedido (filas)", len(v), "Un solo export con pedido→entrega (J), salida (R), factura (M) y cancelación (N)."))
    filas.append(("VBFA: periodo de creación", f"{v.creado.min()[:10]} a {v.creado.max()[:10]}", ""))
    filas.append(("Facturas M (documentos únicos)", m["sub"].nunique(), ""))
    filas.append(("Documentos de cancelación N (únicos)", n["sub"].nunique(), "Cancelan facturas M y normalmente se refacturan (caso 91091683 → N 91096995 → 91097003)."))
    filas.append(("Líneas de factura canceladas detectadas", int(m.cancelada.sum()), "Emparejadas con la N más cercana por posición (emparejamiento LIFO)."))
    amb = int(((m.groupby(["ped", "pos"]).cancelada.transform("sum") > 0) & (m.groupby(["ped", "pos"])["sub"].transform("nunique") > 2)).sum())
    filas.append(("Líneas con más de 2 facturas y cancelación", amb, "Emparejamiento menos seguro: revisar manualmente en VF03."))
    out.append(("VBFA (SE16N)", filas))
    f2 = []
    if D.get("vf05") is not None and len(D["vf05"]):
        vf = D["vf05"]
        c = vf.merge(m[["sub", "pos_sub", "valor"]], left_on=["factura", "pos"], right_on=["sub", "pos_sub"], how="left")
        ok = (abs(c.neto - c.valor) < 0.01).mean()
        f2.append(("Líneas VF05 que coinciden con VBFA (neto)", round(float(ok) * 100, 2), "El 'Valor referenciado' del VBFA es el neto de la factura SD."))
        f2.append(("Pagadores en VF05", int(vf.pagador.nunique()), "VF05 viene de un solo pagador: no sirve para validar todas las facturas."))
    out.append(("VF05", f2))
    f3 = []
    if D.get("sdo1") is not None:
        s = D["sdo1"]
        col = "Documento" if "Documento" in s.columns else s.columns[0]
        ov = len(set(s[col].astype(str).str.strip()) & set(v.ped))
        f3.append(("Pedidos SDO1 que aparecen en VBFA", ov, "SDO1 cubre pedidos de oct–nov; VBFA/MB51/VL06O son de nov–dic. Si es 0, hay que re-exportar SDO1 al mismo periodo." if ov == 0 else ""))
    f3.append(("MB51: fecha de corte (última contabilización)", str(D["_corte_mb51"])[:10], "Las entregas que no están en VL06O ni en MB51 se marcan 'No aplica': el reporte parece filtrado (mismas 21,391 entregas en ambos)."))
    f3.append(("MB51 601 sin entrega en VBFA", len(D["_mb_huerfanos"]), "Movimientos de salida cuya entrega no está en el VBFA cargado."))
    out.append(("Cobertura de periodos", f3))
    rv = D["_rv"]; sin = D["_rv_sin"]
    f4 = [("RV en FBL5N", len(rv), ""),
          ("RV sin número de factura", int(rv.fac.isna().sum()), "Probables anticipos de clientes (contrapartida 210300011)."),
          ("RV cuya factura no aparece en VBFA", int((sin["Motivo"] == "Factura RV no aparece en VBFA").sum()), "Facturas anteriores al periodo del VBFA.")]
    out.append(("FBL5N", f4))
    cb = D["_cuadre_banco"]
    f5 = [("Depósitos DZ en la cuenta", cb["n_dz"], ""),
          ("Suma DZ (cargos)", round(cb["dz"], 2), ""),
          ("Suma SA (abonos a la cuenta puente)", round(-cb["sa"], 2), ""),
          ("Diferencia DZ − SA", round(cb["dz"] + cb["sa"], 2), "Si no es cero, hay partidas del auxiliar sin su contrapartida bancaria."),
          ("Estado de cuenta Banorte", "Pendiente", "El archivo cargado es el auxiliar contable de SAP, no el estado de cuenta del banco.")]
    out.append(("Banco 110206701", f5))
    f6 = [("XML de complementos de pago (DoctoRelacionado)", "Pendiente", "Los reportes del SAT cargados solo traen el monto del pago, no el UUID de las facturas que paga."),
          ("UUID guardado en SAP (VBRK / tabla de timbrado)", "Pendiente", "Con él, R5 pasa de 'Probable' a exacto.")]
    out.append(("Pendientes de información", f6))
    return out


def escribir_html(path, D, bloques, res):
    ids = ["R1", "R2", "R3", "R4", "R5", "R6", "R7"]
    iconos = {"R1": "🛒→🚚", "R2": "🚚→📦", "R3": "📦→🧾", "R4": "🧾→📒", "R5": "🧾→CFDI", "R6": "CFDI→💳", "R7": "💳→🏦"}
    tarj = []
    for c in ids:
        r = res[c]
        t = max(r["total"] - r["na"], 1)
        po, pp, pr = r["ok"] / t * 100, r["probable"] / t * 100, r["revisar"] / t * 100
        est = "".join(f"<tr><td>{html.escape(str(k))}</td><td class='n'>{v:,}</td></tr>" for k, v in sorted(r["estatus"].items(), key=lambda x: -x[1])[:8])
        tarj.append(f"""
<section class="card"><div class="ic">{iconos[c]}</div>
<h3><span class="tag">{c}</span> {html.escape(r['rel'])}</h3>
<div class="big">{po:.1f}% <small>conciliado</small></div>
<div class="bar"><i class="g" style="width:{po:.2f}%"></i><i class="y" style="width:{pp:.2f}%"></i><i class="r" style="width:{pr:.2f}%"></i></div>
<div class="kpis"><span><b>{r['total']:,}</b>registros</span><span class="gg"><b>{r['ok']:,}</b>OK</span><span class="yy"><b>{r['probable']:,}</b>probable</span><span class="rr"><b>{r['revisar']:,}</b>por revisar</span></div>
<table>{est}</table><div class="src">{html.escape(r['fuente'])} · hoja «{html.escape(r['hoja'])}»</div></section>""")
    cal = []
    for tit, filas in res["_calidad"][1:]:
        for a, b, c in filas:
            if c:
                cal.append(f"<li><b>{html.escape(str(a))}:</b> {html.escape(str(b))} — {html.escape(c)}</li>")
    doc = f"""<!doctype html><html lang="es"><head><meta charset="utf-8"><title>Tablero ESM</title>
<meta name="viewport" content="width=device-width,initial-scale=1"><style>
:root{{--bg:#0b1630;--card:#12254a;--tx:#e8eefc;--mut:#8fa3cc;--g:#2ecc71;--y:#f1c40f;--r:#e74c3c;--b:#3aa0ff}}
*{{box-sizing:border-box}}body{{margin:0;background:radial-gradient(circle at 20% 0,#14305f,#0b1630 60%);color:var(--tx);font-family:Arial,sans-serif;padding:24px}}
h1{{margin:0;font-size:30px}}h1 span{{color:var(--b)}}.sub{{color:var(--mut);margin:4px 0 22px}}
.grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(330px,1fr));gap:16px}}
.card{{background:var(--card);border:1px solid #28457f;border-radius:14px;padding:16px;position:relative}}
.ic{{position:absolute;right:14px;top:12px;font-size:20px}}.tag{{background:var(--b);color:#04162e;border-radius:6px;padding:2px 7px;font-size:13px}}
h3{{margin:0 0 8px;font-size:16px}}.big{{font-size:34px;font-weight:bold}}.big small{{font-size:13px;color:var(--mut);font-weight:normal}}
.bar{{display:flex;height:10px;background:#0b1630;border-radius:6px;overflow:hidden;margin:8px 0 10px}}.bar i{{display:block}}
.g{{background:var(--g)}}.y{{background:var(--y)}}.r{{background:var(--r)}}
.kpis{{display:flex;gap:14px;font-size:12px;color:var(--mut);margin-bottom:8px}}.kpis b{{display:block;font-size:16px;color:var(--tx)}}
.gg b{{color:var(--g)}}.yy b{{color:var(--y)}}.rr b{{color:var(--r)}}
table{{width:100%;border-collapse:collapse;font-size:12px}}td{{padding:3px 0;border-top:1px solid #213a6b}}td.n{{text-align:right;font-weight:bold}}
.src{{margin-top:8px;font-size:11px;color:var(--mut)}}.note{{margin-top:22px;background:#2a1d1d;border:1px solid #7a2b2b;border-radius:12px;padding:14px 18px}}
.note h2{{margin:0 0 8px;font-size:16px;color:#ff9b9b}}li{{margin:6px 0;font-size:13px}}
</style></head><body>
<h1>PROYECTO <span>ESM</span> · Trazabilidad Comercial – Fiscal – Contable</h1>
<div class="sub">Del pedido al depósito: SAP, SAT y Banco · detalle y pendientes en Resultado_Trazabilidad_ESM.xlsx</div>
<div class="grid">{''.join(tarj)}</div>
<div class="note"><h2>Lo que limita la conciliación hoy</h2><ul>{''.join(cal)}</ul></div>
</body></html>"""
    open(path, "w", encoding="utf-8").write(doc)
