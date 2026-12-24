import os, sys
sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))
import pandas as pd
from esm_r5_secuencia import cruzar_r5

OFF = 91069000

def _sap(filas):
    return pd.DataFrame([{"Doc.facturación": str(i), "Fecha factura": f, "Pagador": p, "Valor neto": str(round(t / 1.16, 2)),
                          "Importe del impuesto": str(round(t - round(t / 1.16, 2), 2)), "Anulada": a} for i, f, p, t, a in filas])

def _cfdi(filas):
    return pd.DataFrame([{"UUID": f"U{k}", "Serie": "SBI", "Folio": str(fol), "RFC Receptor": rfc, "Nombre Receptor": "X",
                          "Fecha Emision": f, "SubTotal": "0", "IVA 16 Importe": "0", "Total": str(t),
                          "Estado SAT": est, "TipoComprobante": "I - Ingreso"} for k, (fol, rfc, f, t, est) in enumerate(filas)])

def _base(n=4):
    rfcs = ["AAA010101AB1", "BBB020202BB2", "CCC030303CC3", "DDD040404DD4"]
    sap = [(OFF + 100 + k, "2026-11-28", rfcs[k][:9] + "XX", 1000.0 + k * 10, None) for k in range(n)]
    cf = [(100 + k, rfcs[k], "2026-11-28", 1000.0 + k * 10, "Vigente") for k in range(n)]
    return sap, cf

def _estado(res, inv):
    return res[1].set_index("Doc.facturación").loc[inv, "Estado R5"]

def test_secuencia_rfc_fecha_total_es_probable_y_nunca_ok():
    sap, cf = _base()
    r = cruzar_r5(_cfdi(cf), _sap(sap))
    assert all(_estado(r, OFF + 100 + k).startswith("Probable · secuencia") for k in range(4))
    assert not r[1]["Estado R5"].str.startswith("OK").any() and r[2]["confirmados"] == 0

def test_cfdi_emitido_antes_de_la_factura_sigue_cruzando():
    sap, cf = _base(); cf = [(a, b, "2026-11-22", d, e) for a, b, c, d, e in cf]
    r = cruzar_r5(_cfdi(cf), _sap(sap)); assert _estado(r, OFF + 100).startswith("Probable")

def test_total_distinto_no_es_probable():
    sap, cf = _base(); cf[3] = (103, cf[3][1], "2026-11-28", 5000.0, "Vigente")
    r = cruzar_r5(_cfdi(cf), _sap(sap)); assert not _estado(r, OFF + 103).startswith("Probable")

def test_redondeo_de_centavos_se_acepta():
    sap, cf = _base(); cf[0] = (100, cf[0][1], "2026-11-28", 1000.04, "Vigente")
    r = cruzar_r5(_cfdi(cf), _sap(sap)); assert _estado(r, OFF + 100).startswith("Probable")

def test_cfdi_cancelado_es_no_aplica_y_no_cruza():
    sap, cf = _base(); cf[3] = cf[3][:4] + ("Cancelado",)
    r = cruzar_r5(_cfdi(cf), _sap(sap))
    assert not _estado(r, OFF + 103).startswith("Probable")
    assert r[0].set_index("UUID CFDI").loc["U3", "Estado R5"].startswith("No aplica · CFDI cancelado")

def test_cfdi_fuera_del_periodo_es_no_aplica():
    sap, cf = _base(); cf.append((500, "ZZZ990101ZZ9", "2026-10-01", 77.0, "Vigente"))
    r = cruzar_r5(_cfdi(cf), _sap(sap)); assert r[0].set_index("UUID CFDI").loc["U4", "Estado R5"].startswith("No aplica · fuera")

def test_factura_anulada_no_se_cruza():
    sap, cf = _base(); sap[0] = sap[0][:4] + ("X",)
    r = cruzar_r5(_cfdi(cf), _sap(sap)); assert _estado(r, OFF + 100).startswith("No aplica · factura anulada")

def test_un_cfdi_no_se_asigna_a_dos_probables():
    sap, cf = _base(); sap.append((OFF + 150, "2026-11-28", sap[0][2], sap[0][3], None))
    r = cruzar_r5(_cfdi(cf), _sap(sap)); pr = r[1][r[1]["Estado R5"].str.startswith("Probable")]
    assert not pr["UUID candidato"].duplicated().any()

def test_suma_de_estados_igual_al_universo():
    sap, cf = _base(); r = cruzar_r5(_cfdi(cf), _sap(sap))
    assert len(r[1]) == len(sap) and len(r[0]) == len(cf)
