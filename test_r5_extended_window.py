import pandas as pd
from esm_r5_secuencia import cruzar_r5

def test_invoice_17_days_before_cfd_is_found_as_probable():
    sap = pd.DataFrame([{
        "Doc.facturación": "91088391", "Fecha factura": "2026-11-20",
        "Valor neto": "58083.14", "Importe del impuesto": "9099.79",
        "Pagador": "TCA130426", "Moneda del documento": "MXN", "Anulada": ""
    }])
    cfdi = pd.DataFrame([{
        "UUID": "9C767C41-CB1B-450C-849F-206ADDB11E94", "Serie": "SBI", "Folio": "24196",
        "Fecha Emision": "2026-11-03", "RFC Receptor": "TCA130426KB8",
        "Total": "67182.91", "Moneda": "MXN", "TipoComprobante": "I - Ingreso", "Estado SAT": "Vigente"
    }])
    _, sap_out, metrics = cruzar_r5(cfdi, sap)
    row = sap_out.iloc[0]
    assert row["UUID candidato"] == "9C767C41-CB1B-450C-849F-206ADDB11E94"
    assert row["Estado R5"].startswith("Probable")
    assert metrics["confirmados"] == 0
