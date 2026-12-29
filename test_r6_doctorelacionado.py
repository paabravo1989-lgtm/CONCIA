import io, zipfile
from openpyxl import Workbook
from esm_resumen import leer_xml_zip

def test_zip_with_doctorelacionado_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = "Documentos relacionados"
    ws.append(["UUID", "FechaPago", "Monto", "NumOperacion", "IdDocumento",
               "NumParcialidad", "ImpPagado", "ImpSaldoInsoluto", "MonedaDR"])
    ws.append(["ABC-UUID", "2026-11-20", "67182.91", "OP1", "DEF-UUID", "1", "67182.91", "0", "MXN"])
    xlsx = io.BytesIO()
    wb.save(xlsx)
    zipped = io.BytesIO()
    with zipfile.ZipFile(zipped, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("DocumentosRelacionados.xlsx", xlsx.getvalue())
    from pathlib import Path
    p = Path("doctorelacionado_test.zip")
    p.write_bytes(zipped.getvalue())
    try:
        rel, errors = leer_xml_zip(p)
        assert errors == 0
        assert len(rel) == 1
        assert rel.iloc[0]["UUID complemento"] == "ABC-UUID"
        assert rel.iloc[0]["UUID factura"] == "DEF-UUID"
    finally:
        p.unlink(missing_ok=True)
