import zipfile
import esm_resumen as r

def test_xml_relaciona_por_uuid(tmp_path):
    x = ('<C TipoDeComprobante="P"><Pago Monto="10"><DoctoRelacionado IdDocumento="aa" ImpPagado="10"/></Pago>'
         '<TimbreFiscalDigital UUID="bb"/></C>')
    with zipfile.ZipFile(tmp_path / "x.zip", "w") as z:
        z.writestr("1.xml", x); z.writestr("copia.xml", x)
    rel, err = r.leer_xml_zip(tmp_path / "x.zip")
    assert len(rel) == 1 and err == 0
    assert r.relacionar(rel, {"AA": "Vigente"}, {"BB": "Vigente"})["Estado R6"][0].startswith("OK")
    assert r.relacionar(rel, {}, {"BB": "Vigente"})["Estado R6"][0].startswith("Fuera")
