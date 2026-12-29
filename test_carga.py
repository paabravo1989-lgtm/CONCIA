from io import BytesIO
import pandas as pd
import esm_carga as c

def libro(filas):
    b = BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as w:
        for h in ("Facturas", "Conceptos"):
            pd.DataFrame([["Titulo", None], ["UUID", "Estado"], *filas]).to_excel(w, sheet_name=h, header=False, index=False)
    return b.getvalue()

def test_nuevo_sustituye_por_documento_y_conserva_hojas(tmp_path):
    p = tmp_path / "x.xlsx"
    p.write_bytes(libro([["a", "Vigente"], ["b", "Vigente"]]))
    tmp, nuevos, total = c.consolidar(p, libro([["a", "Cancelado"], ["z", "Vigente"]]), "CFDI")
    assert (nuevos, total) == (1, 3)
    d = pd.read_excel(tmp, sheet_name="Conceptos", header=1)
    assert dict(zip(d.UUID, d.Estado)) == {"a": "Cancelado", "b": "Vigente", "z": "Vigente"}

def test_fbl5n_sin_columna_usa_asignacion_solo_en_rv(tmp_path):
    p, q = tmp_path / "f.xlsx", tmp_path / "g.xlsx"
    pd.DataFrame({"Clase de documento": ["RV", "DZ"], "Asignación": ["0091093581", "0091093581"]}).to_excel(p, index=False)
    ruta, derivada = c.fbl5n_con_factura(p, q)
    d = pd.read_excel(ruta, dtype=str)
    assert derivada and d["Doc.facturación"].fillna("").tolist() == ["91093581", ""]

def test_fbl5n_cortes_con_distinto_diseno_no_duplican():
    base = {"Nº documento": ["1"], "Clase de documento": ["RV"], "Importe en moneda local": [10]}
    a = pd.DataFrame({**base, "Referencia": ["LRV-1"]})
    b = pd.DataFrame({**base, "Referencia": [""], "Nombre del usuario": ["X"]})
    u = c.unir_fbl5n(a, b)
    assert len(u) == 1 and u["Referencia"][0] == "LRV-1" and u["Nombre del usuario"][0] == "X"
