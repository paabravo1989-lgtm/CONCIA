import pytest, esm_centro as c

def test_validacion_exige_motivo_y_solo_agrega(tmp_path, monkeypatch):
    monkeypatch.setattr(c, "BASE", tmp_path)
    (tmp_path / "data/2026-12").mkdir(parents=True)
    v = dict(period="2026-12", etapa="R4", case_id="x", decision="RECHAZADO", usuario="u", motivo="m")
    c.validar(c.Validacion(**v)); c.validar(c.Validacion(**v))
    assert len(c.leer("2026-12")) == 2
    with pytest.raises(Exception):
        c.validar(c.Validacion(**{**v, "motivo": " "}))
