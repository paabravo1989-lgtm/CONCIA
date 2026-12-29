"""Reconstruye el FBL5N de un periodo desde los originales archivados, sin duplicar partidas."""
import shutil, sys
from datetime import datetime
from pathlib import Path
import pandas as pd
from esm_carga import unir_fbl5n

periodo = sys.argv[1] if len(sys.argv) > 1 else input("Periodo (AAAA-MM): ").strip()
inp = Path(__file__).parent / "data" / periodo / "input"
originales = sorted(p for p in (inp / "_archived" / "FBL5N").glob("*") if p.suffix.lower() in (".xlsx", ".xlsm"))
if not originales:
    sys.exit("No hay originales de FBL5N archivados en ese periodo.")
junto = pd.read_excel(originales[0], dtype=object)
for f in originales:
    junto = unir_fbl5n(junto, pd.read_excel(f, dtype=object))
actual = inp / "fbl5n_contra_partida_y_socio_de_negocio_y_nombre.XLSX"
if actual.exists():
    shutil.copy2(actual, inp / "_archived" / f"FBL5N_antes_de_reparar_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
junto.to_excel(actual, index=False)
print(f"Listo: {len(originales)} originales, {len(junto)} partidas. Reprocesa R4, R5 y R7.")
