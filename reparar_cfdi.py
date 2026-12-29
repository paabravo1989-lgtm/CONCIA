"""Restaura el reporte CFDI con conceptos desde el original archivado."""
import shutil, sys
from datetime import datetime
from pathlib import Path
import openpyxl

periodo = sys.argv[1] if len(sys.argv) > 1 else input("Periodo (AAAA-MM): ").strip()
inp = Path(__file__).parent / "data" / periodo / "input"


def con_conceptos(p):
    wb = openpyxl.load_workbook(p, read_only=True)
    ok = "Conceptos" in wb.sheetnames
    wb.close()
    return ok


buenos = [p for p in sorted((inp / "_archived" / "CFDI").glob("*")) if p.suffix.lower() == ".xlsx" and con_conceptos(p)]
if not buenos:
    sys.exit("No hay un original con hoja Conceptos: vuelve a cargar el reporte FacturasConceptos.")
actual = inp / "ESM_FacturasConceptos.xlsx"
if actual.exists():
    shutil.copy2(actual, inp / "_archived" / f"CFDI_antes_de_reparar_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
shutil.copy2(buenos[-1], actual)
print("Restaurado:", buenos[-1].name)
