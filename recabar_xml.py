"""Junta en un ZIP los XML de complementos listados en el reporte de pagos."""
import sys, zipfile
from pathlib import Path
import pandas as pd

BASE = Path(sys.argv[1] if len(sys.argv) > 1 else r"C:\AdminXML\BovedaCFDi\ESM110510CA2\Emitidas")
AQUI = Path(__file__).parent
d = pd.read_excel(AQUI / "data/2026-12/input/ESM_Pago.xlsx", dtype=str).fillna("")
d = d[d["UUID"].str.len() > 30]
indice, faltan, n = None, [], 0
with zipfile.ZipFile(AQUI / "XML_complementos.zip", "w", zipfile.ZIP_DEFLATED) as z:
    for _, r in d.iterrows():
        u, p = r["UUID"].upper(), Path(r.get("Archivo XML", ""))
        if not p.is_file():
            if indice is None:
                indice = {f.name[:36].upper(): f for f in BASE.rglob("*.xml")}
            p = indice.get(u)
        if p:
            z.write(p, u + ".xml")
            n += 1
        else:
            faltan.append(u)
(AQUI / "XML_faltantes.txt").write_text("\n".join(faltan), encoding="utf-8")
print(f"XML reunidos: {n} de {len(d)}. Faltantes: {len(faltan)} (ver XML_faltantes.txt)")
