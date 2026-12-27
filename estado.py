"""Escribe datos/estado.json: resumen del Excel para saber, sin abrirlo, si cambió y si sus sumas cuadran."""
import hashlib
import json
from pathlib import Path

import procesar_sitrep as p

excel = p.EXCEL_DEFECTO
datos = p.leer_excel(excel)
numeros = sorted(r["SitRep"] for r in datos["SitRep_Cabecera"])
ultimo = numeros[-1]
avisos = p.comprobar({h: [r for r in filas if r["SitRep"] == ultimo] for h, filas in datos.items()})
contenido = excel.read_bytes()
estado = {
    "ultimo_sitrep": ultimo,
    "corte": next(r["Corte"] for r in datos["SitRep_Cabecera"] if r["SitRep"] == ultimo).isoformat(),
    "total_sitrep": len(numeros),
    "faltan": [n for n in range(numeros[0], ultimo) if n not in numeros],
    "cuadra": not avisos,
    "avisos": avisos,
    "excel_bytes": len(contenido),
    "excel_sha256": hashlib.sha256(contenido).hexdigest(),
}
Path("datos/estado.json").write_text(json.dumps(estado, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")
print(json.dumps(estado, ensure_ascii=False))
