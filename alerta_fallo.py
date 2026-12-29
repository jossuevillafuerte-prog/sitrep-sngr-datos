"""Si un paso de la extracción se cae, deja la alerta para Power Automate y no toca el Excel publicado. Solo usa la biblioteca estándar."""
import hashlib
import json
from pathlib import Path

alertas = ["La extracción de GitHub se detuvo antes de terminar: revisar la pestaña Actions del repositorio"]
ident = hashlib.sha256("\n".join(alertas).encode("utf-8")).hexdigest()[:16]
Path("datos/alerta_nube.json").write_text(json.dumps({"origen": "GitHub", "alerta_id": ident, "alertas": alertas}, ensure_ascii=False, indent=2) + "\n",
                                          encoding="utf-8", newline="\n")
