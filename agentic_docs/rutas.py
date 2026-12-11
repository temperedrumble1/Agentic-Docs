"""Rutas de los binarios y recursos.

Orden de búsqueda de cada binario:
  1. Variable de entorno (AGENTIC_DOCS_PANDOC, AGENTIC_DOCS_TYPST, AGENTIC_DOCS_CROSSREF).
  2. Carpeta indicada en AGENTIC_DOCS_BIN (por defecto Agentic-Docs\bin).
  3. El PATH del sistema.
"""
import os
import shutil
from pathlib import Path

AQUI = Path(__file__).resolve().parent
RAIZ = AQUI.parent
BIN = Path(os.environ.get("AGENTIC_DOCS_BIN", RAIZ / "bin"))


def _buscar(nombre, variable):
    propia = os.environ.get(variable)
    if propia:
        return Path(propia)
    local = BIN / nombre
    if local.is_file():
        return local
    p = shutil.which(nombre)
    return Path(p) if p else local        # si no existe, el error nombra la ruta esperada


PANDOC = _buscar("pandoc.exe", "AGENTIC_DOCS_PANDOC")
TYPST = _buscar("typst.exe", "AGENTIC_DOCS_TYPST")
CROSSREF = _buscar("pandoc-crossref.exe", "AGENTIC_DOCS_CROSSREF")
PAQUETES = AQUI / "ext" / "ilm_dl"      # copia local de ilm 3.0.0 (plantilla Typst, MIT-0)
FUENTES = AQUI / "fonts"                # STIX Two Math (OFL)
LUA = AQUI / "plano.lua"
