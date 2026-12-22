"""
Mantiene al día el CSV público que lee el botón «Buscar novedades» del HTML.

Uso:
    python publicar_csv.py contratos.csv              # descarga lo nuevo del portal y lo añade
    python publicar_csv.py contratos.csv otro.csv     # añade los contratos de otro CSV, sin descargar

Solo guarda las columnas que usa el HTML: ni NIF ni direcciones.
"""

from __future__ import annotations

import csv
import logging
import re
import sys
from datetime import date, timedelta
from pathlib import Path

import exportar_csv as ex

COLUMNAS = [
    "Expediente", "Objeto del contrato", "Descripción", "Fecha adjudicación", "Fecha publicación",
    "Adjudicatario", "Importe adjudicación CON IVA (€)", "Tipo de contrato", "Enlace",
]
MARGEN = timedelta(days=30)   # se repasan los últimos días por si algo falló o se corrigió
DOCUMENTO = re.compile(r"(?<![A-Z0-9])(?:[XYZ][ -]?\d{7}|\d{2}\.?\d{3}\.?\d{3})[ -]?[A-Z](?![A-Z0-9])", re.I)   # DNI o NIE
log = logging.getLogger(__name__)


def leer(ruta: Path) -> list[dict]:
    with ruta.open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f, delimiter=";"))


def reducir(fila: dict) -> dict:
    r = {c: fila.get(c) or "" for c in COLUMNAS}
    for c in ("Objeto del contrato", "Descripción", "Adjudicatario"):
        r[c] = DOCUMENTO.sub("[documento oculto]", r[c])
    return r


def unir(actuales: list[dict], nuevas: list[dict]) -> list[dict]:
    """Un contrato por expediente. Lo nuevo corrige lo anterior, pero un dato vacío nunca borra uno que ya estaba."""
    por_exp = {f["Expediente"]: reducir(f) for f in actuales}
    for f in map(reducir, nuevas):
        if f["Expediente"]:
            previo = por_exp.setdefault(f["Expediente"], f)
            previo.update({c: v for c, v in f.items() if v})
    return sorted(por_exp.values(), key=lambda f: (f["Fecha adjudicación"], f["Expediente"]))


def desde(filas: list[dict]) -> date:
    """Día desde el que pedir contratos: la última publicación conocida menos un margen."""
    fechas = [d for f in filas for d in re.findall(r"\d{4}-\d\d-\d\d", f["Fecha publicación"])]
    if not fechas:
        sys.exit("El CSV de partida no tiene contratos con fecha de publicación.")
    return min(date.fromisoformat(max(fechas)), date.today()) - MARGEN


def escribir(filas: list[dict], ruta: Path) -> None:
    with ruta.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, COLUMNAS, delimiter=";", lineterminator="\n")
        w.writeheader()
        w.writerows(filas)


def main(args: list[str]) -> int:
    if len(args) not in (1, 2):
        sys.exit(__doc__)
    destino = Path(args[0])
    actuales = leer(destino) if destino.exists() else []
    completo = True
    if len(args) == 2:
        nuevas = leer(Path(args[1]))
    else:
        dia = desde(actuales)
        ex.OUTPUT_DIR.mkdir(exist_ok=True)
        completo = ex.exportar_desde(f"{dia:%d-%m-%Y}")
        ruta = ex.OUTPUT_DIR / f"contratos_detalle_desde_{dia:%Y-%m-%d}.csv"
        nuevas = leer(ruta) if ruta.exists() else []
    filas = unir(actuales, nuevas)
    escribir(filas, destino)
    log.info(f"{destino}: {len(filas)} contratos ({len(filas) - len(actuales)} nuevos).")
    if not completo:
        log.warning("Algunas fichas no se pudieron leer: se reintentarán en la próxima ejecución.")
    return 0


if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
    sys.exit(main(sys.argv[1:]))
