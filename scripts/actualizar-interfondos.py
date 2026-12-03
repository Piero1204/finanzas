"""Descarga el historial público de IF Acciones FMIV, en soles."""
import json
import math
import sys
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.request import urlopen
from zoneinfo import ZoneInfo


API = "https://api.interfondos.com.pe/api/mutual-fund/page"


def consultar(ruta):
    with urlopen(f"{API}/{ruta}", timeout=20) as respuesta:
        datos = json.load(respuesta)
    if datos["hasError"]:
        raise ValueError("Interfondos no devolvió datos")
    return datos["result"]


def fecha_iso(fecha):
    return datetime.strptime(fecha, "%d/%m/%Y").date().isoformat()


def main(destino):
    fondo = next(
        x for x in consultar("quote-value")
        if x["fondoNombre"] == "IF Acciones FMIV" and x["serie"] == "-"
    )
    ultima = fecha_iso(fondo["fechaActual"])
    hoy = datetime.now(ZoneInfo("America/Lima")).date()
    if date.fromisoformat(ultima) > hoy:
        raise ValueError("Interfondos publicó una fecha inválida")
    inicio = hoy - timedelta(days=5 * 366)
    historial = consultar(f"get-result-historic-calculator/10/-/{inicio}/{ultima}")
    if historial["fundName"] != "IF Acciones FMIV":
        raise ValueError("Interfondos devolvió el historial de otro fondo")

    serie = dict(
        (fecha_iso(fecha), float(valor))
        for fecha, valor in zip(historial["dates"], historial["values"], strict=True)
        if valor is not None
    )
    serie[ultima] = float(fondo["valorCuotaActual"])
    if len(serie) < 2 or max(serie) != ultima or any(
        not math.isfinite(x) or x <= 0 for x in serie.values()
    ):
        raise ValueError("Interfondos devolvió una serie inválida")
    salida = {"moneda": "PEN", "puntos": sorted(serie.items())}
    destino.write_text(json.dumps(salida, separators=(",", ":"), allow_nan=False) + "\n")


if __name__ == "__main__":
    main(Path(sys.argv[1]))
