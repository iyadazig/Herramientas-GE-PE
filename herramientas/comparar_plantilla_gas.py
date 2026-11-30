# -*- coding: utf-8 -*-
"""
COMPARAR UN ESTUDIO DE LA PLANTILLA EXCEL DE GAS CON LA APP
==========================================================
Lee un estudio hecho con Plantilla_Estudio_Gas_Multipunto (v8, guardado por Excel: con los
valores calculados) con `importar_plantilla.leer_estudio` y `leer_parametros` de
..\\Plantilla_estudios_gas, lo calcula con el motor de la app (analisis_gas.motor) y con el modelo
completo (analisis_gas.modelo: regulados y curva congelados como en un análisis) y compara los
importes con la hoja «Cálculo»: contrato actual por suministro y en total, y coste de cada
oferta por año (P-R), contrato actual en sus mismas fechas (AI-AK) y por suministro.

Uso (solo en local: esos Excel tienen datos de clientes y no van a git):
    python -m herramientas.comparar_plantilla_gas ESTUDIO.xlsx [--plantilla CARPETA]
Devuelve 0 si todo cuadra al céntimo.
"""

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from openpyxl import load_workbook  # noqa: E402

from analisis_gas import modelo as mo  # noqa: E402
from analisis_gas import motor  # noqa: E402

PLANTILLA = Path(__file__).resolve().parents[2] / "Plantilla_estudios_gas"
TOLERANCIA = 0.011                     # € (un céntimo y el redondeo)


def _importador(carpeta: Path):
    sys.path.insert(0, str(carpeta))
    try:
        import importar_plantilla
        import motor_gas
    finally:
        sys.path.remove(str(carpeta))
    return importar_plantilla, motor_gas


def leer(ruta: Path, carpeta: Path = PLANTILLA) -> tuple:
    """(estudio de la plantilla en objetos de la app, parámetros, curva, huecos de las ofertas)."""
    imp, original = _importador(carpeta)
    d = imp.leer_estudio(ruta)
    par = imp.leer_parametros(ruta)
    datos = original.a_dict(d["suministros"], d["ofertas"], d["fecha_inicio"],
                            d["incluir_alquiler"])
    sums, ofs, inicio, alquiler = motor.de_dict(datos)
    return sums, ofs, inicio, alquiler, par, d["curva"], d["huecos_ofertas"]


def estudio_app(sums, ofs, inicio, alquiler, par, curva) -> mo.EstudioGas:
    """El mismo estudio como un análisis de la app (regulados y curva congelados)."""
    regulados = {k: v for k, v in par.items() if k != "_anios"}
    meses = [{"anio": a, "mes": m, "precio": p, "contrato": "Plantilla", "aviso": ""}
             for (a, m), p in sorted(curva.items())]
    return mo.EstudioGas(cliente="(plantilla)", fecha_inicio=inicio, incluir_alquiler=alquiler,
                         suministros=sums,
                         ofertas=[mo.oferta_de_dict(mo.oferta_a_dict(mo.OfertaGas(
                             **{k: getattr(o, k) for k in o.__dataclass_fields__})))
                             for o in ofs],
                         regulados=regulados, mercado={"meses": meses})


def comparar(ruta, carpeta: Path = PLANTILLA, salida=print) -> int:
    """Nº de importes que no cuadran (0 = todo cuadra)."""
    sums, ofs, inicio, alquiler, par, curva, huecos = leer(Path(ruta), carpeta)
    res_motor = motor.estudio(sums, ofs, par, curva, inicio, alquiler)
    res_app = mo.calcular(estudio_app(sums, ofs, inicio, alquiler, par, curva))
    K = load_workbook(ruta, data_only=True)["Cálculo"]
    mal = 0

    def cmp(etq, excel, *valores):
        nonlocal mal
        excel = excel or 0.0
        ok = all(abs(excel - v) <= TOLERANCIA for v in valores)
        mal += not ok
        salida(f"{'OK ' if ok else 'MAL'} {etq:44s} excel {excel:14,.2f}  app "
               + "  ".join(f"{v:14,.2f}" for v in valores))

    for i, s in enumerate(sums):
        cmp(f"Actual {s.nombre}", K[f"AD{8 + i}"].value, res_motor["actual"]["puntos"][s.nombre]["total"],
            res_app["actual"]["puntos"][s.nombre]["total"])
    cmp("Actual total", K["AD16"].value, res_motor["actual"]["total"], res_app["actual"]["total"])
    por_motor = {r["n"]: r for r in res_motor["ofertas"]}
    por_app = {id(r["objeto"]): r for r in res_app["ofertas"]}
    objetos = {i: next(r["objeto"] for r in res_app["ofertas"] if r["n"] == i)
               for i in range(len(res_app["ofertas"]))}
    for k, (hueco, o) in enumerate(zip(huecos, ofs)):
        rm, ra = por_motor[k], por_app[id(objetos[k])]
        for y, c in enumerate("PQR"):
            cmp(f"{o.nombre} año {y + 1}", K[f"{c}{100 + hueco}"].value,
                rm["costes_anuales"][y], ra["costes_anuales"][y])
        for y, c in enumerate(("AI", "AJ", "AK")):
            cmp(f"{o.nombre} actual mismas fechas año {y + 1}", K[f"{c}{100 + hueco}"].value,
                rm["actual_mismo_periodo_anios"][y], ra["actual_mismo_periodo_anios"][y])
        for i, s in enumerate(sums):
            cmp(f"  {o.nombre} {s.nombre}", K[f"AD{18 + (hueco - 1) * 10 + i}"].value,
                rm["puntos"][s.nombre]["total"], ra["puntos"][s.nombre]["total"])
    salida("TODO CUADRA" if not mal else f"{mal} DIFERENCIAS")
    return mal


def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    p.add_argument("estudio", help="Excel del estudio hecho con la plantilla de gas (v8)")
    p.add_argument("--plantilla", default=str(PLANTILLA),
                   help="Carpeta Plantilla_estudios_gas (con importar_plantilla.py)")
    a = p.parse_args(argv)
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass
    sys.exit(1 if comparar(a.estudio, Path(a.plantilla)) else 0)


if __name__ == "__main__":
    main()
