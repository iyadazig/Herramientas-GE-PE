# -*- coding: utf-8 -*-
"""
«PARÁMETROS UTILIZADOS» DEL ANÁLISIS DE GAS (sin Streamlit)
===========================================================
Tablas con los datos regulados (en el formato del motor: peajes y cargos por año de gas, cuotas
GTS y CNMC, impuestos y fuentes) y la curva de MIBGAS (OMIP FGE). Las usan la página
«Parámetros utilizados», «Análisis guardados» y los informes Excel y PDF.
"""

import pandas as pd

import datos_regulados_gas as drg
from analisis_gas import motor


def tablas_regulados(par: dict) -> dict:
    peajes, cuotas = [], []
    for ag, d in sorted((par.get("anios_gas") or {}).items()):
        cuotas.append({"Año de gas": int(ag), "Periodo": drg.periodo_anio_gas(int(ag)),
                       "Cuota GTS": d.get("cuota_gts"), "Tasa CNMC": d.get("tasa_cnmc")})
        for t in motor.TARIFAS:
            for modo in drg.MODOS:
                bloque = (d.get("tarifas") or {}).get(t, {}).get(modo)
                if bloque:
                    peajes.append({"Año de gas": int(ag), "Tarifa": t, "Modo": drg.MODOS[modo],
                                   **{f"{n} ({drg.unidad(modo, c)})": bloque.get(c)
                                      for c, n in drg.CONCEPTOS}})
    gen = pd.DataFrame([{"Concepto": n, "Valor": par.get(c), "Unidad": u}
                        for c, n, u in drg.GENERALES])
    fuentes = pd.DataFrame({"Fuente": par.get("fuentes") or []})
    return {"Peajes y cargos": pd.DataFrame(peajes), "Cuotas GTS y CNMC": pd.DataFrame(cuotas),
            "Impuestos": gen, "Fuentes": fuentes}


def tabla_curva(mercado: dict, curva: dict = None) -> pd.DataFrame:
    """Curva de MIBGAS: la congelada, con lo cambiado a mano (curva) encima."""
    curva = curva or {}
    return pd.DataFrame([{"Mes": f"{f['mes']:02d}/{f['anio']}", "Contrato": f.get("contrato"),
                          "MIBGAS (€/MWh)": curva.get((f["anio"], f["mes"]), f.get("precio")),
                          "Aviso": f.get("aviso") or ""}
                         for f in (mercado or {}).get("meses") or []],
                        columns=["Mes", "Contrato", "MIBGAS (€/MWh)", "Aviso"])


def tablas(par: dict, mercado: dict, curva: dict = None) -> dict:
    t = tablas_regulados(par)
    t["Curva MIBGAS (OMIP)"] = tabla_curva(mercado, curva)
    return t
