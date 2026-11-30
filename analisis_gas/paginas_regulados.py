# -*- coding: utf-8 -*-
"""
Administración → Datos regulados → Gas natural
==============================================
Edición por año de gas (1-oct a 30-sep) de los peajes y cargos de las tarifas RL.1-RL.7 por
cliente y por capacidad, la cuota GTS y la tasa CNMC; y, para todos los años, el Impuesto sobre
Hidrocarburos, el IVA y las fuentes (datos_regulados_gas). Lo guardado prevalece sobre
regulados/regulados_gas.json. Las tablas se convierten sin Streamlit (probadas en
tests/test_regulados_gas.py).
"""

import pandas as pd
import streamlit as st

import almacen
import datos_regulados_gas as drg
import estilo
from analisis_ofertas.paginas import editor

MODULO = "Administración"
CONSUMO_MIN, CONSUMO_MAX = "Consumo desde (kWh/año)", "Consumo hasta (kWh/año)"


def _columna(modo: str, concepto: str, nombre: str) -> str:
    return f"{nombre} ({drg.unidad(modo, concepto)})"


def columnas(modo: str) -> list:
    return [_columna(modo, c, n) for c, n in drg.CONCEPTOS]


def tabla_modo(datos: dict, modo: str) -> pd.DataFrame:
    """Una fila por tarifa con los conceptos del modo (por cliente, sin la RL.7)."""
    filas = []
    for t in drg.TARIFAS:
        if modo == "cliente" and t in drg.SOLO_CAPACIDAD:
            continue
        bloque = datos["tarifas"][t].get(modo) or {}
        filas.append({"Tarifa": t, **{_columna(modo, c, n): bloque.get(c)
                                      for c, n in drg.CONCEPTOS}})
    return pd.DataFrame(filas)


def aplicar_modo(datos: dict, modo: str, tabla: pd.DataFrame) -> None:
    """Pasa a datos lo editado (las celdas vacías quedan vacías y la validación lo avisa)."""
    for _, fila in tabla.iterrows():
        bloque = datos["tarifas"][fila["Tarifa"]].setdefault(modo, {})
        for c, n in drg.CONCEPTOS:
            v = fila[_columna(modo, c, n)]
            bloque[c] = None if v is None or pd.isna(v) else float(v)


def tabla_rangos(datos: dict) -> pd.DataFrame:
    return pd.DataFrame([{"Tarifa": t, CONSUMO_MIN: datos["tarifas"][t].get("consumo_min"),
                          CONSUMO_MAX: datos["tarifas"][t].get("consumo_max")}
                         for t in drg.TARIFAS])


def aplicar_rangos(datos: dict, tabla: pd.DataFrame) -> None:
    for _, fila in tabla.iterrows():
        t = datos["tarifas"][fila["Tarifa"]]
        for clave, col in (("consumo_min", CONSUMO_MIN), ("consumo_max", CONSUMO_MAX)):
            v = fila[col]
            t[clave] = None if v is None or pd.isna(v) else float(v)


def _origen(d: dict, info: dict) -> str:
    if d["origen"] == "copia":
        return (f"Año de gas sin datos propios: es una **copia de {d['copia_de']}**. Al "
                f"guardar se crean los de {d['anio_gas']}.")
    if d["origen"] == "guardado":
        fecha, usuario = info.get(str(d["anio_gas"]), ("", ""))
        return (f"Datos guardados en la plataforma (última modificación: "
                f"{fecha[:16].replace('T', ' ')} por {usuario}).")
    return "Datos de la semilla del programa (regulados/regulados_gas.json), sin cambios."


def seccion_regulados_gas():
    st.markdown("Peajes y cargos de las tarifas de gas **RL.1-RL.7**, por cliente (sin "
                "telemedida) y por capacidad (con telemedida, y siempre en la RL.7), cuota GTS "
                "y tasa CNMC, **por año de gas** (del 1 de octubre al 30 de septiembre). Los "
                "usará el análisis de ofertas de gas. Los años sin datos propios copian el "
                "último que sí tiene.")
    usuario = estilo._usuario()
    anios = drg.anios_gas()
    opciones = anios + [anios[-1] + 1]
    ag = st.selectbox(
        "Año de gas", opciones, index=len(anios) - 1, key="drg_anio",
        format_func=lambda a: f"{a} ({drg.periodo_anio_gas(a)})" + (
            f", nuevo: copia de {anios[-1]}" if a not in anios else ""))
    d = drg.datos_anio_gas(ag)
    info = almacen.info_datos_regulados_gas()
    st.info(_origen(d, info))
    clave = f"drg_{ag}_{info.get(str(ag), ('', ''))[0]}"   # se rehace al guardar

    t_cli, t_cap, t_cuotas, t_gen = st.tabs([drg.MODOS["cliente"], drg.MODOS["capacidad"],
                                             "Cuotas y rangos de consumo",
                                             "Impuestos y fuentes (todos los años)"])
    editadas = {}
    for modo, pestana in (("cliente", t_cli), ("capacidad", t_cap)):
        with pestana:
            st.caption("Término fijo en %s; término variable en €/kWh. Término fijo regulado = "
                       "salida + redes locales + otros costes + cargo%s."
                       % (drg.UNIDADES[modo], "" if modo == "cliente" else
                          ", cada uno × Qd (kWh/día)"))
            editadas[modo] = editor(tabla_modo(d, modo), f"{clave}_{modo}", columnas(modo),
                                    {c: 6 for c in columnas(modo)}, hide_index=True,
                                    use_container_width=True, disabled=["Tarifa"])
    with t_cuotas:
        c1, c2 = st.columns(2)
        cuotas = {c: estilo.casilla_decimal(col, f"{nombre} (tanto por uno)",
                                            float(d.get(c) or 0.0), f"{clave}_c_{c}", minimo=0.0)
                  for col, (c, nombre) in zip((c1, c2), drg.CUOTAS)}
        st.caption("Se aplican sobre los peajes regulados (término fijo sin el cargo y término "
                   "variable) cuando la oferta los repercute aparte.")
        st.markdown("**Rango de consumo de cada tarifa** (Circular CNMC 6/2020)")
        rangos = editor(tabla_rangos(d), f"{clave}_rangos", [CONSUMO_MIN, CONSUMO_MAX],
                        {CONSUMO_MIN: 0, CONSUMO_MAX: 0}, hide_index=True, disabled=["Tarifa"])
    with t_gen:
        gen = drg.generales()
        st.caption("No dependen del año de gas. " + (
            "Guardados en la plataforma." if gen["origen"] == "guardado"
            else "Datos de la semilla del programa."))
        c1, c2, c3 = st.columns(3)
        nuevos_gen = {c: estilo.casilla_decimal(col, f"{nombre} ({unidad})", float(gen[c]),
                                                f"drg_g_{c}", minimo=0.0)
                      for col, (c, nombre, unidad) in zip((c1, c2, c3), drg.GENERALES)}
        fuentes = st.text_area("Fuentes normativas (una por línea)",
                               "\n".join(gen.get("fuentes") or []), height=200,
                               key="drg_g_fuentes")
        nuevos_gen["fuentes"] = [f.strip() for f in fuentes.splitlines() if f.strip()]
        if st.button("Guardar impuestos y fuentes", key="drg_g_guardar"):
            try:
                drg.guardar_generales(nuevos_gen, usuario)
            except drg.DatosReguladosGas as e:
                st.error("No se ha guardado:\n" + "\n".join("- " + x
                                                           for x in str(e).splitlines()))
            else:
                almacen.registrar_actividad(usuario, MODULO, "Datos regulados de gas",
                                            "Impuestos y fuentes")
                st.success("Impuestos y fuentes del gas guardados.")

    nuevo = drg.limpiar(d)
    for modo, tabla in editadas.items():
        aplicar_modo(nuevo, modo, tabla)
    aplicar_rangos(nuevo, rangos)
    nuevo.update(cuotas)
    nuevo["publicado"] = bool(d.get("publicado", True)) if d["origen"] != "copia" else True

    b1, b2, b3 = st.columns(3)
    if b1.button(f"Guardar el año de gas {ag}", type="primary", key="drg_guardar"):
        try:
            drg.guardar(ag, nuevo, usuario)
        except drg.DatosReguladosGas as e:
            st.error("No se ha guardado:\n" + "\n".join("- " + x for x in str(e).splitlines()))
        else:
            almacen.registrar_actividad(usuario, MODULO, "Datos regulados de gas",
                                        f"Año de gas {ag}")
            st.success(f"Datos regulados del año de gas {ag} guardados.")
            st.rerun()
    if d["origen"] == "guardado" and b2.button(
            "Volver a los de la semilla", key="drg_semilla",
            help="Borra lo guardado de este año de gas (queda en el historial)."):
        almacen.borrar_datos_regulados_gas(str(ag))
        almacen.registrar_actividad(usuario, MODULO, "Datos regulados de gas",
                                    f"Año de gas {ag}: vuelta a la semilla")
        st.rerun()
    estilo.boton_descarga(MODULO, b3, "Descargar todo (JSON)", data=drg.exportar_json(),
                          file_name="regulados_gas.json", mime="application/json",
                          key="drg_json",
                          help="Para actualizar regulados/regulados_gas.json del repositorio o "
                               "el parametros_gas.json de la plantilla de gas.")
    historial = almacen.historial_datos_regulados_gas(str(ag))
    if historial:
        with st.expander("Historial de cambios de este año de gas"):
            st.dataframe(pd.DataFrame([{"Fecha": h["fecha"][:16].replace("T", " "),
                                        "Usuario": h["usuario"]} for h in historial]),
                         hide_index=True)
