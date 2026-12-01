# -*- coding: utf-8 -*-
"""
PÁGINAS DEL ANÁLISIS DE OFERTAS DE GAS
======================================
Se abren desde las páginas de «Estudios» (las mismas que electricidad: el producto se elige
dentro de cada una):
    nuevo_analisis()      «Nuevo análisis» con un estudio de gas en la sesión: suministros,
                          mercado, contrato actual, ofertas, controles, resultados y guardar
    empezar / cargar      crear desde una solicitud o la plantilla, o cargar uno guardado
    detalle_guardado()    «Análisis guardados» de un análisis de gas
    pagina_catalogo()     «Catálogo de ofertas» de gas
    pagina_parametros()   «Parámetros utilizados» de gas
Las tablas se convierten con funciones sin Streamlit (probadas en tests/test_analisis_gas_paginas.py).
Los informes PDF y Excel, en la fase 5 de PLAN_ESTUDIOS_GAS.md.
"""

import datetime as dt
import re

import pandas as pd
import streamlit as st

import almacen
import datos_mercado as dm
import datos_regulados_gas as drg
import estilo
import numeros
from analisis_gas import catalogo as cat
from analisis_gas import modelo as mo
from analisis_gas import parametros as parametros_gas
from analisis_gas import motor
from analisis_gas import resultados as rs
from analisis_gas import servicio as sv
from analisis_ofertas import paginas as ap
from analisis_ofertas import servicio as sv_elec

MODULO = "Análisis de ofertas"
XLSX = ap.XLSX
MESES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
SIN_TIPO = ""                    # en precios por tarifa o por suministro: «no ofertado» / «el de su tarifa»
TIPOS = [SIN_TIPO] + list(mo.TIPOS)
CONDICIONES = (("pago", "Forma y plazo de pago"), ("garantias", "Garantías / depósito"),
               ("penalizaciones", "Banda de volumen / penalizaciones"),
               ("rescision", "Rescisión / permanencia"), ("gdo", "GdO de gas renovable"))


# =================================================================== tablas (sin Streamlit)
def columnas_tabla(modalidad: str, comun: dict, n_anios: int) -> list:
    """[(clave, título)] de la tabla de precios de una oferta o del contrato actual (por tarifa o
    por suministro) según su modalidad y su ficha: los precios de cada año de contrato y lo que
    va por tarifa (TV y TF ofertados solo si la ficha los pone como «Ofertado»)."""
    u = comun.get("unidad") or "€/MWh"
    if modalidad == mo.FIJO:
        cols = [(f"fijo_{k}", f"Fijo año {k} ({u})") for k in range(1, n_anios + 1)]
    else:
        cols = [("coef_mibgas", "Coef. MIBGAS")] + \
            [(f"spread_{k}", f"Spread año {k} ({u})") for k in range(1, n_anios + 1)]
    if comun.get("tv_modo") == "Ofertado":
        cols.append(("tv_ofertado", f"TV ofertado ({u})"))
    cols.append(("otros_var", f"Otros variables ({u})"))
    if comun.get("tf_modo") == "Ofertado":
        cols.append(("tf_ofertado", "TF ofertado (€/año)"))
    cols.append(("fee_mes", "Fee (€/mes)"))
    return cols


def numericas(cols: list) -> list:
    return [t for _, t in cols]


def _n(v, defecto=None):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return defecto
    return float(v)


def _leer(p: motor.Precio, clave: str):
    if clave == "fijo_1":
        return p.precio_fijo
    if clave == "spread_1":
        return p.spread
    if clave.startswith(("fijo_", "spread_")):
        k = int(clave.split("_")[1])
        lista = p.precio_fijo_anios if clave.startswith("fijo_") else p.spread_anios
        return (list(lista or []) + [None] * k)[k - 2]
    return getattr(p, clave)


def fila_tabla(p: motor.Precio, cols: list) -> dict:
    """Precio → fila (vacío si no hay precio; los ceros no escritos, vacíos)."""
    fila = {}
    for clave, titulo in cols:
        v = _leer(p, clave) if p is not None and p.tipo else None
        fila[titulo] = None if v in (0, 0.0) else v
    return fila


def precio_de_fila(fila, cols: list, modalidad: str, comun: dict, n_anios: int,
                   base: motor.Precio = None):
    """Fila → motor.Precio con la modalidad y lo común de la ficha (None si no tiene ningún
    precio). Parte del precio que había (base): lo que no sale en la tabla se conserva."""
    import copy
    v = {clave: _n(fila[titulo]) for clave, titulo in cols}
    if all(x is None for c, x in v.items() if c.startswith(("fijo_", "spread_", "coef"))):
        return None
    p = copy.deepcopy(base) if base is not None else motor.Precio()
    p.tipo = modalidad
    for k, x in comun.items():
        setattr(p, k, x)
    p.multiplicador = comun.get("multiplicador") or 1.0
    if modalidad == mo.FIJO:
        p.precio_fijo = v.get("fijo_1") or 0.0
        p.precio_fijo_anios = [v.get(f"fijo_{k}") for k in range(2, n_anios + 1)]
    else:
        # con spread y sin coeficiente: coeficiente 1 (MIBGAS + spread)
        p.coef_mibgas = v.get("coef_mibgas") if v.get("coef_mibgas") is not None else 1.0
        p.spread = v.get("spread_1") or 0.0
        p.spread_anios = [v.get(f"spread_{k}") for k in range(2, n_anios + 1)]
    for clave in ("tv_ofertado", "otros_var", "tf_ofertado", "fee_mes"):
        if clave in v:
            setattr(p, clave, v[clave] or 0.0)
    return p


SUM_COLS = ["Suministro", "CUPS", "Tarifa", "Telemedida", "Qd (kWh/día)", "Impuesto (IEH)",
            "% del consumo con ese tipo", "Alquiler (€/mes)", "Consumo anual (kWh)"]


def tabla_suministros(e: mo.EstudioGas) -> pd.DataFrame:
    return pd.DataFrame([{
        "Suministro": s.nombre, "CUPS": s.cups, "Tarifa": s.tarifa, "Telemedida": s.telemedida,
        "Qd (kWh/día)": s.qd or None, "Impuesto (IEH)": s.uso_ieh,
        "% del consumo con ese tipo": None if s.pct_ieh is None else s.pct_ieh * 100,
        "Alquiler (€/mes)": s.alquiler_mes or None, "Consumo anual (kWh)": round(sum(s.perfil()))}
        for s in e.suministros], columns=SUM_COLS)


def renombrar(e: mo.EstudioGas, antes: str, despues: str) -> None:
    """Cambia el nombre de un suministro también en el contrato actual y las ofertas (precios
    propios y excluidos)."""
    for o in e.ofertas + ([e.actual] if e.actual is not None else []):
        if antes in o.precios_punto:
            o.precios_punto[despues] = o.precios_punto.pop(antes)
        if antes in o.puntos_excluidos:
            o.puntos_excluidos.discard(antes)
            o.puntos_excluidos.add(despues)


def aplicar_suministros(e: mo.EstudioGas, df: pd.DataFrame) -> list:
    """Pasa lo editado a los suministros. Devuelve avisos (p. ej. nombre repetido)."""
    avisos, usados = [], set()
    for s, (_, f) in zip(e.suministros, df.iterrows()):
        nombre = str(f["Suministro"] or "").strip() or s.cups or s.nombre
        if nombre in usados:
            avisos.append(f"El nombre «{nombre}» está repetido: se deja «{s.nombre}».")
            nombre = s.nombre
        usados.add(nombre)
        if nombre != s.nombre:
            renombrar(e, s.nombre, nombre)
            s.nombre = nombre
        s.tarifa = f["Tarifa"] or s.tarifa
        s.telemedida = bool(f["Telemedida"])
        s.qd = _n(f["Qd (kWh/día)"], 0.0)
        s.uso_ieh = f["Impuesto (IEH)"] or "General"
        en_pct = _n(f["% del consumo con ese tipo"])
        s.pct_ieh = None if en_pct is None else min(100.0, max(0.0, en_pct)) / 100
        s.alquiler_mes = _n(f["Alquiler (€/mes)"], 0.0)
    return avisos


def tabla_consumos(e: mo.EstudioGas) -> pd.DataFrame:
    return pd.DataFrame([{"Suministro": s.nombre, **dict(zip(MESES, s.perfil()))}
                         for s in e.suministros], columns=["Suministro"] + MESES)


def aplicar_consumos(e: mo.EstudioGas, df: pd.DataFrame) -> None:
    for s, (_, f) in zip(e.suministros, df.iterrows()):
        nuevo = [_n(f[m], 0.0) for m in MESES]
        if nuevo != s.perfil():
            s.consumo_mensual, s.consumo_anual = nuevo, None


def tabla_mercado(e: mo.EstudioGas) -> pd.DataFrame:
    curva = e.curva()
    return pd.DataFrame([{
        "Mes": f"{f['mes']:02d}/{f['anio']}", "Contrato OMIP": f.get("contrato") or "",
        "MIBGAS (€/MWh)": curva.get((f["anio"], f["mes"])),
        "Aviso": ("cambiado a mano" if f"{f['anio']}-{f['mes']:02d}" in e.curva_manual
                  else f.get("aviso") or "")}
        for f in e.mercado.get("meses") or []],
        columns=["Mes", "Contrato OMIP", "MIBGAS (€/MWh)", "Aviso"])


def aplicar_mercado(e: mo.EstudioGas, df: pd.DataFrame) -> None:
    """Lo que difiere de la curva congelada queda en curva_manual (y se puede deshacer)."""
    congelada = {f"{f['anio']}-{f['mes']:02d}": f.get("precio") for f in e.mercado.get("meses") or []}
    for _, f in df.iterrows():
        mes, anio = f["Mes"].split("/")
        clave = f"{anio}-{mes}"
        v = _n(f["MIBGAS (€/MWh)"])
        if v is None or (congelada.get(clave) is not None and abs(v - congelada[clave]) < 1e-9):
            e.curva_manual.pop(clave, None)
        else:
            e.curva_manual[clave] = v


def n_anios_estudio(e: mo.EstudioGas) -> int:
    """Años de contrato que pueden tener precio propio (el más largo de las ofertas)."""
    return max([1] + [motor.n_ventanas(int(o.duracion_meses or 12)) for o in e.ofertas])


def n_anios_de(e: mo.EstudioGas, o: mo.OfertaGas) -> int:
    """El contrato actual se proyecta a la oferta más larga; cada oferta, en su duración."""
    return n_anios_estudio(e) if o.es_actual else motor.n_ventanas(int(o.duracion_meses or 12))


def columnas_de(e: mo.EstudioGas, o: mo.OfertaGas) -> list:
    return columnas_tabla(o.modalidad_efectiva(), o.comun(), n_anios_de(e, o))


def tarifas_estudio(e: mo.EstudioGas) -> list:
    return sorted({s.tarifa for s in e.suministros}, key=motor.TARIFAS.index)


def tabla_precios_tarifa(e: mo.EstudioGas, o: mo.OfertaGas) -> pd.DataFrame:
    cols = columnas_de(e, o)
    return pd.DataFrame([{"Tarifa": t, **fila_tabla(o.precios.get(t), cols)}
                         for t in tarifas_estudio(e)], columns=["Tarifa"] + numericas(cols))


def aplicar_precios_tarifa(e: mo.EstudioGas, o: mo.OfertaGas, df: pd.DataFrame) -> None:
    cols, n = columnas_de(e, o), n_anios_de(e, o)
    for _, f in df.iterrows():
        p = precio_de_fila(f, cols, o.modalidad_efectiva(), o.comun(), n, o.precios.get(f["Tarifa"]))
        if p is None:
            o.precios.pop(f["Tarifa"], None)
        else:
            o.precios[f["Tarifa"]] = p


def tabla_precios_punto(e: mo.EstudioGas, o: mo.OfertaGas) -> pd.DataFrame:
    cols = columnas_de(e, o)
    return pd.DataFrame([{"Suministro": s.nombre, "Tarifa": s.tarifa,
                          **fila_tabla(o.precios_punto.get(s.nombre), cols)}
                         for s in e.suministros],
                        columns=["Suministro", "Tarifa"] + numericas(cols))


def aplicar_precios_punto(e: mo.EstudioGas, o: mo.OfertaGas, df: pd.DataFrame) -> None:
    cols, n = columnas_de(e, o), n_anios_de(e, o)
    for _, f in df.iterrows():
        p = precio_de_fila(f, cols, o.modalidad_efectiva(), o.comun(), n,
                           o.precios_punto.get(f["Suministro"]))
        if p is None:
            o.precios_punto.pop(f["Suministro"], None)
        else:
            o.precios_punto[f["Suministro"]] = p


COB_PCT, COB_PRECIO = "% cubierto", "Precio de cierre (€/MWh)"


def tabla_coberturas(o: mo.OfertaGas) -> pd.DataFrame:
    n = motor.n_ventanas(int(o.duracion_meses or 12))
    filas = []
    for k in range(1, n + 1):
        f, p = o.cobertura(k)
        filas.append({"Año de contrato": k, COB_PCT: f * 100 if f else None,
                      COB_PRECIO: p or None})
    return pd.DataFrame(filas)


def aplicar_coberturas(o: mo.OfertaGas, df: pd.DataFrame) -> None:
    o.coberturas = [(min(100.0, max(0.0, _n(f[COB_PCT], 0.0))) / 100, _n(f[COB_PRECIO], 0.0))
                    for _, f in df.iterrows()]


def tabla_comparativa(filas: list) -> pd.DataFrame:
    return pd.DataFrame([{
        "Oferta": f["oferta"], "Tipo": f["tipo"], "Ronda": f["ronda"], "Meses": f["duracion"],
        "Inicio": f["inicio"].strftime("%d-%m-%Y"), "Suministros ofertados": f["puntos_ofertados"],
        "Año 1 (€)": f["anio1"], "Actual año 1 (€)": f["actual_anio1"], "€/MWh": f["eur_mwh"],
        "Variación (€)": f["variacion"], "Variación (%)": f["variacion_pct"],
        "Ranking año 1": f["ranking_anio1"], "Media anual del periodo (€)": f["media_periodo"],
        "Actual en el periodo (€/año)": f["actual_periodo"],
        "Diferencia periodo (%)": f["diferencia_periodo_pct"],
        "Ranking periodo": f["ranking_periodo"]} for f in filas])


def pct(v, decimales: int = 2) -> str:
    """Fracción (−0,0952) → «−9,52 %» (numeros.porcentaje espera el número ya en %)."""
    return numeros.porcentaje(None if v is None else v * 100, decimales, signo=True)


FORMATOS_COMPARATIVA = {
    "Año 1 (€)": 0, "Actual año 1 (€)": 0, "€/MWh": 2, "Variación (€)": 0,
    "Variación (%)": pct,
    "Media anual del periodo (€)": 0, "Actual en el periodo (€/año)": 0,
    "Diferencia periodo (%)": pct}


# =================================================================== sesión
def _estudio() -> mo.EstudioGas:
    return st.session_state.get("ag_estudio")


def hay_estudio() -> bool:
    return _estudio() is not None


def _v() -> int:
    return st.session_state.get("ag_v", 0)


def _subir_version():
    st.session_state.ag_v = _v() + 1


def limpiar():
    for k in [k for k in st.session_state if str(k).startswith("ag_")]:
        del st.session_state[k]


def empezar(e: mo.EstudioGas, avisos: list, ref: str = "", id_analisis: int = None,
            estado: str = "En curso"):
    """Deja el estudio de gas en la sesión (y quita el de electricidad, si lo hay)."""
    v = _v() + 1
    limpiar()
    ap._limpiar()
    st.session_state.ag_estudio = e
    st.session_state.ag_avisos = avisos
    st.session_state.ag_ref = ref or e.ref
    st.session_state.ag_id = id_analisis
    st.session_state.ag_estado = estado
    st.session_state.ag_v = v


def cargar_analisis(id_analisis: int) -> bool:
    an = almacen.analisis(id_analisis)
    if not an or an.get("producto") != "gas":
        return False
    e = sv.estudio_de_datos(an["datos"])
    empezar(e, [], an["datos"].get("ref") or an.get("ref") or "", an["id"], an["estado"])
    return True


def crear_desde_solicitud(id_solicitud: int) -> bool:
    """Crea el estudio y lo deja en la sesión. False (con el error en pantalla) si la
    solicitud no tiene suministros de gas."""
    sol = almacen.solicitud(id_solicitud)
    e = sv.estudio_desde_solicitud(sol)
    if not e.suministros:
        st.error(ap.SIN_SUMINISTROS)
        return False
    with st.spinner("Preparando datos regulados de gas y la curva de OMIP…"):
        avisos = sv.preparar(e)
    empezar(e, avisos, sol.get("ref") or "")
    almacen.registrar_actividad(ap._usuario(), MODULO, "Nuevo análisis de gas",
                                f"Solicitud {id_solicitud}")
    return True


def crear_desde_fichas(fichas: list, cliente: str, inicio: dt.date) -> bool:
    e = sv.estudio_desde_fichas(fichas, cliente, inicio)
    if not e.suministros:
        st.error(ap.SIN_SUMINISTROS)
        return False
    with st.spinner("Preparando datos regulados de gas y la curva de OMIP…"):
        avisos = sv.preparar(e)
    empezar(e, avisos)
    almacen.registrar_actividad(ap._usuario(), MODULO, "Nuevo análisis de gas", "Plantilla")
    return True


# =================================================================== secciones
def _cabecera(e: mo.EstudioGas):
    if st.session_state.get("ag_id"):
        st.info(f"Análisis de gas nº {st.session_state.ag_id} cargado. «Guardar los cambios» lo "
                "actualiza (queda quién y cuándo).")
    for a in st.session_state.get("ag_avisos") or []:
        st.warning(a)
    c1, c2, c3 = st.columns([2, 1, 1])
    k = f"ag_cab_{_v()}"
    e.cliente = ap._txt(c1, "Cliente", e.cliente, k + "cli")
    inicio = ap._dia(c2, "Inicio del suministro", e.fecha_inicio, k + "ini", format="DD-MM-YYYY",
                     help="Las ofertas sin fecha propia empiezan este día. Al cambiarlo se "
                          "vuelven a tomar los datos regulados y la curva (misma sesión de OMIP).")
    e.incluir_alquiler = ap._chk(c3, "Incluir el alquiler de equipos", e.incluir_alquiler,
                                 k + "alq")
    if inicio and inicio != e.fecha_inicio:
        e.fecha_inicio = inicio
        st.session_state.ag_avisos = sv.preparar(e)
        _subir_version()
        st.rerun()
    if e.duraciones_solicitadas:
        st.caption("Duraciones pedidas en la solicitud: "
                   + ", ".join(f"{m} meses" for m in e.duraciones_solicitadas) + ".")


def _suministros(e: mo.EstudioGas):
    estilo.seccion(2, "Suministros", f"{len(e.suministros)} CUPS")
    st.caption("Tarifa RL según el consumo; con telemedida (y siempre en la RL.7) el término fijo "
               "va por capacidad (× Qd). Impuesto sobre Hidrocarburos: General (0,65 €/GJ), "
               "Profesional (0,15 €/GJ) o Exento, sobre el % del consumo que se indique (el "
               "resto, al tipo general; vacío = todo).")
    editada = ap.editor(
        tabla_suministros(e), f"ag_sum_{_v()}",
        ["Qd (kWh/día)", "% del consumo con ese tipo", "Alquiler (€/mes)"],
        hide_index=True, use_container_width=True, disabled=["CUPS", "Consumo anual (kWh)"],
        column_config={
            "Tarifa": st.column_config.SelectboxColumn(options=motor.TARIFAS, required=True),
            "Telemedida": st.column_config.CheckboxColumn(),
            "Impuesto (IEH)": st.column_config.SelectboxColumn(options=list(mo.USOS_IEH),
                                                               required=True),
            "Consumo anual (kWh)": st.column_config.NumberColumn(format="localized")})
    for a in aplicar_suministros(e, editada):
        st.warning(a)
    with st.expander("Consumo de cada mes (kWh)"):
        st.caption("De enero a diciembre; el mismo perfil se repite cada año del contrato.")
        aplicar_consumos(e, ap.editor(tabla_consumos(e), f"ag_cons_{_v()}", MESES,
                                      {m: 0 for m in MESES}, hide_index=True,
                                      use_container_width=True, disabled=["Suministro"]))


def _mercado(e: mo.EstudioGas):
    estilo.seccion(3, "Mercado", "Curva de MIBGAS (OMIP, gas natural PVB-ES)")
    m = e.mercado or {}
    if m.get("sesion_omip"):
        st.caption(f"OMIP FGE, sesión del {dt.date.fromisoformat(m['sesion_omip']):%d-%m-%Y}: "
                   "contrato mensual, si no el trimestral y si no el anual. Fuente: OMIP - "
                   "www.omip.pt. Se puede cambiar cualquier mes a mano.")
    c1, c2 = st.columns([3, 1])
    if c2.button("Tomar la última sesión de OMIP", key="ag_omip_ultima"):
        st.session_state.ag_avisos = sv.congelar_mercado(e, fecha_sesion=dt.date.today())
        _subir_version()
        st.rerun()
    with st.expander("Precio de cada mes", expanded=not m.get("meses")):
        aplicar_mercado(e, ap.editor(tabla_mercado(e), f"ag_merc_{_v()}", ["MIBGAS (€/MWh)"],
                                     {"MIBGAS (€/MWh)": 2}, hide_index=True,
                                     use_container_width=True,
                                     disabled=["Mes", "Contrato OMIP", "Aviso"]))
        if e.curva_manual and st.button("Volver a la curva de OMIP", key="ag_merc_deshacer"):
            e.curva_manual = {}
            _subir_version()
            st.rerun()


def _contrato_actual(e: mo.EstudioGas):
    estilo.seccion(4, "Contrato actual", "Se proyecta a toda la duración de las ofertas")
    st.caption("Se rellena con la misma ficha que una oferta. Para comparar cada oferta se suma "
               "el coste del contrato actual en sus mismos meses; si dura menos, se repiten los "
               "precios de su último año.")
    if e.actual is None:
        e.actual = mo.contrato_actual_nuevo()
    _ficha(e, e.actual, f"ag_act_{_v()}")


def _cargar_catalogo(e: mo.EstudioGas):
    with st.expander("Cargar ofertas del catálogo"):
        todas = almacen.listar_catalogo(producto=cat.PRODUCTO)
        c1, c2 = st.columns([2, 1])
        coms_ = sorted({r["comercializadora"] for r in todas})
        com = c1.selectbox("Comercializadora", ["Todas"] + coms_, key="ag_cat_com")
        vigentes = c2.checkbox("Solo vigentes", True, key="ag_cat_vig")
        hoy = dt.date.today()
        filas = [r for r in todas if (com == "Todas" or r["comercializadora"] == com)
                 and (not vigentes or cat.vigente_en(r, hoy))]
        if not filas:
            st.info("No hay ofertas de gas en el catálogo con esos filtros.")
            return
        nombres = {u["usuario"]: u["nombre"] for u in almacen.listar_usuarios()}
        elegidas = ap._seleccion(tabla_catalogo(filas, e, nombres), f"ag_cat_tabla_{_v()}")
        if st.button("Cargar las elegidas", type="primary", disabled=not elegidas,
                     key="ag_cat_cargar"):
            for k in elegidas:
                r = almacen.catalogo(filas[k]["id"])
                if r:
                    e.ofertas.append(cat.desde_catalogo(r))
                    almacen.registrar_actividad(ap._usuario(), MODULO, "Carga desde catálogo",
                                                r["nombre"])
            st.session_state.ag_oferta = len(e.ofertas) - 1
            _subir_version()
            st.rerun()


def tabla_catalogo(filas: list, e: mo.EstudioGas = None, nombres: dict = None) -> pd.DataFrame:
    nombres = nombres or {}
    datos = []
    for r in filas:
        fila = {"Nº": r["id"], "Comercializadora": r["comercializadora"], "Nombre": r["nombre"],
                "Modalidad": r["modalidad"], "Meses": r["duracion"],
                "Vigencia": f"{ap._f(r['vigencia_desde'])} - {ap._f(r['vigencia_hasta'])}",
                "Inicio de suministro": f"{ap._f(r['inicio_desde'])} - {ap._f(r['inicio_hasta'])}",
                "Tarifas con precio": ", ".join(r.get("tarifas") or [])}
        if e is not None:
            faltan = cat.sin_precio(r, e)
            fila["Cubre mis tarifas"] = "✔" if not faltan else "⚠ falta " + ", ".join(faltan)
        fila.update({"Versión": r["version"], "Estado": r["estado"],
                     "Autor": nombres.get(r["usuario"], r["usuario"])})
        datos.append(fila)
    return pd.DataFrame(datos)


def _guardar_catalogo(e: mo.EstudioGas, o: mo.OfertaGas, i: int):
    with st.expander("Guardar en el catálogo de ofertas"):
        st.caption("Para ofertas de catálogo (iguales para cualquier cliente): se guardan los "
                   "precios por tarifa, la duración y las condiciones; no se guardan el gestor, "
                   "la ronda, la fecha de inicio, los precios por suministro ni las coberturas.")
        k = f"ag_catg_{i}_{_v()}"
        hoy = dt.date.today()
        propuesto = (o.origen_catalogo or {}).get("nombre") or \
            f"{(o.comercializadora or '').split(' ')[0].upper()} {o.producto} {hoy:%m/%Y}".strip()
        nombre = st.text_input("Nombre del catálogo o producto", propuesto, key=k + "nombre")
        c1, c2, c3, c4 = st.columns(4)
        fechas = {"vigencia_desde": c1.date_input("Vigencia desde", hoy, format="DD-MM-YYYY",
                                                  key=k + "vd"),
                  "vigencia_hasta": c2.date_input("Vigencia hasta", hoy + dt.timedelta(days=30),
                                                  format="DD-MM-YYYY", key=k + "vh"),
                  "inicio_desde": c3.date_input("Inicio de suministro desde", e.fecha_inicio,
                                                format="DD-MM-YYYY", key=k + "id"),
                  "inicio_hasta": c4.date_input("Inicio de suministro hasta",
                                                motor.sumar_meses(e.fecha_inicio, 3),
                                                format="DD-MM-YYYY", key=k + "ih")}
        if st.button("Guardar en el catálogo", type="primary", key=k + "btn"):
            ficha = cat.ficha_de(o, nombre, id_analisis=st.session_state.get("ag_id"), **fechas)
            datos = cat.a_catalogo(o)
            errores = cat.validar(ficha, datos)
            for x in errores:
                st.error(x)
            if not errores:
                origen = (o.origen_catalogo or {}).get("id")
                if origen and almacen.catalogo(origen) and \
                        almacen.actualizar_catalogo(origen, ap._usuario(), ficha, datos):
                    v = almacen.versiones_catalogo([origen]).get(origen, 1)
                    o.origen_catalogo = {"id": origen, "version": v, "nombre": nombre}
                    st.success(f"Versión {v} de la entrada nº {origen} del catálogo.")
                else:
                    id_ = almacen.guardar_catalogo(ap._usuario(), ficha, datos)
                    o.origen_catalogo = {"id": id_, "version": 1, "nombre": nombre}
                    st.success(f"Guardada en el catálogo (nº {id_}).")
                almacen.registrar_actividad(ap._usuario(), MODULO, "Alta en catálogo", nombre)


def _ficha(e: mo.EstudioGas, o: mo.OfertaGas, k: str):
    """Ficha del contrato actual o de una oferta, como la de electricidad: configuración (con la
    modalidad, lo común y la fórmula), precios por tarifa (y propios de algún suministro),
    suministros incluidos, coberturas (indexadas) y condiciones."""
    from analisis_gas import ayudas
    from analisis_ofertas import comercializadoras as coms
    actual = o.es_actual
    pestanas = ["Configuración", "Precios"] + ([] if actual else ["Suministros incluidos"]) + \
        (["Coberturas"] if not actual and o.modalidad_efectiva() == mo.INDEXADO else []) + \
        ["Condiciones"]
    if not actual:                                  # primero el nombre, como electricidad
        o.nombre_propio = ap._txt(st, "Nombre de la oferta", o.nombre_propio, k + "nom",
                                  help="Cómo se llama en el análisis. En el PDF y el Excel sale "
                                       "con el nombre corto de la comercializadora, la modalidad "
                                       "y la duración.")
    tabs = dict(zip(pestanas, st.tabs(pestanas)))
    with tabs["Configuración"]:
        c1, c2, c3 = st.columns(3)
        o.comercializadora = ap._sel(c1, "Comercializadora", coms.opciones(o.comercializadora),
                                     o.comercializadora, k + "com",
                                     format_func=lambda c: c or "— Elige —",
                                     help="Escribe para buscar en la lista.")
        ap._gestor(o, c2, c3, k)
        c1, c2, c4 = st.columns([2, 1, 1])
        o.producto = ap._txt(c1, "Producto / descripción", o.producto, k + "prod")
        modalidad = ap._sel(c2, "Modalidad", mo.MODALIDADES,
                            o.modalidad_efectiva(), k + "mod",
                            help="Fijo: precio fijo de cada año. Indexado MIBGAS: coeficiente × "
                                 "MIBGAS + spread, con coberturas si las tiene.")
        if not actual:
            o.duracion_meses = ap._entero(c4, "Duración (meses)", 1, motor.MAX_MESES,
                                          o.duracion_meses or 12, k + "dur")
            c1, c2, c3, c4 = st.columns(4)
            o.ronda = ap._entero(c1, "Ronda", 1, 20, o.ronda or 1, k + "ronda")
            propia = ap._chk(c2, "Inicio distinto al del estudio", o.fecha_inicio is not None,
                             k + "ini_si")
            o.fecha_inicio = (ap._dia(c2, "Inicio de esta oferta", o.fecha_inicio or e.fecha_inicio,
                                      k + "ini", format="DD-MM-YYYY") or e.fecha_inicio) \
                if propia else None
            o.validez = ap._txt(c3, "Validez de la oferta", o.validez or "", k + "val") or None
            if modalidad == mo.INDEXADO:
                o.indice = ap._sel(c4, "Índice", list(mo.INDICES), o.indice, k + "ind",
                                   help="El cálculo solo valora MIBGAS (PVB). TTF y Brent se "
                                        "anotan pero no entran en el resultado.")
        comun = o.comun()
        c1, c2, c3, c4, c5 = st.columns(5)
        unidad = ap._sel(c1, "Unidad de la energía", mo.UNIDADES, comun["unidad"], k + "uni")
        descuento = estilo.casilla_decimal(c2, f"Descuento ({unidad})", comun["descuento"],
                                           k + "desc", minimo=0.0,
                                           help="Se resta del precio fijo o del spread.")
        multiplicador = estilo.casilla_decimal(c3, "Multiplicador", comun["multiplicador"],
                                               k + "mult", minimo=0.0,
                                               help="Sobre toda la energía (mermas, 1,015…).")
        tv = ap._sel(c4, "Término variable (peajes)", list(mo.TV_MODOS), comun["tv_modo"],
                     k + "tv", help="Regulado: peaje variable de su tarifa. Incluido: dentro del "
                                    "precio. Ofertado: el de la tabla de precios.")
        tf = ap._sel(c5, "Término fijo", list(mo.TF_MODOS), comun["tf_modo"], k + "tf",
                     help="Regulado: peajes y cargo de su tarifa (por cliente o por capacidad). "
                          "Ofertado: el de la tabla de precios (€/año).")
        gts = ap._chk(st, "Repercute aparte la cuota GTS y la tasa CNMC",
                      comun["gts_cnmc_aparte"], k + "gts")
        o.aplicar_comun(modalidad=modalidad, unidad=unidad, descuento=descuento,
                        multiplicador=multiplicador or 1.0, tv_modo=tv, tf_modo=tf,
                        gts_cnmc_aparte=gts)
        energia, coste, leyenda = ayudas.formula_latex(o)
        with st.container(border=True):
            st.markdown("##### Fórmula " + ("del contrato actual" if actual else "de esta oferta"))
            st.caption("Tal y como la calcula la aplicación. Compárala con la del contrato o la "
                       "oferta de la comercializadora.")
            st.latex(energia)
            st.latex(coste)
            st.caption("  \n".join("· " + x for x in leyenda))
    cols = columnas_de(e, o)
    clave_t = f"{k}_{o.modalidad_efectiva()}_{len(cols)}_{'_'.join(t for _, t in cols)}"
    with tabs["Precios"]:
        st.caption("Una fila por tarifa de los suministros. Sin precio = " +
                   ("sin contrato para esa tarifa." if actual else
                    "no oferta esa tarifa (se toma el contrato actual en esas fechas).") +
                   " Años 2, 3… vacíos = el del año anterior." +
                   (" Coef. MIBGAS vacío = 1." if o.modalidad_efectiva() == mo.INDEXADO else ""))
        aplicar_precios_tarifa(e, o, ap.editor(
            tabla_precios_tarifa(e, o), clave_t + "_tar", numericas(cols), hide_index=True,
            use_container_width=True, disabled=["Tarifa"]))
        with st.expander("Precio propio de algún suministro",
                         expanded=bool(o.precios_punto)):
            st.caption("Solo si un suministro tiene un precio distinto del de su tarifa; vacío = "
                       "el de su tarifa.")
            aplicar_precios_punto(e, o, ap.editor(
                tabla_precios_punto(e, o), clave_t + "_pun", numericas(cols), hide_index=True,
                use_container_width=True, disabled=["Suministro", "Tarifa"]))
    if "Suministros incluidos" in tabs:
        with tabs["Suministros incluidos"]:
            nombres = [s.nombre for s in e.suministros]
            clave = k + "excl"
            if clave not in st.session_state:
                st.session_state[clave] = [x for x in nombres if x not in o.puntos_excluidos]
            incluidos = st.multiselect("Suministros que incluye la oferta", nombres, key=clave,
                                       help="Los que no incluye se valoran con el contrato "
                                            "actual en las mismas fechas (oferta parcial).")
            o.puntos_excluidos = {x for x in nombres if x not in incluidos}
    if "Coberturas" in tabs:
        with tabs["Coberturas"]:
            st.caption("Parte del consumo de cada año de contrato a un precio cerrado (€/MWh, "
                       "sustituye a MIBGAS en esa parte).")
            n = motor.n_ventanas(int(o.duracion_meses or 12))
            aplicar_coberturas(o, ap.editor(tabla_coberturas(o), f"{k}_cob_{n}",
                                            [COB_PCT, COB_PRECIO], {COB_PCT: 2, COB_PRECIO: 4},
                                            hide_index=True, disabled=["Año de contrato"]))
    with tabs["Condiciones"]:
        c1, c2 = st.columns(2)
        for m, (clave, nombre) in enumerate(CONDICIONES):
            o.condiciones[clave] = ap._txt(c1 if m % 2 == 0 else c2, nombre,
                                           o.condiciones.get(clave, ""), k + "cond_" + clave)
        o.condiciones["notas"] = ap._area(st, "Notas", o.condiciones.get("notas", ""),
                                          k + "notas")


def _ofertas(e: mo.EstudioGas):
    estilo.seccion(5, "Ofertas", f"{len(e.ofertas)} oferta(s)")
    c1, c2, c3, c4 = st.columns(4)
    _cargar_catalogo(e)
    if c1.button("Añadir oferta", type="primary", key="ag_anadir"):
        meses = e.duraciones_solicitadas[0] if e.duraciones_solicitadas else 12
        e.ofertas.append(mo.OfertaGas("", nombre_propio=f"Oferta {len(e.ofertas) + 1:02d}",
                                      duracion_meses=meses))
        st.session_state.ag_oferta = len(e.ofertas) - 1
        _subir_version()
        st.rerun()
    if not e.ofertas:
        st.info("Añade las ofertas recibidas o cárgalas del catálogo.")
        return
    i = min(st.session_state.get("ag_oferta", 0), len(e.ofertas) - 1)
    i = st.radio("Oferta", list(range(len(e.ofertas))), index=i, horizontal=True,
                 key=f"ag_oferta_sel_{_v()}", format_func=lambda n: (   # su «Nombre de la oferta»
                     (e.ofertas[n].nombre or "").strip() or f"Oferta {n + 1}"))
    st.session_state.ag_oferta = i
    o = e.ofertas[i]
    for boton, col, accion in (("Duplicar", c2, lambda: mo.duplicar(o)),
                               ("Nueva ronda", c3, lambda: mo.duplicar(o, nueva_ronda=True))):
        if col.button(boton, key="ag_" + boton):
            e.ofertas.insert(i + 1, accion())
            st.session_state.ag_oferta = i + 1
            _subir_version()
            st.rerun()
    if c4.button("Quitar esta oferta", key="ag_quitar"):
        e.ofertas.pop(i)
        st.session_state.ag_oferta = max(0, i - 1)
        _subir_version()
        st.rerun()
    _ficha(e, o, f"ag_of{i}_{_v()}")
    _guardar_catalogo(e, o, i)


def _controles(e: mo.EstudioGas, res: dict):
    estilo.seccion(6, "Controles")
    avisos = sv.controles(e, res)
    if not avisos:
        st.success("Sin avisos.", icon=":material/check_circle:")
    for a in avisos:
        st.warning(a)


def tabla_escenarios(esc: list) -> pd.DataFrame:
    """Una fila por oferta con su coste y su variación en cada escenario de MIBGAS. Se junta
    por el nº de la oferta: al mover MIBGAS puede cambiar el orden del ranking."""
    base = next((x for x in esc if x["variacion"] == 0), esc[0])
    por_n = [{f["n"]: f for f in x["filas"]} for x in esc]
    filas = []
    for f in base["filas"]:
        fila = {"Oferta": f["oferta"], "Meses": f["duracion"]}
        for x, d in zip(esc, por_n):
            fila[f"MIBGAS {x['variacion'] * 100:+.0f} % (€)"] = d[f["n"]]["anio1"]
        for x, d in zip(esc, por_n):
            fila[f"Variación con MIBGAS {x['variacion'] * 100:+.0f} %"] = d[f["n"]]["variacion_pct"]
        filas.append(fila)
    return pd.DataFrame(filas)


def _ofertas_grafica(res: dict) -> list:
    """Ofertas (OfertaGas) de la gráfica de coste mensual: la de la pantalla, el PDF y el
    Excel (como en electricidad)."""
    calculadas = [r["objeto"] for r in res["ofertas"]]
    todas = list(range(len(calculadas)))
    elegidas = st.multiselect(
        "Ofertas de la gráfica de coste mensual (también en el PDF y el Excel)", todas,
        default=todas, key=f"ag_grafica_{len(todas)}_{_v()}",
        format_func=lambda i: f"{calculadas[i].nombre} · {calculadas[i].duracion_meses} M"
        + (f" · {calculadas[i].ronda}ª ronda" if calculadas[i].ronda > 1 else ""),
        help="Una línea por oferta y otra del contrato actual con el coste de cada mes (sin "
             "IVA). Vacío: sin gráfica.")
    if len(elegidas) > 8:
        st.caption(":orange[Con más de 8 líneas la gráfica se lee peor.]")
    st.session_state.ag_grafica = [calculadas[i] for i in elegidas]
    return st.session_state.ag_grafica


def _resultados(e: mo.EstudioGas, res: dict) -> list:
    estilo.seccion(7, "Resultados", "Primer año y periodo total frente al contrato actual")
    filas = rs.comparativa(res)
    if not filas:
        st.info("Añade ofertas para ver la comparativa.")
        return filas
    act = res["actual"]
    c1, c2, c3 = st.columns(3)
    c1.metric("Contrato actual (primer año)", f"{numeros.texto(act['total'], 0)} €/año")
    c2.metric("€/MWh", numeros.texto(act["eur_mwh"], 2))
    c3.metric("Consumo anual", f"{numeros.texto(res['consumo_total'] / 1000, 0)} MWh")
    st.caption("Año 1: los 12 primeros meses de cada oferta frente al contrato actual en esos "
               "mismos días. Periodo: media anual en su duración (total × 12 / meses) frente "
               "al actual en los mismos meses. Ranking por separado de fijas e indexadas. "
               "Importes sin IVA.")
    estilo.tabla_es(tabla_comparativa(filas), hide_index=True, use_container_width=True,
                    formatos=FORMATOS_COMPARATIVA)
    for t, f in rs.mejores(filas).items():
        if f:
            st.markdown(f"**Mejor oferta ({t.lower()}):** {f['oferta']} {f['duracion']} meses · "
                        f"{numeros.texto(f['anio1'], 0)} €/año ({pct(f['variacion_pct'])} frente "
                        "al contrato actual)")
    elegidas = _ofertas_grafica(res)
    if elegidas:
        import graficos
        from analisis_gas.informes import nombre_informe
        cm = rs.coste_mensual(e, elegidas, nombre_informe)          # la misma del PDF
        graf = graficos.grafico_coste_mensual([d for _, _, d in cm["meses"]], cm["series"])
        if graf is not None:
            st.altair_chart(graf, use_container_width=True)
    t_merc, t_esc, t_rondas, t_sum = st.tabs(
        ["Mercado previsto", "Escenarios MIBGAS", "Rondas", "Coste por suministro"])
    with t_merc:
        cuadro = rs.cuadro_mercado(e)
        estilo.tabla_es(pd.DataFrame(
            [{"Trimestre": f"Q{q}", **{str(a): cuadro["trimestres"][a][q]
                                       for a in cuadro["anios"]}} for q in range(1, 5)]
            + [{"Trimestre": "Media anual", **{str(a): cuadro["medias"][a]
                                               for a in cuadro["anios"]}}]),
            hide_index=True, formatos={str(a): 2 for a in cuadro["anios"]})
        st.caption("MIBGAS previsto (€/MWh) de los meses que cubren las ofertas (sección 3).")
    with t_esc:
        pasos = st.slider("Variación de MIBGAS (±%)", 5, 50, 20, 5, key="ag_esc")
        if st.button("Calcular escenarios", key="ag_esc_btn",
                     help="Coste del primer año de cada oferta con toda la curva de MIBGAS "
                          "subida o bajada ese porcentaje (las fijas no cambian)."):
            tabla = tabla_escenarios(rs.escenarios(e, (-pasos / 100, 0.0, pasos / 100)))
            estilo.tabla_es(tabla, hide_index=True, use_container_width=True, formatos={
                c: (0 if "(€)" in c else pct) for c in tabla.columns
                if c.startswith(("MIBGAS", "Variación"))})
    with t_rondas:
        rondas = rs.rondas(filas)
        if not rondas:
            st.caption("Ninguna comercializadora tiene más de una ronda.")
        for r in rondas:
            st.markdown(f"**{r['comercializadora']}**")
            estilo.tabla_es(pd.DataFrame([{"Ronda": f["ronda"], "Meses": f["duracion"],
                                           "Año 1 (€)": f["anio1"],
                                           "Variación": f["variacion_pct"]}
                                          for f in r["rondas"]]), hide_index=True,
                            formatos={"Año 1 (€)": 0, "Variación": pct})
    with t_sum:
        estilo.tabla_es(pd.DataFrame([{
            "Suministro": f["suministro"], "Consumo (kWh)": f["consumo"],
            "Actual (€)": f["actual"],
            **{r["oferta"] + f" ({r['duracion_meses']} m)" + ("" if v["ofertado"] else " *"):
               v["total"] for r in res["ofertas"] for n, v in f["ofertas"].items()
               if n == r["n"]}} for f in rs.coste_suministros(res)]),
            hide_index=True, use_container_width=True,
            formatos={c: 0 for c in ["Consumo (kWh)", "Actual (€)"]})
        st.caption("Coste del primer año. * Sin precio en la oferta: contrato actual en esas "
                   "fechas.")
    return filas


def _nombre_fichero(e: mo.EstudioGas, ref: str) -> str:
    return re.sub(r"[^\w-]", "_", ref or e.cliente or "analisis")[:40]


def _ronda_del_informe(res: dict) -> tuple:
    """Como electricidad: (resultado con las ofertas del informe, ronda o None, mejora frente a
    la ronda anterior o None). Con ofertas de más de una ronda se elige la ronda (se cargan sus
    ofertas y se pueden añadir o quitar otras) y si se añade la fila de mejora."""
    todas = [r["n"] for r in res["ofertas"]]
    rondas_ = rs.rondas_con_ofertas(res)
    if len(rondas_) < 2:
        # una sola ronda: todas marcadas, y se quitan las que no van al informe
        nombre_de = {r["n"]: f"{r['objeto'].nombre} · {r['duracion_meses']} M"
                     for r in res["ofertas"]}
        elegidas = st.multiselect("Ofertas que entran en el informe", todas, default=todas,
                                  key=f"ag_inf_ofertas_unica_{len(todas)}_{_v()}",
                                  format_func=nombre_de.get,
                                  help="Quita las que no quieras en el PDF, el Excel y el correo.")
        if not elegidas:
            st.warning("Elige al menos una oferta para el informe.")
        return rs.solo_ofertas(res, elegidas), None, None
    nombre_de = {r["n"]: f"{r['objeto'].nombre} · {r['duracion_meses']} M · "
                         f"{int(r['objeto'].ronda or 1)}ª ronda" for r in res["ofertas"]}
    c1, c2 = st.columns([1, 3])
    opciones = rondas_ + ["Todas"]
    ronda = c1.selectbox("Ronda del informe", opciones, index=len(rondas_) - 1,
                         key=f"ag_inf_ronda_{_v()}",
                         format_func=lambda r: "Todas las ofertas" if r == "Todas" else f"{r}ª ronda",
                         help="El PDF y el Excel salen solo con las ofertas de esa ronda (puedes "
                              "añadir o quitar otras al lado). El título y el nombre del fichero "
                              "llevan la ronda.")
    defecto = todas if ronda == "Todas" else rs.ofertas_de_ronda(res, ronda)
    elegidas = c2.multiselect("Ofertas que entran en el informe", todas, default=defecto,
                              key=f"ag_inf_ofertas_{ronda}_{_v()}", format_func=nombre_de.get,
                              help="Se cargan las de la ronda elegida; añade o quita las que "
                                   "necesites.")
    if not elegidas:
        st.warning("Elige al menos una oferta para el informe.")
    mejora = None
    if ronda != "Todas" and ronda > 1:
        if st.checkbox("Añadir la fila «Mejora frente a la ronda anterior»",
                       key=f"ag_inf_mejora_{ronda}_{_v()}",
                       help="Una fila más en el resumen con lo que ha mejorado el coste del primer "
                            "año de cada oferta frente a la de la misma comercializadora en la "
                            "ronda anterior (misma modalidad y duración si la hay)."):
            mejora = rs.mejora_ronda_anterior(res, elegidas)
    return rs.solo_ofertas(res, elegidas), (None if ronda == "Todas" else ronda), mejora


def _informes(e: mo.EstudioGas, res: dict, ref: str):
    """Informe PDF para el cliente, Excel de resultados (se guardan con el análisis) y borrador
    del correo, como electricidad."""
    from analisis_gas import correo, informes
    from analisis_ofertas import informe_pdf
    grafica = st.session_state.get("ag_grafica")
    if grafica is None:
        grafica = [r["objeto"] for r in res["ofertas"]]
    st.markdown("#### Informes y correo")
    res, ronda_inf, mejora = _ronda_del_informe(res)
    grafica = [o for o in grafica if any(r["objeto"] is o for r in res["ofertas"])]
    if st.button("Preparar informes (Excel y PDF) y borrador del correo",
                 disabled=not res["ofertas"],
                 key="ag_preparar_inf"):
        with st.spinner("Generando…"):
            tecnico = informe_pdf.tecnico_de(ap._usuario())
            st.session_state.ag_excel = informes.excel(e, res, ref, tecnico, grafica,
                                                       ronda=ronda_inf, mejora=mejora)
            st.session_state.ag_pdf = informes.pdf(e, res, ref, tecnico, grafica,
                                                   ronda=ronda_inf, mejora=mejora)
            st.session_state.ag_correo = correo.borrador(e, res, ref)
            st.session_state.ag_inf_sufijo = f"_ronda{ronda_inf}" if ronda_inf else ""
    if st.session_state.get("ag_excel"):
        nombre = _nombre_fichero(e, ref) + st.session_state.get("ag_inf_sufijo", "")
        c1, c2, c3 = st.columns(3)
        estilo.boton_descarga(MODULO, c1, "Informe Excel", st.session_state.ag_excel,
                              f"estudio_gas_{nombre}.xlsx", XLSX, type="primary",
                              key="ag_desc_xlsx")
        estilo.boton_descarga(MODULO, c2, "Informe PDF", st.session_state.ag_pdf,
                              f"estudio_gas_{nombre}.pdf", "application/pdf", key="ag_desc_pdf")
        b = st.session_state.get("ag_correo")
        if b:
            estilo.boton_descarga(MODULO, c3, "Correo (HTML)", b["html"].encode("utf-8"),
                                  f"correo_gas_{nombre}.html", "text/html", key="ag_desc_correo")
        st.caption("El PDF y el Excel se guardan con el análisis. Si cambias algo, vuelve a "
                   "prepararlos.")
        if b:
            st.text_input("Asunto", b["asunto"], key="ag_asunto")
            st.text_area("Borrador del correo (edítalo antes de enviarlo)", b["texto"],
                         height=360, key="ag_texto_correo")


def _guardar(e: mo.EstudioGas, res: dict, filas: list):
    estilo.seccion(8, "Guardar")
    ref = ap._txt(st, "Referencia del estudio", st.session_state.get("ag_ref", ""), "ag_ref_txt")
    st.session_state.ag_ref = ref
    _informes(e, res, ref)
    st.markdown("#### Guardar")
    estado = st.selectbox("Estado", sv_elec.ESTADOS, key="ag_estado_sel",
                          index=sv_elec.ESTADOS.index(st.session_state.get("ag_estado",
                                                                           "En curso")))
    adjudicada = None
    if estado == "Adjudicada" and filas:
        n_adj = st.selectbox("Oferta adjudicada", list(range(len(filas))), key="ag_adj",
                             format_func=lambda j: f"{filas[j]['oferta']} ({filas[j]['duracion']} m)")
        adjudicada = filas[n_adj]
    id_actual = st.session_state.get("ag_id")
    nueva = None
    if id_actual:
        como = st.radio("Al guardar", [f"Sobrescribir el análisis nº {id_actual}",
                                       "Guardar como una versión nueva"], key="ag_como",
                        horizontal=True)
        if como.startswith("Guardar como"):
            nueva = ap._txt(st, "Referencia de la versión nueva", f"{ref} (v2)" if ref else "",
                            "ag_ref_version").strip()
    c1, c2 = st.columns(2)
    if c1.button("Guardar el análisis" if not id_actual else
                 (f"Guardar los cambios (nº {id_actual})" if nueva is None else
                  "Guardar la versión nueva"), type="primary", key="ag_guardar"):
        if nueva is not None:
            ref, id_actual = nueva, None
            st.session_state.ag_ref = nueva
        e.ref = ref
        resumen = sv.resumen(e, res, estado, ref)
        if adjudicada:
            resumen["mejor"] = f"Adjudicada: {adjudicada['oferta']} ({adjudicada['duracion']} m)"
        for o in [x for x in e.ofertas if x.gestor]:
            try:
                almacen.registrar_gestor(o.gestor, o.email_gestor, o.comercializadora,
                                         ap._usuario())
            except Exception:                               # noqa: BLE001
                pass
        if id_actual:
            almacen.actualizar_analisis(id_actual, ap._usuario(), resumen, sv.datos(e, ref),
                                        excel=st.session_state.get("ag_excel"),
                                        pdf=st.session_state.get("ag_pdf"))
        else:
            id_actual = almacen.guardar_analisis(ap._usuario(), resumen, sv.datos(e, ref),
                                                 excel=st.session_state.get("ag_excel"),
                                                 pdf=st.session_state.get("ag_pdf"))
            st.session_state.ag_id = id_actual
        st.session_state.ag_estado = estado
        if adjudicada and e.id_solicitud:
            sv_elec.adjudicar_solicitud(e.id_solicitud, adjudicada["comercializadora"] or "",
                                        ap._usuario())
        st.success(f"Análisis de gas guardado con el nº {id_actual}."
                   + (" La solicitud queda «Adjudicada»." if adjudicada and e.id_solicitud
                      else ""))
    if c2.button("Empezar un análisis nuevo", key="ag_nuevo"):
        limpiar()
        st.rerun()


def nuevo_analisis():
    """«Nuevo análisis» con un estudio de gas en la sesión."""
    e = _estudio()
    if not e.suministros:
        ap.sin_suministros(limpiar)
        return
    st.markdown("**Análisis de ofertas de gas natural** con la metodología de la plantilla "
                "multipunto de GE&PE: fijo e indexado a MIBGAS (con coberturas), peajes y "
                "cargos por año de gas, por cliente o por capacidad, y cualquier duración.")
    _cabecera(e)
    avisos = sv.completar_mercado(e)
    if avisos:
        st.session_state.ag_avisos = (st.session_state.get("ag_avisos") or []) + avisos
    _suministros(e)
    _mercado(e)
    _contrato_actual(e)
    _ofertas(e)
    try:
        res = mo.calcular(e)
    except Exception as err:                                # noqa: BLE001
        st.error(f"No se ha podido calcular: {err}")
        return
    _controles(e, res)
    filas = _resultados(e, res)
    _guardar(e, res, filas)


# =================================================================== guardados
def detalle_guardado(an: dict, pagina_formulario=None):
    """Detalle de un análisis de gas en «Análisis guardados»."""
    e = sv.estudio_de_datos(an["datos"])
    c1, c2, c3 = st.columns(3)
    c1.metric("Ofertas", an["ofertas"] or 0)
    c2.metric("Estado", an["estado"])
    c3.metric("Mejor", an["mejor"] or "—")
    contactos = [{"Comercializadora": o.comercializadora, "Ronda": o.ronda, "Gestor": o.gestor,
                  "Email": o.email_gestor, "Meses": o.duracion_meses} for o in e.ofertas]
    if contactos:
        with st.expander("Ofertas y contactos de las comercializadoras"):
            st.dataframe(pd.DataFrame(contactos), hide_index=True, use_container_width=True)
    with st.expander("Parámetros utilizados (congelados con el análisis)"):
        _tablas_parametros(e.regulados, e.mercado, e.curva())
    b1, b2, b3 = st.columns(3)                          # como electricidad
    estilo.boton_descarga(MODULO, b1, "Informe Excel", an.get("excel") or b"",
                          f"estudio_gas_{an['id']}.xlsx", XLSX, disabled=not an.get("excel"),
                          key="ag_g_xlsx")
    estilo.boton_descarga(MODULO, b2, "Informe PDF", an.get("pdf") or b"",
                          f"estudio_gas_{an['id']}.pdf", "application/pdf",
                          disabled=not an.get("pdf"), key="ag_g_pdf")
    if b3.button("Cargar en «Nuevo análisis»", type="primary", key="ag_cargar_guardado"):
        cargar_analisis(an["id"])
        if pagina_formulario is not None:
            st.switch_page(pagina_formulario)
        st.success("Cargado: ve a «Nuevo análisis».")


# =================================================================== parámetros
# las tablas, en analisis_gas/parametros.py (sin Streamlit; también las usan los informes)
tablas_regulados = parametros_gas.tablas_regulados
tabla_curva = parametros_gas.tabla_curva


def _tablas_parametros(par: dict, mercado: dict, curva: dict = None, clave: str = "ag_par"):
    tablas = parametros_gas.tablas(par, mercado, curva)
    for pestaña, (nombre, df) in zip(st.tabs(list(tablas)), tablas.items()):
        with pestaña:
            if nombre == "Curva MIBGAS (OMIP)" and (mercado or {}).get("sesion_omip"):
                st.caption(f"OMIP FGE, sesión del "
                           f"{dt.date.fromisoformat(mercado['sesion_omip']):%d-%m-%Y}. "
                           f"{dm.FUENTE_OMIP_GAS}.")
            estilo.tabla_es(df, hide_index=True, use_container_width=True)
    from analisis_ofertas import parametros
    estilo.boton_descarga(MODULO, st, "Descargar parámetros (Excel)", parametros.excel(tablas),
                          f"parametros_gas_{dt.date.today():%Y%m%d}.xlsx", XLSX, key=clave + "_xl")


def pagina_parametros():
    st.markdown("Valores con los que se valoran hoy las ofertas de **gas natural**, con su "
                "fuente: peajes y cargos por año de gas, cuota GTS, tasa CNMC e impuestos "
                "(Administración → Datos regulados → Gas natural) y la curva de MIBGAS de la "
                "última sesión de OMIP (gas natural PVB-ES). Cada análisis guardado conserva los "
                "suyos.")
    hoy = dt.date.today()
    inicio = motor.sumar_meses(dt.date(hoy.year, hoy.month, 1), 1)
    ag = motor.anio_gas(inicio.year, inicio.month)
    par = drg.parametros_motor(list(range(ag, ag + 4)))
    try:
        mercado = dm.congelar_gas(inicio, 48)
    except dm.DatosMercado as err:
        st.warning(f"Curva de OMIP de gas: {err}")
        mercado = {}
    _tablas_parametros(par, mercado, clave="ag_par_vig")


# =================================================================== catálogo
def pagina_catalogo():
    todas = almacen.listar_catalogo(incluir_bajas=True, producto=cat.PRODUCTO)
    if not todas:
        st.info("El catálogo de gas está vacío. Las ofertas se guardan desde «Nuevo análisis» "
                "(gas) → Ofertas → «Guardar en el catálogo de ofertas».")
        return
    nombres = {u["usuario"]: u["nombre"] for u in almacen.listar_usuarios()}
    c1, c2 = st.columns([2, 1])
    coms_ = sorted({r["comercializadora"] for r in todas})
    com = c1.selectbox("Comercializadora", ["Todas"] + coms_, key="agcat_com")
    caducadas = c2.checkbox("Ver ofertas caducadas", False, key="agcat_cad")
    hoy = dt.date.today()
    filas = [r for r in todas if (com == "Todas" or r["comercializadora"] == com)
             and (caducadas or cat.vigente_en(r, hoy))]
    if not filas:
        st.info("No hay ofertas de gas en el catálogo con esos filtros.")
        return
    elegidas = ap._seleccion(tabla_catalogo(filas, nombres=nombres), "agcat_tabla",
                             multiple=False)
    if not elegidas:
        st.caption("Elige una fila para ver su detalle.")
        return
    r = almacen.catalogo(filas[elegidas[0]]["id"])
    o = cat.desde_catalogo(r)
    st.subheader(f"{r['nombre']} · versión {r['version']}")
    st.caption(f"{r['comercializadora']} · {r['modalidad']} · {r['duracion']} meses · alta "
               f"{ap._fecha_hora(r['fecha'])} por {nombres.get(r['usuario'], r['usuario'])}")
    if not cat.vigente_en(r, hoy):
        st.warning("No vigente hoy." if r["estado"] != cat.BAJA else "Dada de baja.")
    cols = columnas_tabla(o.modalidad_efectiva(), o.comun(),
                          motor.n_ventanas(int(o.duracion_meses or 12)))
    st.caption(f"{o.modalidad_efectiva()} · " + " · ".join(
        f"{k}: {v}" for k, v in o.comun().items() if k in ("unidad", "tv_modo", "tf_modo")))
    estilo.tabla_es(pd.DataFrame([{"Tarifa": t, **fila_tabla(p, cols)}
                                  for t, p in sorted(o.precios.items())]),
                    hide_index=True, use_container_width=True)
    usuario = ap._usuario()
    if not (usuario == r["usuario"] or ap._es_admin()):
        st.caption("Solo su autor o un administrador puede cambiarla.")
        return
    with st.expander("Dar de baja o borrar"):
        k = f"agcat_ed_{r['id']}_{r['version']}"
        b1, b2 = st.columns(2)
        baja = r["estado"] == cat.BAJA
        if b1.button("Reactivar" if baja else "Dar de baja", key=k + "b"):
            almacen.estado_catalogo(r["id"], usuario, cat.ACTIVA if baja else cat.BAJA)
            st.rerun()
        seguro = b2.checkbox("Confirmo que quiero borrarla", key=k + "s")
        if b2.button("Borrar", disabled=not seguro, key=k + "x"):
            almacen.borrar_catalogo(r["id"], usuario)
            almacen.registrar_actividad(usuario, MODULO, "Borrado de catálogo", r["nombre"])
            st.rerun()
    st.caption("Para cambiar los precios, cárgala en un análisis de gas, modifícala y vuelve a "
               "guardarla en el catálogo (queda como versión nueva).")
