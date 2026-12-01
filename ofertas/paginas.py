# -*- coding: utf-8 -*-
"""
PAGINAS DE «SOLICITUD DE OFERTAS» de Herramientas GE&PE
=======================================================
Excel de solicitud de ofertas (Resumen + una hoja por suministro) a partir de los datos de
Gemweb: facturas de los ultimos 12 meses, potencias de la ultima factura y datos de la
entidad y del centro, mas las consideraciones de la oferta (tipologias de precio, fechas,
exencion...), comunes a todos los suministros y modificables en cada uno. Usa las funciones
de consulta de gemweb_extractor.paginas; el formato del Excel esta en ofertas/solicitud.py y
el texto del correo en ofertas/correo.py.

Las solicitudes se guardan en la base de datos de la plataforma (almacen) con el Excel, el
texto y los datos del formulario: «Solicitudes guardadas» las lista para todos, con su
seguimiento, y permite cargarlas de nuevo en el formulario (al guardar se crea otra).
"""

import re
from datetime import date, datetime, time

import pandas as pd
import streamlit as st

import almacen
import estilo
import numeros
from gemweb_extractor import paginas as gw
from analisis_ofertas import ayudas
from ofertas import correo
from ofertas import plantilla as pl
from ofertas import solicitud as so

# la registra inicio.py: «Solicitudes guardadas» vuelve a ella al cargar una solicitud
PAGINA_FORMULARIO = None

ESTADOS = ["Preparada", "Enviada", "Ofertas recibidas", "Adjudicada", "Cancelada"]

# columnas de la tabla de datos, en este orden (grupo = division de la entidad en Gemweb,
# razon social = nombre de la entidad, alias = final del nombre del suministro)
COLUMNAS_FICHA = {"grupo": "Cliente/Grupo", "razon": "Razón social", "cif": "CIF",
                  "alias": "Alias", "cups": "CUPS", "direccion": "Dirección de suministro",
                  "tarifa": "Tarifa"}

# tabla de consideraciones de la oferta (una fila por suministro)
# duracion del contrato: tantas alternativas (fechas fin) como se quiera, hasta MAX_PLAZOS
INICIO, DURACION = "Fecha prevista de inicio", "Duración del contrato hasta"
MAX_PLAZOS = 12


def columna_plazo(n: int) -> str:
    """Columna de la tabla de consideraciones de la alternativa de plazo n (1, 2, 3...)."""
    return DURACION if n == 1 else f"{DURACION} {n}"


def columnas_plazo(columnas) -> list:
    """Columnas de plazo (fechas fin) de una fila o tabla, en orden."""
    return sorted((c for c in columnas if str(c).startswith(DURACION)),
                  key=lambda c: int(c[len(DURACION):] or 1))


DURACION2, DURACION3 = columna_plazo(2), columna_plazo(3)
TEMPORADA, EXENCION = "De temporada", "Sujeto a exención de impuesto eléctrico"
GDO, EXCEDENTES = "Incluye GdO", "Compensación de excedentes"
PCT_CONSUMO, PCT_TIPO = "% consumo sujeto a exención", "% tipo de exención"
TIPOLOGIAS = [so.PRECIO_FIJO] + so.PRECIO_INDEXADO
COLUMNAS_CASILLA = TIPOLOGIAS + [TEMPORADA, EXENCION, GDO, EXCEDENTES]

# gas natural: tipologias, particularidades y aspectos tecnicos (clave -> columna)
TIPOLOGIAS_GAS = [so.PRECIO_FIJO] + so.PRECIO_INDEXADO_GAS
GDO_GAS, IEH, PCT_IEH = ("GdO de gas renovable", "Impuesto sobre Hidrocarburos",
                         "% consumo (impuesto)")
COLUMNAS_CASILLA_GAS = TIPOLOGIAS_GAS + [GDO_GAS]
COLUMNAS_TECNICOS = {"qd": "Qd a contratar (kWh/día)", "telemedida": "Telemedida",
                     "termino_fijo": "Término fijo", "presion": "Presión (bar)",
                     "cogeneracion": "Cogeneración", "planta_satelite": "Planta satélite GNL",
                     "dias": "Días de uso a la semana", "interrumpible": "Interrumpible"}
NUMEROS_TECNICOS = ("qd", "presion", "dias")

def _n(n: int) -> str:
    """Sufijo de la clave del control del plazo n ('' el primero, como antes)."""
    return "" if n == 1 else str(n)


# claves de los controles del formulario que se guardan para volver a cargarlo
CLAVES_FORMULARIO = (["sol_ref", "sol_fecha", "sol_gestor", "sol_tel", "sol_email",
                      "sol_producto", "sol_rec_desde", "sol_rec_hasta", "sol_rec_hora",
                      "sol_temporada", "sol_gdo", "sol_excedentes", "sol_exencion",
                      "sol_pct_consumo", "sol_pct_tipo", "sol_inicio", "sol_n_plazos",
                      "sol_plazo_modo", "sol_gdo_gas", "sol_ieh", "sol_pct_ieh"]
                     + ["sol_duracion" + _n(n) for n in range(1, MAX_PLAZOS + 1)]
                     + ["sol_meses" + _n(n) for n in range(1, MAX_PLAZOS + 1)]
                     + ["sol_op_" + o for o in TIPOLOGIAS]
                     + ["sol_opg_" + o for o in TIPOLOGIAS_GAS])


def _nombre_producto(p: str) -> str:
    return "Gas natural" if p == so.GAS else "Electricidad"


# producto con el que se abre la pagina la proxima vez (lo fijan Mi espacio y «Empezar una
# solicitud nueva»; no empieza por «sol_» para que _limpiar_formulario no lo borre)
PRODUCTO_PEDIDO = "solicitud_producto"


def _producto_inicial() -> str:
    """Producto con el que sale el selector: el de la solicitud cargada, el pedido desde otra
    pagina o, si no, electricidad."""
    guardado = st.session_state.get("sol_valores", {}).get("sol_producto")
    if guardado in so.PRODUCTOS:
        return guardado
    cargada = st.session_state.get("sol_cargada")
    if cargada and cargada.get("fichas"):
        return cargada["fichas"][0].get("tipo") or so.ELECTRICIDAD
    pedido = st.session_state.get(PRODUCTO_PEDIDO)
    return pedido if pedido in so.PRODUCTOS else so.ELECTRICIDAD


def selector_producto() -> str:
    """Electricidad | Gas al principio de la pagina. Todo lo de debajo se adapta al producto."""
    productos = list(so.PRODUCTOS)
    if st.session_state.get("sol_producto") not in productos:
        st.session_state.pop("sol_producto", None)
        st.session_state.sol_producto = _producto_inicial()
    producto = st.radio("Producto", productos, key="sol_producto", horizontal=True,
                        format_func=_nombre_producto,
                        help="Una solicitud es de un solo producto. Tras buscar en Gemweb, se "
                             "avisa si los suministros son del otro.")
    # Streamlit olvida el control al cambiar de pagina: asi vuelve con el mismo producto
    st.session_state[PRODUCTO_PEDIDO] = producto
    return producto


def _empezar_nueva():
    """Vacía el formulario conservando el producto elegido."""
    producto = st.session_state.get("sol_producto")
    _limpiar_formulario()
    st.session_state[PRODUCTO_PEDIDO] = producto


def pagina_solicitud_ofertas():
    producto = selector_producto()
    cargada = st.session_state.get("sol_cargada")
    if cargada:
        st.info(f"Solicitud nº {cargada['id']} cargada (Ref. {cargada['ref'] or '—'}, guardada "
                f"por {cargada['usuario']} el {cargada['fecha']}). Cambia lo que necesites; al "
                "guardar eliges si la sobrescribes o la guardas como una versión nueva.")
        st.button("Empezar una solicitud nueva", on_click=_empezar_nueva)
        # la propia solicitud cargada (en la sesion): la plantilla puede cambiar sus fichas
        cargada.setdefault("clave", ("guardada", cargada["id"]))
        seccion_solicitud_ofertas(cargada)
        return

    gas = producto == so.GAS
    st.markdown("Prepara el Excel de **solicitud de ofertas de %s** de varios suministros a la "
                "vez: datos del suministro, %s de su última factura y perfil de consumo de los "
                "últimos 12 meses, sacados de Gemweb. Para usar otros consumos o añadir "
                "suministros que no están en Gemweb, usa la plantilla Excel (aquí abajo o tras "
                "buscar en Gemweb)." % (("gas natural", "caudal diario Qd") if gas else
                                        ("electricidad", "potencias")))
    res = st.session_state.get("solicitud_ofertas")
    if res and res.get("sin_gemweb"):
        st.info("Solicitud con los suministros de la plantilla (sin Gemweb).")
        st.button("Empezar una solicitud nueva", on_click=_empezar_nueva)
        seccion_solicitud_ofertas(res)
        return
    with st.expander("Solicitud sin Gemweb: todos los suministros con la plantilla Excel"):
        st.caption("Para clientes o suministros que no están en Gemweb. Descarga la plantilla "
                   "de %s, rellena los suministros y sus consumos mes a mes y súbela."
                   % _nombre_producto(producto).lower())
        fichas = _subir_plantilla([], [], producto, "sol_pl_inicio_" + producto)
        if fichas:
            st.session_state.solicitud_ofertas = {
                "clave": ("plantilla", len(fichas)), "fichas": fichas, "sin_gemweb": True,
                "producto": producto}
            st.rerun()

    cliente = gw.obtener_cliente()
    st.subheader("1. Suministros")
    cups_list = gw.pedir_cups()
    st.subheader("2. Facturas para el perfil de consumo")
    modo, ini, fin = gw.elegir_periodo()

    st.subheader("3. Datos de Gemweb")
    clave = (tuple(cups_list), modo, ini, fin)
    if st.button("Buscar datos en Gemweb", type="primary", disabled=not cups_list):
        st.session_state.solicitud_ofertas = dict(
            gw.calcular_consumo_periodos(cliente, cups_list, modo, ini, fin, telelecturas=False,
                                         fichas_solicitud=True), clave=clave)
    res = st.session_state.get("solicitud_ofertas")
    if not res or res["clave"] != clave:
        return
    problemas = res["resumen"][res["resumen"]["Estado"] != "OK"]
    if not problemas.empty:
        st.warning("Algunos CUPS no tienen todos los datos:")
        st.dataframe(problemas[["CUPS", "Facturas", "Estado"]], hide_index=True,
                     use_container_width=True)
    seccion_solicitud_ofertas(res)


# ------------------------------------------------------------------- utilidades
def _texto(valor) -> str:
    """Celda de una tabla editada como texto ('' si vacia; fechas dd/mm/aaaa)."""
    if valor is None or valor is pd.NaT or (isinstance(valor, float) and pd.isna(valor)):
        return ""
    if hasattr(valor, "strftime"):
        return valor.strftime("%d/%m/%Y")
    return str(valor).strip()


def _fecha(texto):
    return datetime.strptime(texto, "%d/%m/%Y").date()


def _editable(v) -> str:
    """Número de una celda editable como texto con coma (sin punto de miles, para que al
    leerlo no haya duda: «1234,5»); None si está vacía."""
    return numeros.texto(v, miles=False) or None


def _pct_inicial(clave):
    """Valor guardado de una casilla de porcentaje (número; las solicitudes nuevas lo guardan
    como texto con coma)."""
    return numeros.leer(_valor(clave, None)["value"])


def _valor(clave, defecto):
    """value= de un control: el de la solicitud cargada si la hay, si no el de por defecto.
    Siempre el mismo en cada recarga (si cambiara, Streamlit reiniciaria el control)."""
    return {"value": st.session_state.get("sol_valores", {}).get(clave, defecto)}


def _indice(clave, opciones, defecto):
    """index= de un desplegable, como _valor (si lo guardado ya no es una opcion, el de por
    defecto)."""
    valor = st.session_state.get("sol_valores", {}).get(clave, defecto)
    return {"index": opciones.index(valor if valor in opciones else defecto)}


def _si(valor) -> bool:
    """Casilla de una tabla editada (vacia = no)."""
    return _texto(valor) != "" and bool(valor)


def codificar(valor):
    """Valor de un control a JSON (fechas y horas marcadas para poder leerlas despues)."""
    if isinstance(valor, datetime):
        valor = valor.date()
    if isinstance(valor, date):
        return {"fecha": valor.isoformat()}
    if isinstance(valor, time):
        return {"hora": valor.strftime("%H:%M")}
    return valor


def decodificar(valor):
    if isinstance(valor, dict) and "fecha" in valor:
        return date.fromisoformat(valor["fecha"])
    if isinstance(valor, dict) and "hora" in valor:
        return datetime.strptime(valor["hora"], "%H:%M").time()
    return valor


def _limpiar_formulario():
    for k in [k for k in st.session_state if str(k).startswith("sol_")]:
        del st.session_state[k]
    if (st.session_state.get("solicitud_ofertas") or {}).get("sin_gemweb"):
        del st.session_state["solicitud_ofertas"]


# ------------------------------------------------------------------- plantilla
def _subir_plantilla(fichas, cups_sin_ficha, producto, clave):
    """Descarga de la plantilla (prellenada con las fichas) y subida de la rellena. Devuelve
    las fichas nuevas al pulsar «Aplicar plantilla» (None mientras tanto)."""
    gas = producto == so.GAS
    estilo.boton_descarga(
        "Solicitud de ofertas", st, "Descargar plantilla (Excel)",
        data=pl.plantilla_excel(fichas, cups_sin_ficha, producto),
        file_name="plantilla_solicitud_%s.xlsx" % ("gas" if gas else "electricidad"),
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=clave + "_descargar")
    subida = st.file_uploader("Plantilla rellena", type=["xlsx"], key=clave + "_fichero")
    if not subida:
        return None
    leido = pl.leer_plantilla(subida.getvalue(), producto)
    errores = leido[2] + pl.errores_de_manuales(leido[0], leido[1], fichas, gas)
    if errores:
        st.error("Corrige la plantilla y vuelve a subirla:\n" + "\n".join(
            "- " + e for e in errores))
        return None
    nuevas, cambios = pl.aplicar_plantilla(fichas, leido, producto)
    st.markdown("**Así quedarían los suministros**")
    estilo.tabla_es(pd.DataFrame(cambios), hide_index=True, use_container_width=True,
                    formatos={c: 0 for c in ("Consumo Gemweb (kWh)", "Consumo nuevo (kWh)")})
    if st.button("Aplicar plantilla", type="primary", key=clave + "_aplicar"):
        st.session_state.pop(clave + "_fichero", None)
        return nuevas
    return None


def bloque_plantilla(res: dict) -> None:
    """Desplegable para cambiar consumos o añadir suministros con la plantilla. Cambia las
    fichas de res (la solicitud en la sesion) y su version, para que las tablas se rehagan."""
    fichas = res.get("fichas") or []
    con_ficha = {f["cups"] for f in fichas}
    resumen = res.get("resumen")
    sin_ficha = [c for c in (list(resumen["CUPS"]) if resumen is not None else [])
                 if c not in con_ficha]
    with st.expander("Cambiar consumos o añadir suministros (plantilla Excel)",
                     expanded=not fichas):
        if sin_ficha:
            st.caption("Gemweb no ha encontrado: %s. Van en la plantilla para que los "
                       "rellenes." % ", ".join(sin_ficha))
        st.caption("La plantilla sale con los datos y el consumo mes a mes de cada suministro. "
                   "Cambia lo que quieras (lo que dejes igual se queda) o añade suministros que "
                   "no están en Gemweb, y súbela.")
        # la plantilla, en el formato del producto elegido al principio de la pagina
        producto = st.session_state.get("sol_producto") or so.ELECTRICIDAD
        nuevas = _subir_plantilla(fichas, sin_ficha, producto,
                                  "sol_pl_%d_%s" % (hash(res["clave"]), producto))
        if nuevas is not None:
            res.setdefault("fichas_gemweb", fichas)
            res["fichas"] = nuevas
            res["version"] = res.get("version", 0) + 1
            st.rerun()
        if res.get("fichas_gemweb") is not None and not res.get("sin_gemweb") and st.button(
                "Volver a los datos sin plantilla", key="sol_pl_volver"):
            res["fichas"] = res.pop("fichas_gemweb")
            res["version"] = res.get("version", 0) + 1
            st.rerun()


# ------------------------------------------------------------------- consideraciones
def consideraciones_de(fila) -> dict:
    """Consideraciones de la oferta de un suministro a partir de su fila de la tabla."""
    exento = bool(fila[EXENCION])
    return {"fijo": bool(fila[so.PRECIO_FIJO]),
            "indexado": [o for o in so.PRECIO_INDEXADO if bool(fila[o])],
            "inicio": _texto(fila[INICIO]), "duraciones": _duraciones(fila),
            "temporada": bool(fila[TEMPORADA]),
            "gdo": bool(fila[GDO]), "excedentes": bool(fila[EXCEDENTES]),
            "exencion": exento,
            "pct_consumo_exento": numeros.leer(fila[PCT_CONSUMO]) if exento else None,
            "pct_tipo_exencion": numeros.leer(fila[PCT_TIPO]) if exento else None}


def _duraciones(fila) -> list:
    """Fechas fin de las columnas de plazo de una fila (con '' en las vacias, para que cada
    alternativa siga en su columna al volver a cargarla)."""
    return [_texto(fila[col]) for col in columnas_plazo(fila.keys())]


def _fechas_de(c: dict, n_plazos: int) -> dict:
    """Columnas de inicio y de plazo de una fila a partir de lo guardado (las solicitudes
    antiguas tenian las claves fijas duracion, duracion2 y duracion3)."""
    lista = (list(c["duraciones"]) if c.get("duraciones") is not None
             else [c.get(k) or "" for k in ("duracion", "duracion2", "duracion3")])
    lista += [""] * (n_plazos - len(lista))
    fila = {INICIO: _fecha(c["inicio"]) if c.get("inicio") else None}
    fila.update({columna_plazo(n + 1): _fecha(d) if d else None for n, d in enumerate(lista)})
    return fila


def fila_de(c: dict, n_plazos: int = 1) -> dict:
    """Lo contrario de consideraciones_de: fila de la tabla a partir de lo guardado."""
    fila = {so.PRECIO_FIJO: c.get("fijo", True)}
    fila.update({o: o in (c.get("indexado") or []) for o in so.PRECIO_INDEXADO})
    fila.update(_fechas_de(c, n_plazos))
    fila.update({TEMPORADA: bool(c.get("temporada")), GDO: bool(c.get("gdo")),
                 EXCEDENTES: bool(c.get("excedentes")), EXENCION: bool(c.get("exencion")),
                 PCT_CONSUMO: c.get("pct_consumo_exento"), PCT_TIPO: c.get("pct_tipo_exencion")})
    return fila


def consideraciones_de_gas(fila) -> dict:
    """Gas: consideraciones de la oferta de un suministro a partir de su fila de la tabla."""
    return {"fijo": _si(fila[so.PRECIO_FIJO]),
            "indexado": [o for o in so.PRECIO_INDEXADO_GAS if _si(fila[o])],
            "inicio": _texto(fila[INICIO]), "duraciones": _duraciones(fila),
            "temporada": False, "gdo": _si(fila[GDO_GAS]),
            "ieh": _texto(fila[IEH]) or so.IEH_REDUCIDO,
            "pct_ieh": numeros.leer(fila[PCT_IEH])}


def fila_de_gas(c: dict, n_plazos: int = 1) -> dict:
    """Lo contrario de consideraciones_de_gas."""
    fila = {so.PRECIO_FIJO: c.get("fijo", True)}
    fila.update({o: o in (c.get("indexado") or []) for o in so.PRECIO_INDEXADO_GAS})
    fila.update(_fechas_de(c, n_plazos))
    fila.update({GDO_GAS: bool(c.get("gdo")), IEH: c.get("ieh") or so.IEH_REDUCIDO,
                 PCT_IEH: c.get("pct_ieh")})
    return fila


# ------------------------------------------------------------------- aspectos tecnicos (gas)
def tabla_tecnicos(fichas: list) -> pd.DataFrame:
    """Una fila por suministro de gas con sus aspectos tecnicos, para editarla."""
    filas = []
    for f in fichas:
        consumo = so.consumo_anual(f)
        t = f.get("tecnicos") or so.tecnicos_por_defecto(consumo)
        filas.append(dict({"CUPS": f["cups"], "Tarifa": so.tarifa_gas(f.get("tarifa")),
                           "Consumo anual kWh": round(consumo)},
                          **{col: t.get(k) for k, col in COLUMNAS_TECNICOS.items()}))
    tabla = pd.DataFrame(filas)
    for k in ("qd", "presion"):                 # decimales con coma (texto)
        tabla[COLUMNAS_TECNICOS[k]] = [_editable(v) for v in tabla[COLUMNAS_TECNICOS[k]]]
    tabla[COLUMNAS_TECNICOS["dias"]] = pd.to_numeric(tabla[COLUMNAS_TECNICOS["dias"]])
    tabla["Consumo anual kWh"] = [numeros.fijo(v, 0) for v in tabla["Consumo anual kWh"]]
    return tabla


def tecnicos_de(fila) -> dict:
    """Aspectos tecnicos de un suministro a partir de su fila de la tabla."""
    t = {}
    for k, col in COLUMNAS_TECNICOS.items():
        valor = fila[col]
        if k in NUMEROS_TECNICOS:
            t[k] = numeros.leer(valor)
        elif k == "termino_fijo":
            t[k] = _texto(valor) or so.CUOTA_FIJA
        else:
            t[k] = _si(valor)
    if t["dias"] is not None:
        t["dias"] = int(t["dias"])
    return t


def editor_tecnicos(fichas: list, clave) -> list:
    """Tabla editable de aspectos tecnicos (gas) y lo obligatorio aplicado: [tecnicos]."""
    with st.expander("Aspectos técnicos de cada suministro (gas)", expanded=True):
        st.caption("Tarifa, consumo y Qd (de la última factura) salen de Gemweb. La telemedida, "
                   "la presión, la cogeneración y la planta satélite no están en Gemweb: "
                   "revísalos.")
        st.caption("**Término fijo** del peaje: **Cuota fija** = un importe fijo al mes por "
                   "suministro, que no depende del caudal (lo habitual sin telemedida). "
                   "**Variable** = se paga según el caudal diario contratado (Qd) y los excesos "
                   "sobre él; necesita telemedida. Con más de 5 GWh/año la telemedida es "
                   "obligatoria (Orden IET/2446/2013) y el término fijo es siempre variable.")
        cols = COLUMNAS_TECNICOS
        editada = st.data_editor(
            tabla_tecnicos(fichas), hide_index=True, use_container_width=True,
            disabled=["CUPS", "Tarifa", "Consumo anual kWh"],
            column_config={
                cols["qd"]: st.column_config.TextColumn(help="Con coma decimal"),
                cols["presion"]: st.column_config.TextColumn(help="Con coma decimal"),
                cols["dias"]: st.column_config.NumberColumn(min_value=1, max_value=7, step=1),
                cols["termino_fijo"]: st.column_config.SelectboxColumn(
                    options=[so.CUOTA_FIJA, so.VARIABLE], required=True),
                **{cols[k]: st.column_config.CheckboxColumn() for k in (
                    "telemedida", "cogeneracion", "planta_satelite", "interrumpible")}},
            key="sol_tecnicos_%d" % hash(clave))
    tecnicos, corregidos = [], []
    for f, (_, fila) in zip(fichas, editada.iterrows()):
        t, cambios = so.reglas_tecnicas(tecnicos_de(fila), so.consumo_anual(f))
        tecnicos.append(t)
        if cambios:
            corregidos.append(f"{f['cups']}: {', '.join(cambios)}")
    if corregidos:
        st.info("Se ha aplicado lo obligatorio con más de 5 GWh/año: " + "; ".join(corregidos))
    return tecnicos


def consideraciones_comunes() -> dict:
    """Selecciones para todos los suministros, con la disposicion del formulario de ofertas."""
    st.markdown("#### Consideraciones de la oferta")
    st.caption("Lo que elijas aquí se aplica a todos los suministros. Debajo puedes cambiarlo en "
               "los que necesiten otra cosa.")
    comun = {}
    c_tipo, c_part = st.columns(2)
    with c_tipo:
        st.markdown("**Tipología de precios**")
        for o in TIPOLOGIAS:
            clave = "sol_op_" + o
            comun[o] = st.checkbox(o, key=clave, **_valor(clave, o == so.PRECIO_FIJO),
                                   help=("Binómica en DH2 para la 2.0TD y en DH6 para la 3.0TD "
                                         "y las 6.xTD: un precio fijo de energía por periodo."
                                         if o == so.PRECIO_FIJO else ayudas.TIPOLOGIAS.get(o)))
    with c_part:
        st.markdown("**Particularidades**")
        comun[TEMPORADA] = st.checkbox(TEMPORADA, key="sol_temporada",
                                       **_valor("sol_temporada", False),
                                       help="Sin marcar, el contrato es anual.")
        comun[GDO] = st.checkbox("Incluye garantías de origen (GdO)", key="sol_gdo",
                                 **_valor("sol_gdo", False), help=ayudas.AYUDA["sol_gdo"])
        comun[EXCEDENTES] = st.checkbox(EXCEDENTES, key="sol_excedentes",
                                        **_valor("sol_excedentes", False))
        comun[EXENCION] = st.checkbox(EXENCION, key="sol_exencion",
                                      **_valor("sol_exencion", False),
                                      help=ayudas.AYUDA["sol_exencion"])
        p1, p2 = st.columns(2)
        comun[PCT_CONSUMO] = estilo.casilla_decimal(
            p1, "Porcentaje de consumo sujeto a exención (%)", _pct_inicial("sol_pct_consumo"),
            "sol_pct_consumo", minimo=0, maximo=100, disabled=not comun[EXENCION],
            help="Parte del consumo con derecho a la exención o reducción (100 % si es todo).")
        comun[PCT_TIPO] = estilo.casilla_decimal(
            p2, "Porcentaje tipo de exención (%)", _pct_inicial("sol_pct_tipo"), "sol_pct_tipo",
            minimo=0, maximo=100, disabled=not comun[EXENCION],
            help="Porcentaje de la exención: 85 % (reducción del art. 98.1) o 100 % "
                 "(exención total).")
    return _fechas_comunes(comun)


def consideraciones_comunes_gas() -> dict:
    """Gas: tipologias (cada indexada sin y con coberturas), GdO de gas renovable e Impuesto
    sobre Hidrocarburos, para todos los suministros."""
    st.markdown("#### Consideraciones de la oferta")
    st.caption("Lo que elijas aquí se aplica a todos los suministros. Debajo puedes cambiarlo en "
               "los que necesiten otra cosa.")
    comun = {}
    c_tipo, c_part = st.columns(2)
    with c_tipo:
        st.markdown("**Tipología de precios**")
        for o in TIPOLOGIAS_GAS:
            clave = "sol_opg_" + o
            comun[o] = st.checkbox(o, key=clave, **_valor(clave, o == so.PRECIO_FIJO),
                                   help=("La comercializadora permite fijar el precio de parte "
                                         "del consumo durante el contrato (coberturas)."
                                         if o.endswith(so.CON_COBERTURAS) else None))
    with c_part:
        st.markdown("**Particularidades**")
        comun[GDO_GAS] = st.checkbox("Incluye garantías de origen de gas renovable",
                                     key="sol_gdo_gas", **_valor("sol_gdo_gas", False))
        comun[IEH] = st.selectbox(
            IEH, so.TIPOS_IEH, key="sol_ieh", **_indice("sol_ieh", so.TIPOS_IEH, so.IEH_REDUCIDO),
            help="Reducido (epígrafe 1.10.2): usos profesionales, sin cogeneración ni generación "
                 "eléctrica. General (1.10.1): el resto. Exento: generación eléctrica o "
                 "cogeneración con autorización de Hacienda, reducción química o usos no "
                 "combustibles (Ley 38/1992, art. 51).")
        comun[PCT_IEH] = estilo.casilla_decimal(
            st, "Porcentaje del consumo al que se aplica (%)", _pct_inicial("sol_pct_ieh"),
            "sol_pct_ieh", minimo=0, maximo=100,
            help="Solo si no se aplica a todo el consumo: usos mixtos (art. 50.4) o una parte "
                 "exenta. Vacío = todo el consumo.")
    return _fechas_comunes(comun)


MODOS_PLAZO = ["Meses desde el inicio", "Fecha fin"]


def _plazos_guardados() -> int:
    """Alternativas de plazo de la solicitud cargada (las antiguas tenian tres)."""
    valores = st.session_state.get("sol_valores", {})
    if valores.get("sol_n_plazos"):
        return int(valores["sol_n_plazos"])
    return 3 if "sol_duracion" in valores else 1


def _fechas_comunes(comun: dict) -> dict:
    """Fecha prevista de inicio y las alternativas de duracion, tantas como se quiera, en meses
    o con fecha fin (comun a electricidad y gas). Se guardan como fechas fin."""
    c_ini, c_num, c_modo = st.columns([1, 1, 1.4])
    comun[INICIO] = c_ini.date_input("Fecha prevista de inicio del contrato",
                                     format="DD-MM-YYYY", key="sol_inicio",
                                     **_valor("sol_inicio", None))
    n_plazos = int(c_num.number_input(
        "Alternativas de duración", min_value=1, max_value=MAX_PLAZOS, step=1,
        key="sol_n_plazos", **_valor("sol_n_plazos", _plazos_guardados()),
        help="Cuántos plazos distintos se piden (12, 18, 24, 33 meses…). Cada uno es una "
             "alternativa de duración para la oferta."))
    guardado = st.session_state.get("sol_valores", {})
    # las solicitudes antiguas se hicieron con fechas fin
    defecto = MODOS_PLAZO[1] if ("sol_duracion" in guardado
                                 and "sol_plazo_modo" not in guardado) else MODOS_PLAZO[0]
    modo = c_modo.radio("Indicar la duración en", MODOS_PLAZO, horizontal=True,
                        key="sol_plazo_modo", **_indice("sol_plazo_modo", MODOS_PLAZO, defecto),
                        help=ayudas.AYUDA["sol_duracion"])
    inicio = comun[INICIO]
    if modo == MODOS_PLAZO[0] and not inicio:
        st.info("Para indicar la duración en meses, elige antes la fecha prevista de inicio.")
    columnas = st.columns(min(n_plazos, 4))
    for n in range(1, n_plazos + 1):
        col = columnas[(n - 1) % len(columnas)]
        etiqueta = "Duración" + (f" {n}" if n_plazos > 1 else "")
        if modo == MODOS_PLAZO[0]:
            meses = col.number_input(f"{etiqueta} (meses)", min_value=1, max_value=240, step=1,
                                     key="sol_meses" + _n(n), **_valor("sol_meses" + _n(n), None))
            fin = so.fin_por_meses(inicio, meses) if meses and inicio else None
            if fin:
                col.caption(f"Hasta el {fin:%d-%m-%Y}")
        else:
            fin = col.date_input(f"{etiqueta}: hasta", format="DD-MM-YYYY",
                                 key="sol_duracion" + _n(n),
                                 **_valor("sol_duracion" + _n(n), None))
            meses = so.meses_de_plazo(inicio.strftime("%d/%m/%Y") if inicio else None,
                                      fin.strftime("%d/%m/%Y") if fin else None)
            if meses:
                col.caption(f"{meses} meses")
        comun[columna_plazo(n)] = fin
    return comun


def tabla_consideraciones(fichas: list, comun: dict, guardado: dict = None,
                          gas: bool = False) -> pd.DataFrame:
    """Una fila por suministro con las selecciones comunes, para editarla. Si es una solicitud
    guardada y lo comun no ha cambiado desde entonces, con lo que tenia cada suministro."""
    usar_guardado = guardado is not None and guardado == comun
    de_guardado = fila_de_gas if gas else fila_de
    n_plazos = len(columnas_plazo(comun))
    tabla = pd.DataFrame([dict({"CUPS": f["cups"], "Alias": f.get("alias", "")},
                               **(de_guardado(f["consideraciones"], n_plazos)
                                  if usar_guardado and f.get("consideraciones") else comun))
                          for f in fichas])
    for col in [INICIO] + columnas_plazo(tabla.columns):
        tabla[col] = pd.to_datetime(tabla[col])
    for col in (PCT_IEH,) if gas else (PCT_CONSUMO, PCT_TIPO):
        tabla[col] = [_editable(numeros.leer(v)) for v in tabla[col]]
    return tabla


# ------------------------------------------------------------------- formulario
def seccion_solicitud_ofertas(res: dict) -> None:
    """Cabecera, tablas revisables de los suministros y botones de descarga, texto del correo
    y guardado."""
    st.subheader("4. Solicitud de ofertas")
    bloque_plantilla(res)
    fichas = res.get("fichas") or []
    if not fichas:
        st.warning("No se ha encontrado ningún suministro en Gemweb. Puedes añadirlos con la "
                   "plantilla de aquí arriba.")
        return
    # las tablas se rehacen al aplicar la plantilla (nueva version)
    clave_tablas = (res["clave"], res.get("version", 0))
    st.caption("Excel con el formato de GE&PE: una hoja «Resumen» y otra por suministro con sus "
               "datos, las potencias de su última factura (en gas, los aspectos técnicos), el "
               "perfil de consumo de los últimos 12 meses (cada factura mensual en el mes con "
               "más días suyos; las bimestrales, trimestrales… repartidas entre sus meses según "
               "sus días) y las consideraciones de la oferta.")
    # producto de cada suministro segun Gemweb (las solicitudes antiguas, de electricidad)
    tipos = [f.get("tipo") or so.ELECTRICIDAD for f in fichas]
    if len(set(tipos)) > 1:
        por_tipo = {t: [f["cups"] for f, ti in zip(fichas, tipos) if ti == t] for t in set(tipos)}
        st.error("Hay CUPS de gas y de electricidad. Haz una solicitud para cada producto. "
                 f"Gas: {', '.join(por_tipo[so.GAS])}. Electricidad: "
                 f"{', '.join(por_tipo[so.ELECTRICIDAD])}.")
        return
    usuario = st.session_state.get("usuario") or {}
    c1, c2, c3 = st.columns(3)
    with c1:
        ref = st.text_input("Ref.", key="sol_ref", **_valor("sol_ref", ""))
        fecha = st.date_input("Fecha", format="DD-MM-YYYY", key="sol_fecha",
                              **_valor("sol_fecha", date.today()))
    with c2:
        gestor = st.text_input("Gestor de cuenta", key="sol_gestor",
                               **_valor("sol_gestor", usuario.get("nombre", "")))
        telefono = st.text_input("Teléfono", key="sol_tel",
                                 **_valor("sol_tel", so.TELEFONO_GEYPE))
    with c3:
        email = st.text_input("Email", key="sol_email",
                              help="El del usuario conectado. Si sale vacío, un administrador "
                                   "puede añadirlo en Administración → Usuarios.",
                              **_valor("sol_email", usuario.get("email") or ""))
    # el producto se elige al principio de la pagina (selector_producto)
    producto = st.session_state.get("sol_producto") or so.ELECTRICIDAD
    if producto != tipos[0]:
        a1, a2 = st.columns([3, 1], vertical_alignment="center")
        a1.warning(f"Según Gemweb, estos suministros son de {_nombre_producto(tipos[0]).lower()}"
                   f" y la solicitud es de {_nombre_producto(producto).lower()}. Comprueba el "
                   "producto.")
        a2.button(f"Cambiar a {_nombre_producto(tipos[0]).lower()}", key="sol_cambiar_producto",
                  on_click=lambda: st.session_state.update(sol_producto=tipos[0]))
    gas = producto == so.GAS
    st.markdown("**Periodo para la recepción de las ofertas**")
    c1, c2, c3 = st.columns(3)
    desde = c1.date_input("Desde", format="DD-MM-YYYY", key="sol_rec_desde",
                          **_valor("sol_rec_desde", date.today()))
    hasta = c2.date_input("Hasta (fecha límite)", format="DD-MM-YYYY", key="sol_rec_hasta",
                          **_valor("sol_rec_hasta", None), help=ayudas.AYUDA["sol_recepcion"])
    hora = c3.time_input("Hora límite", key="sol_rec_hora", step=900,
                         **_valor("sol_rec_hora", time(12, 0)))
    if desde and hasta and hasta < desde:
        st.warning("La fecha límite de recepción es anterior a la de inicio.")

    st.caption("Revisa los datos de cada suministro (salen de Gemweb o de la plantilla).")
    tabla = pd.DataFrame([{v: f.get(k, "") for k, v in COLUMNAS_FICHA.items()} for f in fichas])
    editada = st.data_editor(tabla, hide_index=True, use_container_width=True,
                             disabled=["CUPS"], key="sol_tabla_%d" % hash(clave_tablas))
    potencias, tecnicos = None, []
    if gas:
        tecnicos = editor_tecnicos(fichas, clave_tablas)
    else:
        with st.expander("Potencias que se usarán (última factura de cada suministro)"):
            st.caption("Salen de la última factura; cámbialas si hay que pedir otras (kW).")
            potencias = st.data_editor(
                pd.DataFrame([dict({"CUPS": f["cups"], "Última factura": f.get("ultima_factura")},
                                   **{p: _editable(f["potencias"][n])
                                      for n, p in enumerate(so.PERIODOS)})
                              for f in fichas]),
                hide_index=True, use_container_width=True, disabled=["CUPS", "Última factura"],
                column_config={p: st.column_config.TextColumn(help="kW, con coma decimal")
                               for p in so.PERIODOS},
                key="sol_potencias_%d" % hash(clave_tablas))
    with st.expander("Consumo anual de cada suministro"):
        estilo.tabla_es(pd.DataFrame([{
            "CUPS": f["cups"], "Alias": f.get("alias") or "",
            "Consumo anual (kWh)": round(so.consumo_anual(f)),
            "De dónde sale el consumo": pl.origen_consumo(f)} for f in fichas]),
            hide_index=True, use_container_width=True, formatos={"Consumo anual (kWh)": 0})
    for f in fichas:
        if f.get("aviso"):
            # solo es un problema si las facturas cubren mas de un año (dias repetidos)
            (st.warning if f.get("aviso_grave", True) else st.info)(
                f"{f['cups']}: {f['aviso'][0].upper()}{f['aviso'][1:]}")

    comun = consideraciones_comunes_gas() if gas else consideraciones_comunes()
    st.caption("Consideraciones de cada suministro: salen con lo elegido arriba. Si después "
               "cambias algo de arriba, esta tabla vuelve a empezar con ello.")
    columnas = {c: st.column_config.DateColumn(format="DD-MM-YYYY")
                for c in [INICIO] + columnas_plazo(comun)}
    columnas.update({c: st.column_config.TextColumn(help="Porcentaje (0 a 100) con coma "
                                                         "decimal")
                     for c in ((PCT_IEH,) if gas else (PCT_CONSUMO, PCT_TIPO))})
    columnas.update({c: st.column_config.CheckboxColumn()
                     for c in (COLUMNAS_CASILLA_GAS if gas else COLUMNAS_CASILLA)})
    tabla_c = tabla_consideraciones(fichas, comun, res.get("comun"), gas)
    if gas:
        columnas[IEH] = st.column_config.SelectboxColumn(options=so.TIPOS_IEH, required=True)
        # con cogeneracion no cabe el tipo reducido: se propone la exencion
        tabla_c[IEH] = [so.ieh_valido(v, t["cogeneracion"]) for v, t in zip(tabla_c[IEH],
                                                                             tecnicos)]
    editada_c = st.data_editor(
        tabla_c, hide_index=True, use_container_width=True, disabled=["CUPS", "Alias"],
        column_config=columnas,
        key="sol_consid_%d_%d" % (hash(clave_tablas), hash(repr(
            (producto, sorted(comun.items()), [t["cogeneracion"] for t in tecnicos])))))

    inversa = {v: k for k, v in COLUMNAS_FICHA.items()}
    suministros, sin_reducido = [], []
    filas_p = potencias.iterrows() if potencias is not None else ((None, None) for _ in fichas)
    for n, (f, (_, fila), (_, fila_c), (_, fila_p)) in enumerate(zip(
            fichas, editada.iterrows(), editada_c.iterrows(), filas_p)):
        s = dict(f, **{inversa[col]: _texto(valor) for col, valor in fila.items()})
        if gas:
            s["tecnicos"] = tecnicos[n]
            s["consideraciones"] = c = consideraciones_de_gas(fila_c)
            ieh = so.ieh_valido(c["ieh"], s["tecnicos"]["cogeneracion"])
            if ieh != c["ieh"]:
                c["ieh"] = ieh
                sin_reducido.append(s["cups"])
        else:
            s["potencias"] = [numeros.leer(fila_p[p]) for p in so.PERIODOS]
            s["consideraciones"] = consideraciones_de(fila_c)
        s["fecha_inicio"] = s["consideraciones"]["inicio"]
        suministros.append(s)
    if sin_reducido:
        st.warning("Con cogeneración no cabe el tipo reducido del Impuesto sobre Hidrocarburos "
                   "(epígrafe 1.10.2): se pide «Exento» en " + ", ".join(sin_reducido)
                   + ". Cámbialo a «Tipo general» si no tiene autorización de exención.")
    avisos = [f"{s['cups']}: {a}" for s in suministros if gas for a in so.avisos_gas(s)]
    if avisos:
        st.warning("Revisa:\n" + "\n".join(f"- {a}" for a in avisos))
    plazos = [s["cups"] for s in suministros if s["consideraciones"]["inicio"] and any(
        _fecha(d) <= _fecha(s["consideraciones"]["inicio"])
        for d in so.plazos(s["consideraciones"]))]
    if plazos:
        st.warning("La duración del contrato termina antes de la fecha de inicio en: "
                   + ", ".join(plazos))
    sin_plazo = [s["cups"] for s in suministros
                 if not so.plazos(s["consideraciones"])]
    if sin_plazo:
        st.info("Falta al menos una fecha fin de duración del contrato en: "
                + ", ".join(sin_plazo))

    cabecera = {"ref": ref, "fecha": fecha.strftime("%d/%m/%Y") if fecha else "",
                "gestor": gestor, "telefono": telefono, "email": email,
                "producto": so.PRODUCTOS[producto], "producto_tipo": producto,
                "recepcion_desde": desde.strftime("%d/%m/%Y") if desde else "",
                "recepcion_hasta": hasta.strftime("%d/%m/%Y") if hasta else "",
                "recepcion_hora": hora.strftime("%H:%M") if hora else ""}
    if not hasta:
        st.info("Elige la fecha límite de recepción de ofertas (arriba, en «Periodo para la "
                "recepción de las ofertas») para poder descargar, ver el texto y guardar.")
    listo = bool(hasta) and not sin_plazo
    excel = so.excel_solicitud(cabecera, suministros) if listo else b""
    texto = correo.texto_correo(cabecera, suministros) if listo else ""
    nombre = "solicitud_ofertas_%s.xlsx" % (re.sub(r"[^\w-]", "_", ref) if ref else
                                             date.today().strftime("%d%m%Y"))
    b1, b2, b3 = st.columns(3)
    estilo.boton_descarga("Solicitud de ofertas", b1, "Descargar solicitud de ofertas",
                          data=excel, file_name=nombre,
                          disabled=not listo,
                          mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                          type="primary")
    if b2.button("Texto para el correo a las comercializadoras", disabled=not listo):
        st.session_state.sol_ver_correo = True
    cargada = st.session_state.get("sol_cargada")
    nueva = None
    if cargada:
        como = st.radio("Al guardar", [f"Sobrescribir la solicitud nº {cargada['id']}",
                                       "Guardar como una versión nueva"],
                        key="sol_como_guardar", horizontal=True)
        if como.startswith("Guardar como"):
            if "sol_ref_version" not in st.session_state:
                st.session_state.sol_ref_version = f"{ref} (v2)" if ref else ""
            nueva = st.text_input("Ref. de la versión nueva", key="sol_ref_version").strip()
    if b3.button("Guardar solicitud" if not cargada or nueva is not None else
                 f"Guardar los cambios (nº {cargada['id']})", disabled=not listo,
                 help="Guarda el Excel, el texto del correo y todos los datos en el ordenador "
                      "de la plataforma. Se consultan en «Solicitudes de ofertas guardadas»."):
        if cargada and nueva is None:
            id_sol = guardar(cabecera, comun, suministros, excel, texto,
                             usuario.get("usuario", ""), sobrescribir=cargada["id"])
        else:
            if nueva is not None:
                cabecera = dict(cabecera, ref=nueva)
            id_sol = guardar(cabecera, comun, suministros, excel, texto,
                             usuario.get("usuario", ""))
            if cargada:
                cargada.update(id=id_sol, ref=cabecera.get("ref"))
        st.session_state.sol_guardada = id_sol
    if st.session_state.get("sol_guardada"):
        st.success(f"Solicitud guardada con el nº {st.session_state.sol_guardada}. Está en "
                   "«Estudios de electricidad y gas → Solicitudes de ofertas guardadas».")
    if listo and st.session_state.get("sol_ver_correo"):
        st.markdown("#### Texto para el correo")
        st.caption("Cópialo con el botón de la esquina del recuadro y pégalo en el correo. Se "
                   "actualiza solo si cambias algo de arriba.")
        st.code(texto, language=None, wrap_lines=True)


def cliente_de(suministros: list) -> str:
    grupos = list(dict.fromkeys(s.get("grupo") for s in suministros if s.get("grupo")))
    razones = list(dict.fromkeys(s.get("razon") for s in suministros if s.get("razon")))
    return ", ".join(grupos or razones)


def guardar(cabecera, comun, suministros, excel, texto, usuario, sobrescribir=None) -> int:
    resumen = {"ref": cabecera.get("ref"), "cliente": cliente_de(suministros),
               "cups": [s["cups"] for s in suministros],
               "consumo": round(sum(so.consumo_anual(s) for s in suministros)),
               "recepcion_desde": cabecera.get("recepcion_desde"),
               "recepcion_hasta": " ".join(x for x in (cabecera.get("recepcion_hasta"),
                                                       cabecera.get("recepcion_hora")) if x)}
    datos = {"formulario": {k: codificar(st.session_state[k]) for k in CLAVES_FORMULARIO
                            if k in st.session_state},
             "comun": {k: codificar(v) for k, v in comun.items()},
             "cabecera": cabecera, "suministros": suministros}
    if sobrescribir:
        almacen.actualizar_solicitud(sobrescribir, usuario, resumen, datos, texto, excel)
        return sobrescribir
    return almacen.guardar_solicitud(usuario, resumen, datos, texto, excel)


# ------------------------------------------------------------------- guardadas
def cargar_en_formulario(sol: dict) -> None:
    """Deja la solicitud guardada lista en el formulario (sus controles y sus suministros)."""
    _limpiar_formulario()
    datos = sol["datos"]
    st.session_state.sol_valores = {k: decodificar(v)
                                    for k, v in datos.get("formulario", {}).items()}
    fichas = []
    for s in datos["suministros"]:
        s = dict(s)
        s["perfil"] = {int(m): v for m, v in (s.get("perfil") or {}).items()}
        if s.get("perfil_gas"):
            s["perfil_gas"] = {int(m): v for m, v in s["perfil_gas"].items()}
        fichas.append(s)
    st.session_state.sol_cargada = {
        "id": sol["id"], "ref": sol.get("ref"), "usuario": sol.get("usuario"),
        "fecha": _fecha_hora(sol.get("fecha")), "fichas": fichas,
        "comun": {k: decodificar(v) for k, v in datos.get("comun", {}).items()}}


def _fecha_hora(iso: str) -> str:
    return datetime.fromisoformat(iso).strftime("%d-%m-%Y %H:%M") if iso else ""


TODOS = "Todos"


def producto_guardada(s: dict) -> str:
    """Producto de una solicitud guardada (las de antes de haber gas, electricidad)."""
    return so.GAS if s.get("producto") == so.GAS else so.ELECTRICIDAD


def filtrar_guardadas(solicitudes: list, buscar: str = "", estados=(),
                      producto: str = TODOS) -> list:
    """Solicitudes guardadas que pasan los filtros (texto en minúsculas, estados y producto)."""
    return [s for s in solicitudes
            if (not estados or s["estado"] in estados)
            and (producto == TODOS or producto_guardada(s) == producto)
            and (not buscar or buscar in " ".join(str(s.get(k) or "") for k in (
                "cliente", "cups", "ref", "comercializadoras")).lower())]


def pagina_solicitudes_guardadas():
    solicitudes = almacen.listar_solicitudes()
    if not solicitudes:
        st.info("Todavía no hay solicitudes guardadas. Se guardan con el botón «Guardar "
                "solicitud», al final de «Nueva solicitud de oferta».")
        return
    nombres = {u["usuario"]: u["nombre"] for u in almacen.listar_usuarios()}
    c1, c2, c3 = st.columns([2, 1, 1])
    buscar = c1.text_input("Buscar por cliente, CUPS, Ref. o comercializadora").strip().lower()
    estados = c2.multiselect("Estado", ESTADOS)
    producto = c3.radio("Producto", [TODOS] + list(so.PRODUCTOS), horizontal=True,
                        key="solg_producto",
                        format_func=lambda p: p if p == TODOS else _nombre_producto(p))
    filtradas = filtrar_guardadas(solicitudes, buscar, estados, producto)
    tabla = pd.DataFrame([{
        "Nº": s["id"], "Guardada": _fecha_hora(s["fecha"]),
        "Usuario": nombres.get(s["usuario"], s["usuario"]), "Ref.": s["ref"],
        "Producto": _nombre_producto(producto_guardada(s)),
        "Cliente/Grupo": s["cliente"], "Suministros": s["suministros"],
        "Consumo anual kWh": s["consumo"], "Recepción desde": s["recepcion_desde"],
        "Recepción hasta": s["recepcion_hasta"], "Estado": s["estado"],
        "Comercializadoras": s["comercializadoras"]} for s in filtradas])
    elegida = estilo.tabla_elegir(tabla, "sol_lista", formatos={"Consumo anual kWh": 0}) \
        if len(tabla) else None
    estilo.borrar_mios("Solicitud de ofertas", filtradas, lambda s: "Nº %d · %s · %s" % (
        s["id"], _fecha_hora(s["fecha"]), s["cliente"] or s["ref"] or "—"),
        almacen.borrar_solicitud, "of_borrar", que="solicitudes")
    if not filtradas:
        return

    if elegida is None:
        return
    st.subheader("Detalle")
    sol = almacen.solicitud(int(elegida))
    c1, c2, c3 = st.columns(3)
    c1.metric("Suministros", sol["suministros"])
    c2.metric("Consumo anual previsto", f"{sol['consumo'] or 0:,.0f} kWh".replace(",", "."))
    c3.metric("Estado", sol["estado"])
    st.caption(f"Guardada por {nombres.get(sol['usuario'], sol['usuario'])} el "
               f"{_fecha_hora(sol['fecha'])}"
               + (f" · seguimiento actualizado por "
                  f"{nombres.get(sol['actualizado_por'], sol['actualizado_por'])} el "
                  f"{_fecha_hora(sol['actualizado'])}" if sol.get("actualizado") else ""))
    with st.expander(f"CUPS ({sol['suministros']})"):
        st.code(sol["cups"].replace(", ", "\n"), language=None)

    b1, b2 = st.columns(2)
    estilo.boton_descarga("Solicitud de ofertas", b1, "Descargar Excel",
                          data=sol["excel"] or b"",
                          file_name="solicitud_ofertas_%d%s.xlsx" % (
                          sol["id"], "_" + re.sub(r"[^\w-]", "_", sol["ref"]) if sol["ref"]
                          else ""),
                          mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                          type="primary", disabled=not sol["excel"])
    if b2.button("Cargar en el formulario",
                 help="Abre «Nueva solicitud de oferta» con esta solicitud para corregirla o "
                      "reutilizarla. Al guardar se crea una nueva."):
        cargar_en_formulario(sol)
        if PAGINA_FORMULARIO is not None:
            st.switch_page(PAGINA_FORMULARIO)
        st.success("Cargada: ve a «Nueva solicitud de oferta».")

    with st.expander("Texto del correo"):
        st.code(sol["texto"] or "", language=None, wrap_lines=True)

    with st.form(f"seguimiento_{sol['id']}"):
        st.markdown("**Seguimiento**")
        estado = st.selectbox("Estado", ESTADOS, index=ESTADOS.index(sol["estado"])
                              if sol["estado"] in ESTADOS else 0)
        comercializadoras = st.text_area("Comercializadoras a las que se ha enviado",
                                         value=sol["comercializadoras"] or "",
                                         placeholder="Una por línea o separadas por comas")
        if st.form_submit_button("Guardar seguimiento"):
            almacen.actualizar_seguimiento(sol["id"], estado, comercializadoras,
                                           (st.session_state.get("usuario") or {}).get(
                                               "usuario", ""))
            st.rerun()
