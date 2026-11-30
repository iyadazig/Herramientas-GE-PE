# -*- coding: utf-8 -*-
"""
CATÁLOGO DE OFERTAS DE GAS (sin Streamlit)
==========================================
Misma tabla que el de electricidad (almacen.catalogo_ofertas, columna producto = «gas») y las
mismas reglas: ventanas de vigencia y de inicio de suministro, una entrada por duración,
versiones, y solo el autor o un administrador la cambia, da de baja o borra.

Solo se guarda lo genérico de la oferta: precios por tarifa RL, tipo, unidad, descuento,
multiplicador, modos de término variable y fijo, fee, GTS/CNMC aparte, índice y duración. No
van el nombre propio, el gestor, la ronda, la fecha de inicio, los precios por suministro, los
suministros excluidos ni las coberturas (son de cada cliente).
"""

from analisis_gas import modelo as mo
from analisis_ofertas.catalogo import ACTIVA, BAJA, _fecha, desactualizadas, vigente_en

# lo genérico del catálogo es igual que en electricidad
__all__ = ["ACTIVA", "BAJA", "desactualizadas", "vigente_en", "a_catalogo", "ficha_de",
           "validar", "desde_catalogo", "sin_precio", "cubre", "actualizar_desde"]

PRODUCTO = "gas"
CAMPOS_EXCLUIDOS = ("nombre_propio", "gestor", "email_gestor", "ronda", "fecha_inicio",
                    "precios_punto", "puntos_excluidos", "coberturas", "origen_catalogo")
FIJA, INDEXADA, MIXTA = "Fijo", "Indexado MIBGAS", "Fijo e indexado"


def a_catalogo(o: mo.OfertaGas) -> dict:
    """Datos genéricos de la oferta (diccionario JSON) para guardarla en el catálogo."""
    d = mo.oferta_a_dict(o)
    for campo in CAMPOS_EXCLUIDOS:
        d.pop(campo, None)
    d["precios"] = {t: p for t, p in (d.get("precios") or {}).items()
                    if t in mo.TARIFAS and p.get("tipo")}
    return d


def tarifas_con_precio(datos: dict) -> list:
    return sorted(t for t, p in (datos.get("precios") or {}).items()
                  if mo.precio_de_dict(p).definido())


def modalidad(datos: dict) -> str:
    tipos = {p.get("tipo") for p in (datos.get("precios") or {}).values() if p.get("tipo")}
    return MIXTA if len(tipos) > 1 else (tipos.pop() if tipos else "")


def ficha_de(o: mo.OfertaGas, nombre: str, vigencia_desde, vigencia_hasta, inicio_desde,
             inicio_hasta, id_analisis=None) -> dict:
    """Cabecera de la entrada del catálogo (lo que se ve en el buscador)."""
    datos = a_catalogo(o)
    return {"producto": PRODUCTO, "comercializadora": (o.comercializadora or "").strip(),
            "nombre": (nombre or "").strip(), "modalidad": modalidad(datos),
            "duracion": int(o.duracion_meses or 0),
            "vigencia_desde": vigencia_desde, "vigencia_hasta": vigencia_hasta,
            "inicio_desde": inicio_desde, "inicio_hasta": inicio_hasta,
            "tarifas": tarifas_con_precio(datos), "id_analisis_origen": id_analisis}


def validar(ficha: dict, datos: dict) -> list:
    """Comercializadora, nombre, duración, las dos ventanas de fechas y algún precio."""
    errores = []
    for clave, texto in (("comercializadora", "la comercializadora"),
                         ("nombre", "el nombre del catálogo o producto")):
        if not ficha.get(clave):
            errores.append(f"Falta {texto}.")
    if not ficha.get("duracion") or int(ficha["duracion"]) < 1:
        errores.append("Falta la duración (meses).")
    for desde, hasta, texto in (("vigencia_desde", "vigencia_hasta", "la vigencia"),
                                ("inicio_desde", "inicio_hasta",
                                 "la ventana de inicio de suministro")):
        a, b = ficha.get(desde), ficha.get(hasta)
        if not a or not b:
            errores.append(f"Faltan las fechas de {texto} (desde y hasta).")
        elif _fecha(a) > _fecha(b):
            errores.append(f"En {texto}, «desde» es posterior a «hasta».")
    if not tarifas_con_precio(datos):
        errores.append("Faltan los precios: mete al menos los de una tarifa RL.")
    return errores


def desde_catalogo(entrada: dict) -> mo.OfertaGas:
    """Oferta para el análisis a partir de una entrada del catálogo (copia independiente que
    recuerda de dónde viene). Gestor y email vacíos: son de cada cliente."""
    o = mo.oferta_de_dict(entrada["datos"])
    o.comercializadora = entrada.get("comercializadora") or o.comercializadora
    o.nombre_propio = entrada.get("nombre") or ""
    o.origen_catalogo = {"id": entrada.get("id"), "version": entrada.get("version") or 1,
                         "nombre": entrada.get("nombre") or ""}
    o.gestor, o.email_gestor = "", ""
    return o


def sin_precio(entrada: dict, e: mo.EstudioGas) -> list:
    """Tarifas de los suministros del análisis que la entrada no tiene."""
    con = set(entrada.get("tarifas") or tarifas_con_precio(entrada.get("datos") or {}))
    return sorted({s.tarifa for s in e.suministros} - con)


def cubre(entrada: dict, e: mo.EstudioGas) -> bool:
    return not sin_precio(entrada, e)


def actualizar_desde(o: mo.OfertaGas, entrada: dict) -> None:
    """Pone en la oferta lo genérico de la versión actual del catálogo y conserva lo propio del
    análisis (nombre, gestor, ronda, inicio, precios por suministro, coberturas...)."""
    nueva = mo.oferta_de_dict(entrada["datos"])
    for campo in a_catalogo(nueva):
        if campo == "precios":
            o.precios = nueva.precios
        elif hasattr(o, campo):
            setattr(o, campo, getattr(nueva, campo))
    o.origen_catalogo = {"id": entrada.get("id"), "version": entrada.get("version") or 1,
                         "nombre": entrada.get("nombre") or ""}
