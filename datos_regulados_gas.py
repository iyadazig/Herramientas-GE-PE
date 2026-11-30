# -*- coding: utf-8 -*-
"""
DATOS REGULADOS DEL GAS NATURAL (por año de gas: 1-oct a 30-sep)
=================================================================
Peajes y cargos de las tarifas RL.1-RL.7 (por cliente, sin telemedida, y por capacidad, con
telemedida y siempre en RL.7), cuota GTS y tasa CNMC de cada año de gas, y lo que no depende
del año: Impuesto sobre Hidrocarburos (epígrafes 1.10.1 y 1.10.2) e IVA.

    regulados/regulados_gas.json   semilla del repositorio (= parametros_gas.json de la
                                   plantilla de gas v8, con sus fuentes)
    almacen.datos_regulados_gas    lo guardado desde Administración → Datos regulados → Gas:
                                   prevalece sobre la semilla («generales» = IEH, IVA y fuentes)

El año de gas N va del 1-oct-(N-1) al 30-sep-N. Si un año no está, se usa una copia del último
anterior que sí está (antes del primero, el primero), marcada con "copia_de", igual que hace el
motor de gas. Sin Streamlit.
"""

import copy
import json
from pathlib import Path

SEMILLA = Path(__file__).resolve().parent / "regulados" / "regulados_gas.json"

TARIFAS = ["RL.1", "RL.2", "RL.3", "RL.4", "RL.5", "RL.6", "RL.7"]
SOLO_CAPACIDAD = {"RL.7"}             # sin término por cliente
MODOS = {"cliente": "Por cliente (sin telemedida)",
         "capacidad": "Por capacidad (telemedida y RL.7)"}
# conceptos de cada modo: (clave, nombre); unidades según el modo (UNIDADES)
CONCEPTOS = [("salida_tf", "Peaje de salida (término fijo)"),
             ("redes_locales_tf", "Redes locales (término fijo)"),
             ("otros_regas", "Otros costes de regasificación (término fijo)"),
             ("cargo", "Cargo (término fijo)"),
             ("redes_locales_tv", "Redes locales (término variable)")]
UNIDADES = {"cliente": "€/cliente·año", "capacidad": "€/(kWh/día)·año", "tv": "€/kWh"}
CUOTAS = [("cuota_gts", "Cuota GTS (Gestor Técnico del Sistema)"),
          ("tasa_cnmc", "Tasa CNMC")]
GENERALES = [("ieh_general", "IEH tipo general (epígrafe 1.10.1)", "€/kWh"),
             ("ieh_profesional", "IEH tipo reducido, usos profesionales (1.10.2)", "€/kWh"),
             ("iva", "IVA", "tanto por uno")]
CLAVE_GENERALES = "generales"         # fila de almacen.datos_regulados_gas sin año

_cache = {}


class DatosReguladosGas(Exception):
    """Datos regulados de gas no válidos o que faltan."""


def anio_gas(anio: int, mes: int) -> int:
    """Año de gas de un mes natural (octubre-diciembre son del año de gas siguiente)."""
    return anio + 1 if mes >= 10 else anio


def periodo_anio_gas(ag: int) -> str:
    return f"1-oct-{ag - 1} a 30-sep-{ag}"


def unidad(modo: str, concepto: str) -> str:
    return UNIDADES["tv"] if concepto == "redes_locales_tv" else UNIDADES[modo]


# ------------------------------------------------------------------- lectura
def _leer_semilla() -> dict:
    clave = SEMILLA.stat().st_mtime_ns
    if _cache.get("clave") != clave:
        _cache.update(clave=clave, semilla=json.loads(SEMILLA.read_text(encoding="utf-8")))
    return _cache["semilla"]


def semilla() -> dict:
    return copy.deepcopy(_leer_semilla())


def _guardados() -> dict:
    """{clave: datos} guardados en la base de datos (claves «2027»… y «generales»; vacío si
    no hay base de datos)."""
    try:
        import almacen
        if not almacen.ruta_bd().exists():      # no se crea la base de datos solo para leer
            return {}
        return almacen.datos_regulados_gas_guardados()
    except Exception:          # base de datos no accesible: solo la semilla
        return {}


def _anios_guardados(g: dict) -> dict:
    return {int(k): v for k, v in g.items() if str(k).isdigit()}


def anios_gas(guardados: dict = None) -> list:
    """Años de gas con datos propios (semilla o guardados), ordenados."""
    g = _anios_guardados(_guardados() if guardados is None else guardados)
    return sorted({int(a) for a in _leer_semilla()["anios_gas"]} | set(g))


def datos_anio_gas(ag: int, guardados: dict = None) -> dict:
    """Datos del año de gas (copia: se puede modificar). Añade 'anio_gas', 'origen'
    ('guardado', 'semilla' o 'copia') y, si es copia, 'copia_de'."""
    ag = int(ag)
    g = _anios_guardados(_guardados() if guardados is None else guardados)
    s = _leer_semilla()["anios_gas"]
    disponibles = anios_gas(g)
    if not disponibles:
        raise DatosReguladosGas("No hay datos regulados de gas de ningún año.")
    previos = [a for a in disponibles if a <= ag]
    fuente = previos[-1] if previos else disponibles[0]
    datos = copy.deepcopy(g[fuente] if fuente in g else s[str(fuente)])
    datos["anio_gas"] = ag
    datos["origen"] = ("copia" if fuente != ag else "guardado" if fuente in g else "semilla")
    if fuente != ag:
        datos["copia_de"] = fuente
    else:
        datos.pop("copia_de", None)
    return datos


def generales(guardados: dict = None) -> dict:
    """IEH, IVA y fuentes (lista de textos), con 'origen' ('guardado' o 'semilla')."""
    g = _guardados() if guardados is None else guardados
    if CLAVE_GENERALES in g:
        d = copy.deepcopy(g[CLAVE_GENERALES])
        d["origen"] = "guardado"
        return d
    s = _leer_semilla()
    fuentes = s.get("fuentes") or {}
    return {**{c: s[c] for c, _, _ in GENERALES},
            "fuentes": [f"{k}: {v}" for k, v in fuentes.items()]
            if isinstance(fuentes, dict) else list(fuentes),
            "origen": "semilla"}


def parametros_motor(anios: list = None, guardados: dict = None) -> dict:
    """Parámetros en el formato que lee el motor de gas (parametros_gas.json v8 ya cargado:
    'anios_gas' con claves de texto y '_anios' con claves enteras). `anios`: años de gas que
    se quieren (por defecto, todos los que hay); los que faltan van como copia."""
    g = _guardados() if guardados is None else guardados
    gen = generales(g)
    por_anio = {int(a): limpiar(datos_anio_gas(a, g)) for a in (anios or anios_gas(g))}
    return {"version": 8, "ieh_general": gen["ieh_general"],
            "ieh_profesional": gen["ieh_profesional"], "iva": gen["iva"],
            "fuentes": gen.get("fuentes") or [],
            "anio_gas_base": min(por_anio),
            "anios_gas": {str(a): d for a, d in sorted(por_anio.items())},
            "_anios": dict(sorted(por_anio.items()))}


# ------------------------------------------------------------------- validación y guardado
def _num(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool) and v == v and v >= 0


def validar(datos: dict) -> list:
    """Errores de los datos de un año de gas (lista vacía si están bien)."""
    errores = []
    tarifas = datos.get("tarifas") or {}
    anterior_max = None
    for t in TARIFAS:
        v = tarifas.get(t)
        if not v:
            errores.append(f"Falta la tarifa {t}.")
            continue
        modos = ["capacidad"] if t in SOLO_CAPACIDAD else ["cliente", "capacidad"]
        for modo in modos:
            bloque = v.get(modo) or {}
            for c, nombre in CONCEPTOS:
                if not _num(bloque.get(c)):
                    errores.append(f"{t} {MODOS[modo].lower()}: {nombre.lower()} falta o es "
                                   "negativo.")
                elif c == "redes_locales_tv" and bloque[c] >= 1:
                    errores.append(f"{t}: el término variable va en €/kWh (0,01524, no 15,24).")
        mn, mx = v.get("consumo_min"), v.get("consumo_max")
        if not (_num(mn) and _num(mx)) or mn >= mx:
            errores.append(f"{t}: el rango de consumo (kWh/año) no es válido.")
        elif anterior_max is not None and mn != anterior_max:
            errores.append(f"{t}: el consumo mínimo tiene que ser el máximo de la tarifa "
                           "anterior.")
        if _num(mx):
            anterior_max = mx
    for c, nombre in CUOTAS:
        if not _num(datos.get(c)) or datos[c] >= 1:
            errores.append(f"{nombre}: va en tanto por uno (1,324 % = 0,01324).")
    return errores


def validar_generales(d: dict) -> list:
    errores = []
    for c, nombre, _ in GENERALES:
        if not _num(d.get(c)):
            errores.append(f"{nombre}: falta o es negativo.")
        elif d[c] >= 1:
            errores.append(f"{nombre}: fuera de rango (el IEH en €/kWh, el IVA en tanto por uno).")
    return errores


def limpiar(datos: dict) -> dict:
    """Quita las marcas que añade datos_anio_gas antes de guardar."""
    d = copy.deepcopy(datos)
    for k in ("anio_gas", "origen", "copia_de"):
        d.pop(k, None)
    return d


def guardar(ag: int, datos: dict, usuario: str) -> None:
    errores = validar(datos)
    if errores:
        raise DatosReguladosGas("\n".join(errores))
    import almacen
    almacen.guardar_datos_regulados_gas(str(int(ag)), limpiar(datos), usuario)


def guardar_generales(datos: dict, usuario: str) -> None:
    errores = validar_generales(datos)
    if errores:
        raise DatosReguladosGas("\n".join(errores))
    import almacen
    d = {c: float(datos[c]) for c, _, _ in GENERALES}
    d["fuentes"] = [f for f in (datos.get("fuentes") or []) if str(f).strip()]
    almacen.guardar_datos_regulados_gas(CLAVE_GENERALES, d, usuario)


def exportar_json(guardados: dict = None) -> str:
    """La semilla con lo guardado, para actualizar regulados/regulados_gas.json (o el
    parametros_gas.json de la plantilla de gas)."""
    s = semilla()
    g = _guardados() if guardados is None else guardados
    for a, d in _anios_guardados(g).items():
        s["anios_gas"][str(a)] = limpiar(d)
    s["anios_gas"] = dict(sorted(s["anios_gas"].items()))
    if CLAVE_GENERALES in g:
        gen = g[CLAVE_GENERALES]
        s.update({c: gen[c] for c, _, _ in GENERALES if c in gen})
        if gen.get("fuentes"):
            s["fuentes"] = list(gen["fuentes"])
    return json.dumps(s, ensure_ascii=False, indent=1)
