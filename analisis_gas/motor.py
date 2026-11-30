"""
Motor de cálculo del análisis de ofertas de gas (Herramientas GE&PE).

Copia de motor_gas.py v8 de ../Plantilla_estudios_gas (réplica de las hojas «Cálculo» y
«Resumen» de Plantilla_Estudio_Gas_Multipunto_2027.xlsx, que es la especificación de cálculo y
cuadra al céntimo). Cambios respecto a la plantilla, sin tocar el cálculo de cada ventana:
  - duración libre en meses (la plantilla: 12, 24 o 36). Años de contrato sin precio = el del
    año anterior y sin cobertura. El periodo total es la suma de las ventanas de 12 meses
    hasta la duración, la última cortada (`costes_periodo`), y su media anual = total × 12 /
    meses, como en electricidad; con 12/24/36 meses da lo mismo que la plantilla.
    `costes_anuales` siguen siendo ventanas completas (al menos 3, como la plantilla);
  - Impuesto sobre Hidrocarburos exento y mixto: `uso_ieh` «Exento» y `pct_ieh` (fracción del
    consumo con ese tipo; el resto, al tipo general), que pide la solicitud de gas;
  - la curva de OMIP la lee datos_mercado (curva_gas), no este módulo.
Sin dependencias externas ni Streamlit.

Unidades: consumos en kWh, precios de energía en la unidad de cada precio (€/MWh por defecto),
términos fijos en €/año, peajes variables e IEH en €/kWh, porcentajes como fracción
(0.01324 = 1,324 %). Todos los importes que devuelve son sin IVA.

Novedades de la v8: telemedida en RL.1–RL.6 (término fijo por capacidad × Qd), parámetros
regulados por año de gas (oct–sep) aplicados mes a mes, precios por año de contrato, coberturas
de las indexadas, unidad / descuento / multiplicador y precios por punto.
"""
from __future__ import annotations
import calendar
import datetime as dt
import json
from dataclasses import dataclass, field, asdict
from pathlib import Path

TARIFAS = ["RL.1", "RL.2", "RL.3", "RL.4", "RL.5", "RL.6", "RL.7"]
TIPOS = ("Fijo", "Indexado MIBGAS")
TV_MODOS = ("Regulado", "Incluido en precio", "Ofertado")
UNIDADES = {"€/MWh": 1.0, "€/kWh": 1000.0, "c€/kWh": 10.0}


# --------------------------------------------------------------------------- datos de entrada
@dataclass
class Precio:
    """Condiciones de un contrato (actual u ofertado) para una tarifa o un punto.

    Los importes de energía (precio fijo, spread, descuento, TV ofertado, otros variables) van en `unidad`.
    Precio efectivo (€/MWh) = (precio − descuento) × unidad × multiplicador; indexado: coef × multiplicador × MIBGAS
    + (spread − descuento) × unidad × multiplicador.
    """
    tipo: str | None = None            # "Fijo" | "Indexado MIBGAS" | None (= no ofertado)
    precio_fijo: float = 0.0           # año 1 (si tipo == "Fijo")
    coef_mibgas: float = 0.0           # × MIBGAS en €/MWh (si indexado)
    spread: float = 0.0                # año 1 (si indexado)
    precio_fijo_anios: list = field(default_factory=lambda: [None, None])   # años 2, 3… (None = el del año anterior)
    spread_anios: list = field(default_factory=lambda: [None, None])
    unidad: str = "€/MWh"              # "€/MWh" | "€/kWh" | "c€/kWh"
    descuento: float = 0.0             # se resta del precio fijo o del spread (en `unidad`)
    multiplicador: float = 1.0         # multiplica toda la energía (mermas, 1,015…); 0/None = 1
    incluye_peaje_var: bool = True     # compatibilidad v6: True ≡ "Incluido en precio", False ≡ "Regulado"
    tv_modo: str | None = None         # "Regulado" | "Incluido en precio" | "Ofertado" (None → según incluye_peaje_var)
    tv_ofertado: float = 0.0           # en `unidad` (si tv_modo == "Ofertado")
    otros_var: float = 0.0             # FNEE u otros cobrados aparte, en `unidad`
    tf_modo: str = "Regulado"          # "Regulado" (peajes + cargo) | "Ofertado"
    tf_ofertado: float = 0.0           # €/año por punto (si tf_modo == "Ofertado")
    fee_mes: float = 0.0               # €/mes por punto
    gts_cnmc_aparte: bool = False      # True → se suman cuota GTS y tasa CNMC

    # ---- valores efectivos (€/MWh)
    @property
    def u(self) -> float:
        return UNIDADES.get(self.unidad or "€/MWh", 1.0)

    @property
    def m(self) -> float:
        return self.multiplicador or 1.0

    @property
    def modo_tv(self) -> str:
        if self.tv_modo in TV_MODOS:
            return self.tv_modo
        return "Incluido en precio" if self.incluye_peaje_var else "Regulado"

    def _anio(self, base, extra, anio):
        v = base
        for k in range(1, anio):
            x = (list(extra or []) + [None] * anio)[k - 1]
            if x is not None and x != "":
                v = x
        return v

    def fijo(self, anio: int = 1) -> float:
        if self.tipo != "Fijo":
            return 0.0
        return ((self._anio(self.precio_fijo, self.precio_fijo_anios, anio) or 0) - (self.descuento or 0)) * self.u * self.m

    def spread_ef(self, anio: int = 1) -> float:
        if self.tipo != "Indexado MIBGAS":
            return 0.0
        return ((self._anio(self.spread, self.spread_anios, anio) or 0) - (self.descuento or 0)) * self.u * self.m

    @property
    def coef(self) -> float:
        return (self.coef_mibgas or 0) * self.m

    @property
    def tv_ef(self) -> float:
        return (self.tv_ofertado or 0) * self.u

    @property
    def otros_ef(self) -> float:
        return (self.otros_var or 0) * self.u

    def definido(self) -> bool:
        if self.tipo == "Fijo":
            return self.fijo(1) > 0
        if self.tipo == "Indexado MIBGAS":
            return self.coef > 0
        return False


@dataclass
class Suministro:
    nombre: str
    tarifa: str                              # "RL.1".."RL.7"
    contrato_actual: Precio
    consumo_mensual: list[float] | None = None   # 12 valores (modo Mensual)
    consumo_anual: float | None = None           # modo Anual → reparto 1/12
    uso_ieh: str = "General"                     # "General" (1.10.1) | "Profesional" (1.10.2) | "Exento"
    alquiler_mes: float = 0.0
    cups: str = ""
    telemedida: bool = False                     # True → término fijo por capacidad × Qd y TV de telemedida
    qd: float = 0.0                              # kWh/día contratados (telemedida y RL.7)
    pct_ieh: float | None = None                 # fracción del consumo con uso_ieh (None = todo); el resto, general

    def tipo_ieh(self, par: dict) -> float:
        """€/kWh medio del Impuesto sobre Hidrocarburos del punto."""
        uso = (self.uso_ieh or "General").lower()
        general = par["ieh_general"]
        propio = 0.0 if uso.startswith("exen") else (
            par["ieh_profesional"] if uso.startswith("prof") else general)
        f = 1.0 if self.pct_ieh is None else min(1.0, max(0.0, float(self.pct_ieh)))
        return f * propio + (1 - f) * general

    def perfil(self) -> list[float]:
        if self.consumo_anual is not None:
            return [self.consumo_anual / 12.0] * 12
        return [float(x or 0) for x in (self.consumo_mensual or [0] * 12)]


@dataclass
class Oferta:
    comercializadora: str
    producto: str = ""
    precios: dict[str, Precio] = field(default_factory=dict)        # por tarifa
    precios_punto: dict[str, Precio] = field(default_factory=dict)  # por nombre de suministro (manda sobre la tarifa)
    puntos_excluidos: set[str] = field(default_factory=set)         # nombres de suministro marcados «No»
    duracion_meses: int = 12
    validez: str | None = None
    fecha_inicio: "dt.date | None" = None    # None = fecha de inicio del estudio
    coberturas: list = field(default_factory=lambda: [(0.0, 0.0)] * 3)   # (fracción cubierta, precio cierre €/MWh) por año

    @property
    def nombre(self) -> str:
        return f"{self.comercializadora} · {self.producto}" if self.producto else self.comercializadora

    def precio_de(self, s: "Suministro") -> "Precio | None":
        pr = self.precios_punto.get(s.nombre)
        if pr is not None and pr.tipo:
            return pr
        return self.precios.get(s.tarifa)

    def cobertura(self, anio: int) -> tuple:
        c = (list(self.coberturas or []) + [(0.0, 0.0)] * anio)[anio - 1]
        return (c[0] or 0.0, c[1] or 0.0) if c else (0.0, 0.0)


# --------------------------------------------------------------------------- parámetros
def anio_gas(anio: int, mes: int) -> int:
    """Año de gas de un mes natural: el año de gas N va del 1-oct-(N-1) al 30-sep-N."""
    return anio + 1 if mes >= 10 else anio


def cargar_parametros(ruta: str | Path) -> dict:
    """Lee parametros_gas.json (v8: por año de gas). Acepta también el formato plano de la v7."""
    p = json.loads(Path(ruta).read_text(encoding="utf-8"))
    if "anios_gas" not in p:                          # formato v7 → un solo año de gas
        tar = {}
        for t, d in p["tarifas"].items():
            cli = dict(salida_tf=d["peaje_salida_tf"], redes_locales_tf=d["redes_locales_tf"], redes_locales_tv=d["redes_locales_tv"],
                       otros_regas=d["otros_costes_regas"], cargo=d["cargo_fijo"])
            tar[t] = dict(consumo_min=d["consumo_min"], consumo_max=d["consumo_max"],
                          **({"capacidad": cli} if d.get("facturacion") == "capacidad" else {"cliente": cli}))
        p = dict(p, anio_gas_base=2027, anios_gas={"2027": dict(cuota_gts=p["cuota_gts"], tasa_cnmc=p["tasa_cnmc"], tarifas=tar)})
    p["_anios"] = {int(k): v for k, v in p["anios_gas"].items()}
    return p


def regulados_anio(par: dict, ag: int) -> dict:
    """Parámetros del año de gas `ag` (si no está, el último anterior publicado; antes del primero, el primero)."""
    anios = sorted(par["_anios"])
    elegido = anios[0]
    for a in anios:
        if a <= ag:
            elegido = a
    return par["_anios"][elegido]


def regulado_mes(par: dict, s: "Suministro", ag: int) -> tuple:
    """(TF peajes €/año, cargo €/año, TV €/kWh, cuota GTS, tasa CNMC) de un punto en el año de gas `ag`."""
    a = regulados_anio(par, ag)
    t = a["tarifas"][s.tarifa]
    if s.telemedida or "cliente" not in t:            # por capacidad (telemedida o RL.7)
        c = t["capacidad"]; q = s.qd or 0.0
        return ((c["salida_tf"] + c["redes_locales_tf"] + c["otros_regas"]) * q, c["cargo"] * q, c["redes_locales_tv"],
                a["cuota_gts"], a["tasa_cnmc"])
    c = t["cliente"]
    return (c["salida_tf"] + c["redes_locales_tf"] + c["otros_regas"], c["cargo"], c["redes_locales_tv"],
            a["cuota_gts"], a["tasa_cnmc"])


# --------------------------------------------------------------------------- calendario
def sumar_meses(f: dt.date, n: int) -> dt.date:
    """Equivale a FECHA.MES / EDATE de Excel."""
    y, m = divmod(f.month - 1 + n, 12)
    y, m = f.year + y, m + 1
    return dt.date(y, m, min(f.day, calendar.monthrange(y, m)[1]))


def tramos(ini: dt.date, fin: dt.date):
    """Meses naturales de [ini, fin): (año, mes, fracción del mes, días del mes)."""
    cur = dt.date(ini.year, ini.month, 1)
    while cur < fin:
        dm = calendar.monthrange(cur.year, cur.month)[1]
        sig = sumar_meses(cur, 1)
        dias = (min(fin, sig) - max(ini, cur)).days
        if dias > 0:
            yield cur.year, cur.month, dias / dm, dm
        cur = sig


def curva_desde_lista(inicio: dt.date, valores: list[float]) -> dict:
    """Curva {(año, mes): €/MWh} a partir de una lista mensual que empieza en el mes de `inicio`."""
    base = dt.date(inicio.year, inicio.month, 1)
    return {(sumar_meses(base, i).year, sumar_meses(base, i).month): v for i, v in enumerate(valores)}


# --------------------------------------------------------------------------- cálculo
def coste_ventana(s: Suministro, pr: Precio, par: dict, curva: dict, ini: dt.date, fin: dt.date,
                  incluir_alquiler: bool = True, anio: int = 1, cobertura: tuple = (0.0, 0.0)) -> dict:
    """Coste de un suministro entre `ini` (incluido) y `fin` (excluido) con unas condiciones de precio.

    `anio`: año de contrato de la ventana (1, 2 o 3), para los precios por año. `cobertura`: (fracción, precio de cierre).
    Consumo: perfil por mes natural × fracción del mes. Mercado: curva del mes natural. Regulados: los del año de gas
    de cada mes. Términos fijos, fee y alquiler: prorrateados por días / 365 (como se factura).
    """
    perfil = s.perfil()
    c = cm = tfr = tvr = gts = cnmc = 0.0
    for y, m, frac, dm in tramos(ini, fin):
        q = perfil[m - 1] * frac
        dias = frac * dm
        c += q
        cm += q * (curva.get((y, m)) or 0.0)
        tfp, car, tv, g, n = regulado_mes(par, s, anio_gas(y, m))
        tfr += dias * (tfp + car) / 365
        tvr += q * tv
        gts += (dias * tfp / 365 + q * tv) * g
        cnmc += (dias * (tfp + car) / 365 + q * tv) * n
    d = (fin - ini).days
    cov, pc = cobertura if pr.tipo == "Indexado MIBGAS" else (0.0, 0.0)
    if pr.tipo == "Fijo":
        energia = pr.fijo(anio) * c / 1000
    else:
        energia = (pr.coef * ((1 - cov) * cm + cov * pc * c) + pr.spread_ef(anio) * c) / 1000
    modo = pr.modo_tv
    peaje_var = 0.0 if modo == "Incluido en precio" else (pr.tv_ef * c / 1000 if modo == "Ofertado" else tvr)
    otros = pr.otros_ef * c / 1000
    tf = pr.tf_ofertado * d / 365 if pr.tf_modo == "Ofertado" else tfr
    fee = (pr.fee_mes or 0) * 12 * d / 365
    cuota = gts if pr.gts_cnmc_aparte else 0.0         # GTS y CNMC siempre sobre los peajes regulados
    tasa = cnmc if pr.gts_cnmc_aparte else 0.0
    alquiler = s.alquiler_mes * 12 * d / 365 if incluir_alquiler else 0.0
    ieh = c * s.tipo_ieh(par)
    total = energia + peaje_var + otros + tf + fee + cuota + tasa + alquiler + ieh
    return dict(inicio=ini, fin=fin, dias=d, consumo=c, precio_energia_medio=energia / c * 1000 if c else 0.0,
                energia=energia, peaje_variable=peaje_var, otros_variables=otros, termino_fijo=tf, fee=fee,
                cuota_gts=cuota, tasa_cnmc=tasa, alquiler=alquiler, ieh=ieh, total=total)


def _tipo_oferta(o: "Oferta") -> str:
    todos = list(o.precios.values()) + list(o.precios_punto.values())
    return "Indexada" if any(p.tipo == "Indexado MIBGAS" for p in todos) else "Fija"


MAX_MESES = 120


def n_ventanas(meses: int) -> int:
    """Ventanas de 12 meses que cubren `meses` (la última, cortada)."""
    return -(-int(meses) // 12)


def _rank(items: list[dict], clave: str, campo: str) -> None:
    for i, r in enumerate(sorted(items, key=lambda x: x[clave]), 1):
        r[campo] = i


def estudio(suministros: list[Suministro], ofertas: list[Oferta], par: dict, curva: dict,
            fecha_inicio: dt.date, incluir_alquiler: bool = True) -> dict:
    """Resultado completo (hojas Cálculo y Resumen de la plantilla, con duración libre).

    - Cada oferta empieza en su `fecha_inicio` (o en la del estudio) y se valora en ventanas de 12
      meses desde ese día (años de contrato 1, 2, 3…), con los precios y coberturas de cada año.
    - Primer año (bloque principal): coste de la ventana del año 1 frente al contrato actual en
      esos mismos días. Ranking y mejor oferta por la variación en €, separando fijas e indexadas.
    - Periodo total (bloque gris): coste de la oferta en su duración (ventanas hasta la duración,
      la última cortada: `costes_periodo`) frente al contrato actual en esos mismos días (fijo:
      mantiene precio; indexado: sigue la curva); media anual = total × 12 / meses.
    - `costes_anuales` / `actual_mismo_periodo_anios`: ventanas completas de 12 meses (al menos 3,
      como la plantilla, que las da aunque la oferta dure menos).
    `curva`: {(año, mes): €/MWh}, ver `curva_desde_lista` y datos_mercado.curva_gas.
    """
    def meses_de(o):
        return max(1, min(MAX_MESES, int(o.duracion_meses or 12)))

    n_anios = max([3] + [n_ventanas(meses_de(o)) for o in ofertas])

    def ventanas(ini, n=n_anios):
        return [(sumar_meses(ini, 12 * k), sumar_meses(ini, 12 * (k + 1))) for k in range(n)]

    def anual(s, pr, ini, cob=None, meses=None):
        """Ventanas completas y, si se da `meses`, las del periodo (la última, cortada)."""
        completas = [coste_ventana(s, pr, par, curva, a, b, incluir_alquiler, anio=k + 1,
                                   cobertura=(cob(k + 1) if cob else (0.0, 0.0)))
                     for k, (a, b) in enumerate(ventanas(ini))]
        if meses is None:
            return completas, None
        fin = sumar_meses(ini, meses)
        periodo = []
        for k, (a, b) in enumerate(ventanas(ini, n_ventanas(meses))):
            periodo.append(completas[k] if b <= fin else coste_ventana(
                s, pr, par, curva, a, fin, incluir_alquiler, anio=k + 1,
                cobertura=(cob(k + 1) if cob else (0.0, 0.0))))
        return completas, periodo

    base = {s.nombre: anual(s, s.contrato_actual, fecha_inicio)[0] for s in suministros}
    actual_anuales = [sum(v[y]["total"] for v in base.values()) for y in range(n_anios)]
    tot_actual = actual_anuales[0]
    consumo_total = sum(v[0]["consumo"] for v in base.values())
    res = []
    for n, o in enumerate(ofertas):            # n: posición en `ofertas` (dos pueden llamarse igual)
        ini = o.fecha_inicio or fecha_inicio
        meses = meses_de(o)
        nv = n_ventanas(meses)
        act = {s.nombre: anual(s, s.contrato_actual, ini, meses=meses) for s in suministros}
        act_anuales = [sum(v[0][y]["total"] for v in act.values()) for y in range(n_anios)]
        act_periodo = [sum(v[1][y]["total"] for v in act.values()) for y in range(nv)]
        puntos, cubiertos = {}, 0
        anuales, periodo = [0.0] * n_anios, [0.0] * nv
        for s in suministros:
            pr = o.precio_de(s)
            if s.nombre not in o.puntos_excluidos and pr is not None and pr.definido():
                ds, dp = anual(s, pr, ini, o.cobertura, meses); ofert = True; cubiertos += 1
            else:  # punto no ofertado → contrato actual en las mismas fechas
                ds, dp = act[s.nombre]; ofert = False
            puntos[s.nombre] = dict(ds[0], ofertado=ofert, total_anios=[d["total"] for d in ds],
                                    periodo=[d["total"] for d in dp],
                                    total_periodo=sum(d["total"] for d in dp))
            for y in range(n_anios):
                anuales[y] += ds[y]["total"]
            for y in range(nv):
                periodo[y] += dp[y]["total"]
        consumo_o = sum(p["consumo"] for p in puntos.values())
        total = anuales[0]
        media, media_act = sum(periodo) * 12 / meses, sum(act_periodo) * 12 / meses
        res.append(dict(n=n, oferta=o.nombre, tipo=_tipo_oferta(o), validez=o.validez, duracion_meses=meses, fecha_inicio=ini,
                        puntos=puntos, puntos_ofertados=cubiertos, total=total, costes_anuales=anuales,
                        actual_mismo_periodo_anios=act_anuales,
                        costes_periodo=periodo, actual_periodo=act_periodo,
                        total_periodo=sum(periodo), actual_total_periodo=sum(act_periodo),
                        eur_mwh=total / consumo_o * 1000 if consumo_o else 0,
                        variacion=total - act_anuales[0],
                        variacion_pct=(total - act_anuales[0]) / act_anuales[0] if act_anuales[0] else 0,
                        ahorro=act_anuales[0] - total,
                        ahorro_pct=(act_anuales[0] - total) / act_anuales[0] if act_anuales[0] else 0,
                        media_periodo=media, actual_mismo_periodo=media_act,
                        diferencia_periodo=media - media_act,
                        diferencia_periodo_pct=(media - media_act) / media_act if media_act else 0))
    for tipo in ("Fija", "Indexada"):
        grupo = [r for r in res if r["tipo"] == tipo]
        _rank(grupo, "variacion", "ranking_anio1")
        _rank(grupo, "diferencia_periodo_pct", "ranking_periodo")
    _rank(res, "variacion", "posicion")
    res.sort(key=lambda r: r["posicion"])
    mejor = {t: next((r for r in res if r["tipo"] == t and r["ranking_anio1"] == 1), None) for t in ("Fija", "Indexada")}
    return dict(fecha_inicio=fecha_inicio, consumo_total=consumo_total,
                actual=dict(puntos={k: v[0] for k, v in base.items()}, total=tot_actual,
                            eur_mwh=tot_actual / consumo_total * 1000 if consumo_total else 0,
                            costes_anuales=actual_anuales),
                ofertas=res, mejor_oferta=mejor)


# --------------------------------------------------------------------------- JSON (para guardar en la app)
def _precio_de_dict(d: dict | None) -> "Precio | None":
    return None if d is None else Precio(**d)


def a_dict(suministros: list[Suministro], ofertas: list[Oferta], fecha_inicio: dt.date, incluir_alquiler: bool = True) -> dict:
    """Estudio → dict serializable (fechas en ISO)."""
    def o_dict(o):
        d = asdict(o)
        d["puntos_excluidos"] = sorted(o.puntos_excluidos)
        d["fecha_inicio"] = o.fecha_inicio.isoformat() if o.fecha_inicio else None
        d["coberturas"] = [list(c) for c in o.coberturas]
        return d
    return dict(version=8, fecha_inicio=fecha_inicio.isoformat(), incluir_alquiler=incluir_alquiler,
                suministros=[asdict(s) for s in suministros], ofertas=[o_dict(o) for o in ofertas])


def de_dict(d: dict) -> tuple:
    """dict (de `a_dict` o de ejemplos/*.json) → (suministros, ofertas, fecha_inicio, incluir_alquiler)."""
    sums = []
    for x in d["suministros"]:
        x = dict(x); x["contrato_actual"] = Precio(**x["contrato_actual"])
        sums.append(Suministro(**x))
    ofs = []
    for x in d["ofertas"]:
        x = dict(x)
        x["precios"] = {k: Precio(**v) for k, v in (x.get("precios") or {}).items()}
        x["precios_punto"] = {k: Precio(**v) for k, v in (x.get("precios_punto") or {}).items()}
        x["puntos_excluidos"] = set(x.get("puntos_excluidos") or [])
        x["fecha_inicio"] = dt.date.fromisoformat(x["fecha_inicio"]) if x.get("fecha_inicio") else None
        x["coberturas"] = [tuple(c) for c in (x.get("coberturas") or [(0.0, 0.0)] * 3)]
        ofs.append(Oferta(**x))
    return sums, ofs, dt.date.fromisoformat(d["fecha_inicio"]), d.get("incluir_alquiler", True)
