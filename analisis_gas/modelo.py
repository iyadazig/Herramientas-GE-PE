# -*- coding: utf-8 -*-
"""
MODELO DEL ANÁLISIS DE OFERTAS DE GAS
=====================================
Estudio de gas: cliente, inicio, suministros (motor.Suministro), contrato actual y ofertas
(OfertaGas = motor.Oferta + lo que no calcula: nombre, modalidad, gestor, email, ronda, índice,
condiciones y origen de catálogo) y lo **congelado** al crearlo (datos regulados por año de gas
y curva de OMIP), para poder rehacerlo igual aunque cambien. JSON de ida y vuelta para
guardarlo en almacen (tabla analisis_ofertas, producto «gas»). Sin Streamlit.

El contrato actual es una ficha como una oferta (como en electricidad): comercializadora,
modalidad, lo común (unidad, descuento, multiplicador, términos variable y fijo, GTS y CNMC) y
precios por tarifa, con precio propio para algún suministro. Antes de calcular se pone en cada
suministro su precio (`aplicar_actual`). Los análisis guardados antes, con un precio por
suministro, se leen como precios propios de cada suministro.
"""

import copy
import datetime as dt
from dataclasses import asdict, dataclass, field, fields

from analisis_gas import motor

VERSION = 1
TARIFAS = motor.TARIFAS
TIPOS = motor.TIPOS                           # «Fijo», «Indexado MIBGAS»
UNIDADES = list(motor.UNIDADES)
TV_MODOS = motor.TV_MODOS
TF_MODOS = ("Regulado", "Ofertado")
USOS_IEH = ("General", "Profesional", "Exento")
# índices de las indexadas que pide la solicitud: el motor solo calcula MIBGAS (PVB)
INDICES = ("MIBGAS", "TTF", "Brent")
INDICE_CALCULABLE = "MIBGAS"
FIJO, INDEXADO = TIPOS
MODALIDADES = list(TIPOS)
# lo que va en la ficha de la oferta (común a todas sus tarifas) y su valor por defecto
COMUNES = {"unidad": "€/MWh", "descuento": 0.0, "multiplicador": 1.0, "tv_modo": "Regulado",
           "tf_modo": "Regulado", "gts_cnmc_aparte": False}


@dataclass
class OfertaGas(motor.Oferta):
    nombre_propio: str = ""                   # «Nombre de la oferta» (vacío = comercializadora · producto)
    modalidad: str = None                     # «Fijo» | «Indexado MIBGAS» (None: la de sus precios)
    es_actual: bool = False                   # la ficha del contrato actual
    gestor: str = ""
    email_gestor: str = ""
    ronda: int = 1
    indice: str = INDICE_CALCULABLE           # de las indexadas (TTF y Brent: no se calculan)
    condiciones: dict = field(default_factory=dict)          # forma de pago, garantías...
    origen_catalogo: dict = None              # {"id", "version", "nombre"} si viene del catálogo

    @property
    def nombre(self) -> str:
        return self.nombre_propio or super().nombre

    def calculable(self) -> bool:
        indexada = any(p.tipo == "Indexado MIBGAS" for p in
                       list(self.precios.values()) + list(self.precios_punto.values()))
        return not indexada or self.indice == INDICE_CALCULABLE

    # ---- modalidad y lo común (ficha) frente a los precios de cada tarifa
    def todos_precios(self) -> list:
        return list(self.precios.values()) + list(self.precios_punto.values())

    def modalidad_efectiva(self) -> str:
        if self.modalidad in MODALIDADES:
            return self.modalidad
        tipos = [p.tipo for p in self.todos_precios() if p.tipo]
        return INDEXADO if INDEXADO in tipos else FIJO

    def comun(self) -> dict:
        """Lo común de la ficha (del primer precio que lo tenga; si no, por defecto)."""
        p = next((x for x in self.todos_precios() if x.tipo), None)
        if p is None:
            return dict(COMUNES)
        return {"unidad": p.unidad or "€/MWh", "descuento": p.descuento or 0.0,
                "multiplicador": p.multiplicador or 1.0, "tv_modo": p.modo_tv,
                "tf_modo": p.tf_modo or "Regulado", "gts_cnmc_aparte": bool(p.gts_cnmc_aparte)}

    def aplicar_comun(self, **valores) -> None:
        """Pone la modalidad y lo común en todos sus precios (por tarifa y por suministro)."""
        self.modalidad = valores.pop("modalidad", self.modalidad) or self.modalidad_efectiva()
        for p in self.todos_precios():
            p.tipo = self.modalidad
            for k, v in valores.items():
                setattr(p, k, v)

    def resumen_peajes(self) -> str:
        """Lo que va entre paréntesis en la cabecera de la oferta del informe (como los SSAA de
        electricidad): cómo van los peajes y, en las indexadas, si lleva coberturas."""
        modo = self.comun()["tv_modo"]
        texto = {"Regulado": "peajes regulados", "Incluido en precio": "peajes incluidos",
                 "Ofertado": "peajes ofertados"}.get(modo, "peajes regulados")
        if self.modalidad_efectiva() == INDEXADO and any((c or (0, 0))[0]
                                                        for c in self.coberturas or []):
            texto += ", coberturas"
        return texto


def contrato_actual_nuevo() -> OfertaGas:
    return OfertaGas("", nombre_propio="Contrato actual", es_actual=True, modalidad=FIJO,
                     duracion_meses=12)


def actual_de_suministros(sums: list) -> OfertaGas:
    """Contrato actual de un análisis guardado antes de la ficha: el precio de cada suministro
    como precio propio suyo."""
    o = contrato_actual_nuevo()
    o.precios_punto = {s.nombre: copy.deepcopy(s.contrato_actual) for s in sums
                       if s.contrato_actual is not None and s.contrato_actual.tipo}
    o.modalidad = None
    o.modalidad = o.modalidad_efectiva()
    return o


@dataclass
class EstudioGas:
    cliente: str = ""
    cif: str = ""
    ref: str = ""
    fecha: dt.date = None                     # del análisis
    fecha_inicio: dt.date = None              # inicio del suministro (cualquier día)
    incluir_alquiler: bool = True
    suministros: list = field(default_factory=list)          # [motor.Suministro]
    actual: OfertaGas = None                                  # ficha del contrato actual
    ofertas: list = field(default_factory=list)              # [OfertaGas]
    regulados: dict = field(default_factory=dict)            # datos_regulados_gas.parametros_motor
    mercado: dict = field(default_factory=dict)              # datos_mercado.congelar_gas
    curva_manual: dict = field(default_factory=dict)         # {"AAAA-MM": €/MWh}
    id_solicitud: int = None
    duraciones_solicitadas: list = field(default_factory=list)   # meses pedidos (informativo)
    avisos: list = field(default_factory=list)

    # ---- lo que usa el motor
    def parametros(self) -> dict:
        """Regulados congelados en el formato del motor (con '_anios' de claves enteras)."""
        p = copy.deepcopy(self.regulados)
        p["_anios"] = {int(a): d for a, d in (p.get("anios_gas") or {}).items()}
        return p

    def curva(self) -> dict:
        """{(año, mes): €/MWh}: la curva congelada con lo cambiado a mano encima."""
        c = {(f["anio"], f["mes"]): f.get("precio") for f in self.mercado.get("meses") or []}
        for clave, v in (self.curva_manual or {}).items():
            a, m = clave.split("-")
            c[(int(a), int(m))] = v
        return c

    def meses_horizonte(self) -> int:
        """Meses de curva necesarios: desde el inicio hasta el final de la oferta más tardía
        (ventanas completas de 12 meses, como el motor, y al menos 3 años)."""
        ini = self.fecha_inicio
        n = 36
        for o in self.ofertas:
            meses = max(1, min(motor.MAX_MESES, int(o.duracion_meses or 12)))
            inicio_o = o.fecha_inicio or ini
            desfase = (inicio_o.year - ini.year) * 12 + inicio_o.month - ini.month
            n = max(n, desfase + 12 * max(3, motor.n_ventanas(meses)) + 1)
        return n

    def anios_gas(self) -> list:
        """Años de gas que toca el horizonte."""
        primero = motor.anio_gas(self.fecha_inicio.year, self.fecha_inicio.month)
        fin = motor.sumar_meses(self.fecha_inicio, self.meses_horizonte())
        return list(range(primero, motor.anio_gas(fin.year, fin.month) + 1))


def aplicar_actual(e: EstudioGas) -> None:
    """Pone en cada suministro su precio del contrato actual (el propio o el de su tarifa)."""
    if e.actual is None:
        return
    for s in e.suministros:
        pr = e.actual.precio_de(s)
        s.contrato_actual = copy.deepcopy(pr) if pr is not None and pr.tipo else motor.Precio()


def calcular(e: EstudioGas) -> dict:
    """Resultado del motor con las ofertas que se pueden calcular (las de TTF o Brent no).
    Cada resultado lleva su OfertaGas en «objeto»."""
    aplicar_actual(e)
    ofertas = [o for o in e.ofertas if o.calculable()]
    res = motor.estudio(e.suministros, ofertas, e.parametros(), e.curva(), e.fecha_inicio,
                        e.incluir_alquiler)
    for r in res["ofertas"]:                  # la oferta de cada resultado (no por el nombre)
        r["objeto"] = ofertas[r["n"]]
    return res


# ------------------------------------------------------------------- JSON
def _fecha(v):
    return v.isoformat() if isinstance(v, dt.date) else None


def _de_fecha(v):
    return dt.date.fromisoformat(v) if v else None


def precio_de_dict(d: dict) -> motor.Precio:
    nombres = {f.name for f in fields(motor.Precio)}
    return motor.Precio(**{k: v for k, v in d.items() if k in nombres})


def suministro_a_dict(s: motor.Suministro) -> dict:
    return asdict(s)


def suministro_de_dict(d: dict) -> motor.Suministro:
    nombres = {f.name for f in fields(motor.Suministro)}
    x = {k: v for k, v in d.items() if k in nombres}
    x["contrato_actual"] = precio_de_dict(d.get("contrato_actual") or {})
    return motor.Suministro(**x)


def oferta_a_dict(o: OfertaGas) -> dict:
    d = asdict(o)
    d["puntos_excluidos"] = sorted(o.puntos_excluidos)
    d["fecha_inicio"] = _fecha(o.fecha_inicio)
    d["coberturas"] = [list(c) for c in o.coberturas]
    return d


def oferta_de_dict(d: dict) -> OfertaGas:
    nombres = {f.name for f in fields(OfertaGas)}
    x = {k: v for k, v in d.items() if k in nombres}
    x["precios"] = {k: precio_de_dict(v) for k, v in (d.get("precios") or {}).items()}
    x["precios_punto"] = {k: precio_de_dict(v) for k, v in (d.get("precios_punto") or {}).items()}
    x["puntos_excluidos"] = set(d.get("puntos_excluidos") or [])
    x["fecha_inicio"] = _de_fecha(d.get("fecha_inicio"))
    x["coberturas"] = [tuple(c) for c in (d.get("coberturas") or [(0.0, 0.0)] * 3)]
    return OfertaGas(**x)


def estudio_a_dict(e: EstudioGas) -> dict:
    d = {f.name: getattr(e, f.name) for f in fields(EstudioGas)}
    d.update(version=VERSION, producto="gas", fecha=_fecha(e.fecha),
             fecha_inicio=_fecha(e.fecha_inicio),
             suministros=[suministro_a_dict(s) for s in e.suministros],
             ofertas=[oferta_a_dict(o) for o in e.ofertas],
             actual=oferta_a_dict(e.actual) if e.actual is not None else None,
             regulados=copy.deepcopy(e.regulados), mercado=copy.deepcopy(e.mercado),
             curva_manual=dict(e.curva_manual or {}), avisos=list(e.avisos or []))
    d["regulados"].pop("_anios", None)
    return d


def estudio_de_dict(d: dict) -> EstudioGas:
    nombres = {f.name for f in fields(EstudioGas)}
    x = {k: copy.deepcopy(v) for k, v in d.items() if k in nombres}
    x["fecha"] = _de_fecha(d.get("fecha"))
    x["fecha_inicio"] = _de_fecha(d.get("fecha_inicio"))
    x["suministros"] = [suministro_de_dict(s) for s in d.get("suministros") or []]
    x["ofertas"] = [oferta_de_dict(o) for o in d.get("ofertas") or []]
    x["actual"] = (oferta_de_dict(d["actual"]) if d.get("actual")
                   else actual_de_suministros(x["suministros"]))   # guardados antes de la ficha
    if x.get("incluir_alquiler") is False:
        # ya no hay casilla (como electricidad): sin alquiler = alquiler 0 en cada suministro
        for s in x["suministros"]:
            s.alquiler_mes = 0.0
    x["incluir_alquiler"] = True
    return EstudioGas(**x)


def duplicar(o: OfertaGas, nombre: str = None, nueva_ronda: bool = False) -> OfertaGas:
    """Copia de una oferta (para «Duplicar» o «Nueva ronda»)."""
    nueva = oferta_de_dict(oferta_a_dict(o))
    nueva.es_actual = False
    if nueva_ronda:
        nueva.ronda = o.ronda + 1
    nueva.nombre_propio = nombre or (f"{o.nombre} (ronda {nueva.ronda})" if nueva_ronda
                                     else f"{o.nombre} (copia)")
    return nueva
