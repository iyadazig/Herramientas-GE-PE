# -*- coding: utf-8 -*-
"""
RESULTADOS DEL ANÁLISIS DE OFERTAS DE GAS (sin Streamlit)
=========================================================
Tablas para la app y los informes, a partir de modelo.calcular (motor.estudio):
    comparativa       una fila por oferta: primer año (coste, €/MWh, variación frente al contrato
                      actual en esos días y ranking dentro de fijas o indexadas) y periodo total
                      (media anual en su duración frente al contrato actual en los mismos días)
    mejores           oferta de menor variación del primer año de cada tipo (Fija / Indexada)
    coste_suministros coste del primer año de cada suministro con cada oferta y el actual
    detalle_mensual   conceptos mes a mes de un suministro con una oferta (año 1)
    coste_mensual     coste mensual de la cartera del actual y de las ofertas (gráficas)
    escenarios        coste de cada oferta con la curva de MIBGAS × (1 + x)
    cuadro_mercado    MIBGAS previsto por trimestre de cada año que cubren las ofertas
    rondas            evolución de cada comercializadora entre rondas
"""

import copy

from analisis_gas import modelo as mo
from analisis_gas import motor

CONCEPTOS = [("energia", "Energía"), ("peaje_variable", "Término variable"),
             ("otros_variables", "Otros variables"), ("termino_fijo", "Término fijo"),
             ("fee", "Fee"), ("cuota_gts", "Cuota GTS"), ("tasa_cnmc", "Tasa CNMC"),
             ("alquiler", "Alquiler"), ("ieh", "Impuesto sobre Hidrocarburos")]


def comparativa(res: dict) -> list:
    """Una fila por oferta, en el orden del ranking del primer año."""
    filas = []
    for r in res["ofertas"]:
        o = r.get("objeto")
        filas.append({
            "n": r["n"], "oferta": r["oferta"], "objeto": o,
            "comercializadora": o.comercializadora if o else r["oferta"],
            "tipo": r["tipo"], "duracion": r["duracion_meses"], "inicio": r["fecha_inicio"],
            "ronda": int(getattr(o, "ronda", 1) or 1), "validez": r.get("validez"),
            "puntos_ofertados": r["puntos_ofertados"],
            "anio1": r["total"], "actual_anio1": r["actual_mismo_periodo_anios"][0],
            "eur_mwh": r["eur_mwh"], "variacion": r["variacion"],
            "variacion_pct": r["variacion_pct"], "ahorro": r["ahorro"],
            "ranking_anio1": r["ranking_anio1"],
            "total_periodo": r["total_periodo"], "actual_total_periodo": r["actual_total_periodo"],
            "media_periodo": r["media_periodo"], "actual_periodo": r["actual_mismo_periodo"],
            "diferencia_periodo": r["diferencia_periodo"],
            "diferencia_periodo_pct": r["diferencia_periodo_pct"],
            "ranking_periodo": r["ranking_periodo"]})
    return filas


def mejores(filas: list) -> dict:
    """{"Fija": fila, "Indexada": fila} de menor variación del primer año (o None)."""
    return {t: min((f for f in filas if f["tipo"] == t), key=lambda f: f["variacion"],
                   default=None) for t in ("Fija", "Indexada")}


def coste_suministros(res: dict) -> list:
    """Una fila por suministro: coste del primer año con el contrato actual (desde el inicio
    del estudio) y con cada oferta (en sus fechas), y si la oferta lo incluye."""
    filas = []
    for nombre, act in res["actual"]["puntos"].items():
        fila = {"suministro": nombre, "consumo": act["consumo"], "actual": act["total"],
                "ofertas": {}}
        for r in res["ofertas"]:
            p = r["puntos"][nombre]
            fila["ofertas"][r["n"]] = {"total": p["total"], "ofertado": p["ofertado"],
                                       "eur_mwh": p["total"] / p["consumo"] * 1000
                                       if p["consumo"] else 0.0}
        filas.append(fila)
    return filas


def detalle_mensual(e: mo.EstudioGas, nombre_suministro: str, oferta: mo.OfertaGas = None
                    ) -> list:
    """Conceptos de cada mes del primer año de un suministro con una oferta (o con el contrato
    actual si oferta es None), como la hoja «Detalle mensual» de la plantilla. Suma = año 1."""
    mo.aplicar_actual(e)
    s = next(x for x in e.suministros if x.nombre == nombre_suministro)
    ini = (oferta.fecha_inicio if oferta and oferta.fecha_inicio else None) or e.fecha_inicio
    pr = s.contrato_actual
    if oferta is not None and s.nombre not in oferta.puntos_excluidos:
        propio = oferta.precio_de(s)
        if propio is not None and propio.definido():
            pr = propio
    cob = oferta.cobertura(1) if oferta is not None and pr is not s.contrato_actual else (0, 0)
    par, curva = e.parametros(), e.curva()
    filas = []
    for k in range(12):
        a, b = motor.sumar_meses(ini, k), motor.sumar_meses(ini, k + 1)
        c = motor.coste_ventana(s, pr, par, curva, a, b, e.incluir_alquiler, anio=1,
                                cobertura=cob)
        filas.append(dict(c, desde=a, hasta=b))
    return filas


def coste_mensual(e: mo.EstudioGas, elegidas: list = None, nombre=None) -> dict:
    """Coste mensual de la cartera (sin IVA) del contrato actual y de las ofertas elegidas
    (OfertaGas; por defecto todas las calculables) durante su duración, para las gráficas.
    {"meses": [(año, mes, desde)], "series": [{"nombre", "actual", "valores"}]}."""
    mo.aplicar_actual(e)
    par, curva = e.parametros(), e.curva()
    ofertas = [o for o in (elegidas if elegidas is not None else e.ofertas) if o.calculable()]
    n = max([12] + [int(o.duracion_meses or 12) for o in ofertas])
    ini = e.fecha_inicio
    meses = [motor.sumar_meses(ini, k) for k in range(n)]

    def serie(precio_de, desde, duracion, cobertura):
        """Coste de cada mes de la gráfica: la parte del mes que cae en el contrato, partida por
        sus ventanas de 12 meses (cada una con los precios de su año), como el motor."""
        fin = motor.sumar_meses(desde, duracion)
        valores = []
        for k, a in enumerate(meses):
            b = motor.sumar_meses(ini, k + 1)
            lo, hi = max(a, desde), min(b, fin)
            if lo >= hi:
                valores.append(None)
                continue
            total = 0.0
            w = 0
            while motor.sumar_meses(desde, 12 * w) < hi:
                v0, v1 = motor.sumar_meses(desde, 12 * w), motor.sumar_meses(desde, 12 * (w + 1))
                x0, x1 = max(lo, v0), min(hi, v1)
                if x0 < x1:
                    for s in e.suministros:
                        pr, cob = precio_de(s)
                        total += motor.coste_ventana(
                            s, pr, par, curva, x0, x1, e.incluir_alquiler, anio=w + 1,
                            cobertura=cobertura(w + 1) if cob else (0, 0))["total"]
                w += 1
            valores.append(total)
        return valores

    series = [{"nombre": "Contrato actual", "actual": True,
               "valores": serie(lambda s: (s.contrato_actual, False), ini, n, None)}]
    for o in ofertas:
        def precio_de(s, o=o):
            pr = o.precio_de(s)
            if s.nombre in o.puntos_excluidos or pr is None or not pr.definido():
                return s.contrato_actual, False
            return pr, True
        series.append({"nombre": nombre(o) if nombre else f"{o.nombre} · {o.duracion_meses} M",
                       "actual": False,
                       "valores": serie(precio_de, o.fecha_inicio or ini,
                                        int(o.duracion_meses or 12), o.cobertura)})
    return {"meses": [(m.year, m.month, m) for m in meses], "series": series}


def escenarios(e: mo.EstudioGas, variaciones=(-0.2, -0.1, 0.0, 0.1, 0.2)) -> list:
    """Comparativa con todos los precios de la curva multiplicados por (1 + x).
    [{"variacion": x, "filas": comparativa}]. Las fijas no cambian; las indexadas, sí."""
    salida = []
    for x in variaciones:
        c = copy.deepcopy(e)
        c.curva_manual = {f"{a}-{m:02d}": v * (1 + x) for (a, m), v in e.curva().items()
                          if v is not None}
        salida.append({"variacion": x, "filas": comparativa(mo.calcular(c))})
    return salida


def solo_ofertas(res: dict, numeros) -> dict:
    """El resultado con solo esas ofertas (su nº, r["n"]) y el contrato actual, para el informe:
    el ranking (dentro de fijas e indexadas) y la mejor oferta se calculan entre ellas."""
    elegidas = set(numeros)
    ofertas = [dict(r) for r in res["ofertas"] if r["n"] in elegidas]
    for tipo in ("Fija", "Indexada"):
        grupo = [r for r in ofertas if r["tipo"] == tipo]
        for campo, clave in (("ranking_anio1", "variacion"),
                             ("ranking_periodo", "diferencia_periodo_pct")):
            for i, r in enumerate(sorted(grupo, key=lambda x: x[clave]), 1):
                r[campo] = i
    mejor = {t: next((r for r in ofertas if r["tipo"] == t and r["ranking_anio1"] == 1), None)
             for t in ("Fija", "Indexada")}
    return dict(res, ofertas=ofertas, mejor_oferta=mejor)


def _ronda(r: dict) -> int:
    return int(getattr(r.get("objeto"), "ronda", 1) or 1)


def _com(r: dict) -> str:
    return (getattr(r.get("objeto"), "comercializadora", "") or "").strip().upper()


def rondas_con_ofertas(res: dict) -> list:
    """Rondas (1, 2, 3…) que tienen alguna oferta, de menor a mayor."""
    return sorted({_ronda(r) for r in res["ofertas"]})


def ofertas_de_ronda(res: dict, ronda: int) -> list:
    """Nº (r["n"]) de las ofertas de esa ronda."""
    return [r["n"] for r in res["ofertas"] if _ronda(r) == ronda]


def mejora_ronda_anterior(res: dict, numeros) -> dict:
    """{n: {"anterior", "ronda_anterior", "anio1_anterior", "dif", "variacion"}} de las ofertas
    elegidas (su nº) que tienen una oferta de la misma comercializadora en una ronda anterior:
    la más reciente, preferiblemente con la misma modalidad y duración (como electricidad).
    Compara el coste del primer año."""
    por_n = {r["n"]: r for r in res["ofertas"]}
    salida = {}
    for n in numeros:
        r = por_n.get(n)
        if r is None:
            continue
        o, ronda = r["objeto"], _ronda(r)
        previas = [x for x in res["ofertas"] if _com(x) == _com(r) and _ronda(x) < ronda]
        if not previas:
            continue

        def afinidad(x):
            misma_mod = x["objeto"].modalidad_efectiva() == o.modalidad_efectiva()
            misma_dur = x["duracion_meses"] == r["duracion_meses"]
            return (misma_mod and misma_dur, misma_dur, misma_mod, _ronda(x))
        previa = max(previas, key=afinidad)
        antes = previa["total"]
        if not antes:
            continue
        salida[n] = {"anterior": previa["oferta"], "ronda_anterior": _ronda(previa),
                     "anio1_anterior": antes, "dif": r["total"] - antes,
                     "variacion": r["total"] / antes - 1}
    return salida


def rondas(filas: list) -> list:
    """Comercializadoras con más de una ronda: [{"comercializadora", "rondas": [filas]}]."""
    por_com = {}
    for f in filas:
        por_com.setdefault((f["comercializadora"] or "").strip().upper(), []).append(f)
    return [{"comercializadora": lista[0]["comercializadora"],
             "rondas": sorted(lista, key=lambda f: (f["ronda"], f["duracion"]))}
            for lista in por_com.values() if len({f["ronda"] for f in lista}) > 1]


def meses_ofertas(e: mo.EstudioGas, ofertas: list = None) -> list:
    """(año, mes) que cubre alguna oferta calculable (de `ofertas`, por defecto todas; o los 12
    primeros si no hay ofertas)."""
    meses = set()
    for o in [x for x in (e.ofertas if ofertas is None else ofertas) if x.calculable()] or [None]:
        ini = (o.fecha_inicio if o is not None and o.fecha_inicio else None) or e.fecha_inicio
        n = int(o.duracion_meses or 12) if o is not None else 12
        for a, m, _, _ in motor.tramos(ini, motor.sumar_meses(ini, n)):
            meses.add((a, m))
    return sorted(meses)


def cuadro_mercado(e: mo.EstudioGas, ofertas: list = None) -> dict:
    """MIBGAS previsto (€/MWh) por trimestre de cada año natural que cubren las ofertas (solo
    los trimestres con algún mes suyo) y la media anual de esos meses.
    {"anios": [...], "trimestres": {año: {1..4: precio o None}}, "medias": {año: precio}}."""
    curva = e.curva()
    por_anio = {}
    for a, m in meses_ofertas(e, ofertas):
        v = curva.get((a, m))
        if v is not None:
            por_anio.setdefault(a, []).append((m, v))
    anios = sorted(por_anio)
    trim = {a: {q: None for q in range(1, 5)} for a in anios}
    for a in anios:
        for q in range(1, 5):
            v = [x for m, x in por_anio[a] if (m - 1) // 3 + 1 == q]
            trim[a][q] = sum(v) / len(v) if v else None
    medias = {a: sum(x for _, x in por_anio[a]) / len(por_anio[a]) for a in anios}
    return {"anios": anios, "trimestres": trim, "medias": medias}
