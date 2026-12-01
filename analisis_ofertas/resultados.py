# -*- coding: utf-8 -*-
"""
RESULTADOS DEL ANALISIS DE OFERTAS
==================================
Tablas para la app, el informe y el correo:
    comparativa       una fila por oferta: primer año (coste, €/MWh, variación frente al contrato
                      actual en esos meses y ranking) y periodo total (coste medio anual en su
                      duración frente al contrato actual en los mismos meses, ahorro, variación
                      y ranking)
    actual_primer_anio  coste y €/MWh del contrato actual en los 12 primeros meses
    mejores           oferta de menor coste anual de cada tipo (fijo / indexado)
    cuadro_mercado    precio previsto, OMIP, OMIE y SSAA por trimestre del horizonte
    escenarios        coste de cada oferta con OMIP ± X %
    apuntamientos     indexadas con el apuntamiento estimado y con el del cliente
    rondas            evolución de cada comercializadora entre rondas
Sin Streamlit.
"""

import statistics

from analisis_ofertas import comercializadoras as coms
from analisis_ofertas import calculo
from analisis_ofertas import modelo as mo


def _cierres(o: mo.Oferta) -> str:
    return "" if o.cierres_tipo == mo.SIN_CIERRES else (
        "cierres %" if o.cierres_tipo == mo.CIERRE_PCT else "cierres MW")


def tipo(o: mo.Oferta) -> str:
    return "Fijo" if o.modalidad == mo.FIJO else "Indexado"


def clave(o: mo.Oferta) -> int:
    """Identificador de una oferta dentro de un cálculo. No se usa el nombre porque dos ofertas
    pueden llamarse igual (p. ej. «EDP» a 36 y a 60 meses) y se pisarían en los rankings, las
    hojas del Excel o la selección del informe."""
    return id(o)


def comparativa(res: dict) -> list:
    """Una fila por oferta (en el orden del estudio)."""
    actual = res.get("actual")
    filas = []
    for r in res["ofertas"]:
        o = r.oferta
        act = actual.total_en(r.meses) * 12 / r.n_meses if actual and r.n_meses else None
        # primer año de la oferta (anualizado si dura menos de 12 meses) y el contrato actual en
        # esos mismos meses: la comparación homogénea del informe
        m1 = min(12, r.n_meses)
        coste1 = float(r.total_mes[:m1].sum()) if m1 else 0.0
        mwh1 = float(r.consumo[:m1].sum()) / 1000 if m1 else 0.0
        anio1 = coste1 * 12 / m1 if m1 else None
        act1 = actual.total_en(r.meses[:m1]) * 12 / m1 if actual and m1 else None
        filas.append({
            "anio1": anio1, "anio1_eur_mwh": coste1 / mwh1 if mwh1 else None,
            "actual_anio1": act1,
            "dif_anio1": (anio1 - act1) if act1 else None,
            "variacion_anio1": (anio1 / act1 - 1) if act1 else None,
            # clave: identifica la oferta aunque dos se llamen igual (no usar el nombre)
            "clave": clave(o),
            "nombre": o.nombre, "comercializadora": o.comercializadora, "producto": o.producto,
            "nombre_informe": coms.nombre_informe(o.comercializadora, o.modalidad, r.n_meses,
                                                  nombre=o.nombre),
            "gestor": o.gestor, "email_gestor": o.email_gestor, "ronda": o.ronda,
            "modalidad": o.modalidad, "tipo": tipo(o), "ssaa": o.resumen_ssaa(),
            "cierres": _cierres(o), "duracion": r.n_meses, "total": r.total, "mwh": r.mwh,
            "media_anual": r.media_anual, "eur_kwh": r.eur_mwh / 1000 if r.mwh else None,
            "actual_mismo_periodo": act,
            "ahorro": (act - r.media_anual) if act else None,
            "variacion": (r.media_anual / act - 1) if act else None,
            "incidencias": len(r.incidencias), "apuntamiento_cliente": len(r.apuntamiento_cliente),
            "inicio": r.meses[0] if r.meses else None})
    con_variacion = sorted((f for f in filas if f["variacion"] is not None), key=orden)
    for n, f in enumerate(con_variacion, start=1):
        f["ranking"] = n
    for n, f in enumerate(sorted(filas, key=orden_anio1), start=1):
        f["ranking_anio1"] = n
    for f in filas:
        f.setdefault("ranking", None)
    return filas


def orden_anio1(f: dict):
    """Ranking del primer año: la variación frente al contrato actual en esos mismos meses
    (sin contrato actual, el coste del primer año)."""
    v = f.get("variacion_anio1")
    return (v is None, v if v is not None else 0.0, f.get("anio1") or 0.0)


def actual_primer_anio(res: dict) -> dict:
    """{"total": €/año, "eur_mwh": €/MWh} del contrato actual en los 12 primeros meses del
    estudio (columna «Contrato actual» del informe)."""
    actual = res.get("actual")
    if not actual or not actual.n_meses:
        return {"total": None, "eur_mwh": None}
    m1 = min(12, actual.n_meses)
    coste = float(actual.total_mes[:m1].sum())
    mwh = float(actual.consumo[:m1].sum()) / 1000
    return {"total": coste * 12 / m1, "eur_mwh": coste / mwh if mwh else None}


def orden(f: dict):
    """Criterio del ranking y de la mejor oferta: la variación frente al contrato actual en los
    mismos meses. Con duraciones distintas el coste medio anual no es comparable (una oferta a 36
    meses promedia años más baratos que una a 24). Sin contrato actual, el coste medio anual."""
    v = f.get("variacion")
    return (v is None, v if v is not None else 0.0, f.get("media_anual") or 0.0)


def mejores(filas: list) -> dict:
    """{"Fijo": fila, "Indexado": fila} con más ahorro frente al contrato actual (en %)."""
    salida = {}
    for t in ("Fijo", "Indexado"):
        de_tipo = [f for f in filas if f["tipo"] == t and f["media_anual"]]
        if de_tipo:
            salida[t] = min(de_tipo, key=orden)
    return salida


def cuadro_mercado(e: mo.Estudio, ctx: calculo.Contexto = None, n_meses: int = None) -> list:
    """Precio previsto, OMIP, media de OMIE y SSAA (€/MWh) por trimestre del horizonte."""
    ctx = ctx or calculo.Contexto(e)
    n = n_meses or e.horizonte()
    trimestres = {}
    for k in range(n):
        f = mo.sumar_meses(e.inicio, k)
        clave = (f.year, (f.month - 1) // 3 + 1)
        previsto, omip = ctx.mercado(f.year, f.month)
        fila = e.mercado.get(f"{f.year}-{f.month:02d}") or {}
        t = trimestres.setdefault(clave, {"previsto": [], "omip": [], "omie": [], "ssaa": []})
        t["previsto"].append(previsto)
        if omip:
            t["omip"].append(omip)
        if fila.get("omie_media") is not None:
            t["omie"].append(fila["omie_media"])
        t["ssaa"].append(ctx.ssaa(f.year, f.month))
    return [{"trimestre": f"Q{q}-{a % 100:02d}", "anio": a, "q": q,
             **{k: (statistics.mean(v) if v else None) for k, v in t.items()}}
            for (a, q), t in sorted(trimestres.items())]


def _copia(e: mo.Estudio) -> mo.Estudio:
    return mo.estudio_de_dict(mo.estudio_a_dict(e))


def escenarios(e: mo.Estudio, variaciones=(-0.2, -0.1, 0.0, 0.1, 0.2)) -> list:
    """Coste medio anual y variación frente al actual de cada oferta con el OMIP de todos los
    meses multiplicado por (1 + x). [{"variacion_omip": x, "filas": comparativa}]."""
    salida = []
    for x in variaciones:
        c = _copia(e)
        for clave, fila in c.mercado.items():
            omip = c.omip_manual.get(clave, fila.get("omip"))
            if omip:
                c.omip_manual[clave] = omip * (1 + x)
        salida.append({"variacion_omip": x, "filas": comparativa(calculo.calcular(c))})
    return salida


def apuntamientos(e: mo.Estudio) -> list:
    """Indexadas: coste medio anual con el apuntamiento estimado en todos los CUPS y con el del
    cliente en los que tienen curva válida. Vacío si ningún CUPS tiene curva válida."""
    con_curva = [s.cups for s in e.suministros if e.ap_cliente.get(s.cups)]
    if not con_curva:
        return []
    est, cli = _copia(e), _copia(e)
    for s in est.suministros:
        s.apuntamiento = mo.ESTIMADO
    for s in cli.suministros:
        s.apuntamiento = mo.CLIENTE if s.cups in con_curva else mo.ESTIMADO
    r_est, r_cli = calculo.calcular(est), calculo.calcular(cli)
    salida = []
    for a, b in zip(r_est["ofertas"], r_cli["ofertas"]):
        if not a.oferta.indexada:
            continue
        salida.append({"nombre": a.oferta.nombre, "comercializadora": a.oferta.comercializadora,
                       "estimado": a.media_anual, "cliente": b.media_anual,
                       "diferencia": b.media_anual - a.media_anual,
                       "variacion": (b.media_anual / a.media_anual - 1) if a.media_anual else None,
                       "cups_con_curva": len(con_curva)})
    return salida


def rondas_con_ofertas(res: dict) -> list:
    """Rondas (1, 2, 3…) que tienen alguna oferta, de menor a mayor."""
    return sorted({int(r.oferta.ronda or 1) for r in res["ofertas"]})


def ofertas_de_ronda(res: dict, ronda: int) -> list:
    """Posiciones (en res["ofertas"]) de las ofertas de esa ronda, en el orden del estudio."""
    return [i for i, r in enumerate(res["ofertas"]) if int(r.oferta.ronda or 1) == int(ronda)]


def solo_ofertas(res: dict, posiciones: list) -> dict:
    """El resultado del cálculo con solo esas ofertas (posiciones en res["ofertas"]) y el
    contrato actual, en el orden del estudio."""
    elegidas = set(posiciones)
    return dict(res, ofertas=[r for i, r in enumerate(res["ofertas"]) if i in elegidas])


def _clave_com(o) -> str:
    return (o.comercializadora or "").strip().upper()


def mejora_ronda_anterior(res: dict, posiciones: list) -> dict:
    """{clave: {"anterior", "ronda_anterior", "anio1_anterior", "dif", "variacion"}} de las
    ofertas elegidas (posiciones en res["ofertas"]) que tienen una oferta anterior de la misma
    comercializadora en una ronda previa: la más reciente de las rondas anteriores,
    preferiblemente con la misma modalidad y duración. Compara el coste del primer año
    (anualizado)."""
    filas = {f["clave"]: f for f in comparativa(res)}
    salida = {}
    for i in posiciones:
        if not 0 <= i < len(res["ofertas"]):
            continue
        r = res["ofertas"][i]
        o = r.oferta
        ronda = int(o.ronda or 1)
        previas = [x for x in res["ofertas"] if _clave_com(x.oferta) == _clave_com(o)
                   and int(x.oferta.ronda or 1) < ronda]
        if not previas:
            continue

        def afinidad(x):
            return (x.oferta.modalidad == o.modalidad and x.n_meses == r.n_meses,
                    x.n_meses == r.n_meses, x.oferta.modalidad == o.modalidad,
                    int(x.oferta.ronda or 1))
        previa = max(previas, key=afinidad)
        ahora, antes = filas[clave(o)]["anio1"], filas[clave(previa.oferta)]["anio1"]
        if not antes:
            continue
        salida[clave(o)] = {"anterior": previa.oferta.nombre,
                          "ronda_anterior": int(previa.oferta.ronda or 1),
                          "anio1_anterior": antes, "dif": ahora - antes,
                          "variacion": ahora / antes - 1}
    return salida


def rondas(filas: list) -> list:
    """Comercializadoras con más de una ronda: [{"comercializadora", "rondas": [filas]}]."""
    por_com = {}
    for f in filas:
        por_com.setdefault((f["comercializadora"] or "").strip().upper(), []).append(f)
    salida = []
    for com, lista in por_com.items():
        if len({f["ronda"] for f in lista}) > 1:
            salida.append({"comercializadora": lista[0]["comercializadora"],
                           "rondas": sorted(lista, key=lambda f: (f["ronda"], f["duracion"]))})
    return salida


def nombre_serie(r: calculo.ResultadoOferta) -> str:
    """Nombre de una oferta en la gráfica, como en el PDF y el Excel: nombre corto de la
    comercializadora · modalidad · duración («ENDESA · Fijo · 12M»)."""
    o = r.oferta
    return coms.nombre_informe(o.comercializadora, o.modalidad, r.n_meses, nombre=o.nombre)


def coste_mensual(res: dict, elegidas: list) -> dict:
    """Evolución del coste mensual (sin IVA, todos los CUPS) del contrato actual y de las
    ofertas elegidas (ResultadoOferta), para la gráfica del PDF y del Excel. Cada serie llega
    hasta donde dura (None en los meses que no son suyos); el contrato actual va proyectado al
    horizonte. {"meses": [(año, mes)], "series": [{"nombre", "actual", "resultado",
    "valores"}]}."""
    actual = res.get("actual")
    lista = ([(actual, True)] if actual else []) + [(r, False) for r in elegidas]
    meses = sorted({am for r, _ in lista for am in r.meses})
    series = []
    for r, es_actual in lista:
        tm = r.total_mes
        idx = {am: i for i, am in enumerate(r.meses)}
        series.append({"nombre": "Contrato actual" if es_actual else nombre_serie(r),
                       "actual": es_actual, "resultado": r,
                       "valores": [float(tm[idx[am]]) if am in idx else None for am in meses]})
    return {"meses": meses, "series": series}
