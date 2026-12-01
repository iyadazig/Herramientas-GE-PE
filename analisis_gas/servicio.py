# -*- coding: utf-8 -*-
"""
SERVICIO DEL ANÁLISIS DE OFERTAS DE GAS (sin Streamlit)
=======================================================
- Crear el estudio desde una solicitud de gas guardada o desde las fichas de la plantilla de
  suministros de gas (ofertas/plantilla.py): tarifa «RL06»/«RLTB.6» → «RL.6», perfil mensual
  (perfil_gas), Qd, telemedida (o término fijo «Variable» = por capacidad), Impuesto sobre
  Hidrocarburos (tipo y % del consumo), inicio y duraciones pedidas.
- Congelar los datos regulados de gas (por año de gas) y la curva de OMIP (FGE) que usa.
- Controles antes de dar por bueno el resultado y resumen para guardarlo en almacen.
"""

import datetime as dt

import datos_mercado as dm
import datos_regulados_gas as drg
from analisis_gas import modelo as mo
from analisis_gas import motor

VERSION = 1
# Impuesto sobre Hidrocarburos de la solicitud → uso del motor
USO_IEH = {"reducido": "Profesional", "general": "General", "exento": "Exento"}


# ------------------------------------------------------------------- desde la solicitud
def tarifa_rl(tarifa) -> str:
    """«RL06», «RLTB.6», «RL.6» → «RL.6» ('' si no es un peaje RL.1-RL.7)."""
    from ofertas import solicitud as so
    n = so.grupo_rl(tarifa)
    return f"RL.{n}" if n and 1 <= n <= 7 else ""


def uso_ieh(texto) -> str:
    t = str(texto or "").lower()
    return next((uso for clave, uso in USO_IEH.items() if clave in t), "Profesional")


def suministro_de_ficha(f: dict) -> motor.Suministro:
    """Ficha de una solicitud de gas (o de la plantilla) → suministro del motor, con el contrato
    actual vacío (se rellena en el análisis)."""
    from ofertas import solicitud as so
    perfil = f.get("perfil_gas") or {}
    consumo = [float((perfil.get(m) or perfil.get(str(m)) or {}).get("kwh") or 0)
               for m in range(1, 13)]
    t = f.get("tecnicos") or {}
    c = f.get("consideraciones") or {}
    tarifa = tarifa_rl(f.get("tarifa")) or f"RL.{so.grupo_rl_de_consumo(sum(consumo))}"
    pct = c.get("pct_ieh")
    return motor.Suministro(
        nombre=f.get("alias") or f.get("cups") or "", tarifa=tarifa,
        contrato_actual=motor.Precio(), consumo_mensual=consumo, cups=f.get("cups") or "",
        telemedida=bool(t.get("telemedida")) or t.get("termino_fijo") == so.VARIABLE,
        qd=float(t.get("qd") or 0), uso_ieh=uso_ieh(c.get("ieh")),
        pct_ieh=None if pct in (None, "") else float(pct) / 100)


def _nombres_unicos(sums: list) -> None:
    """El motor identifica los puntos por su nombre: si se repite, se añade el CUPS."""
    vistos = {}
    for s in sums:
        vistos[s.nombre] = vistos.get(s.nombre, 0) + 1
    for s in sums:
        if vistos[s.nombre] > 1 and s.cups:
            s.nombre = f"{s.nombre} ({s.cups[-6:]})"


def suministros_de_fichas(fichas: list) -> list:
    sums = [suministro_de_ficha(f) for f in fichas if (f.get("tipo") or "gas") == "gas"]
    _nombres_unicos(sums)
    return sums


def inicio_por_defecto(hoy: dt.date) -> dt.date:
    return motor.sumar_meses(dt.date(hoy.year, hoy.month, 1), 1)


def estudio_desde_fichas(fichas: list, cliente: str = "", inicio: dt.date = None,
                         hoy: dt.date = None) -> mo.EstudioGas:
    hoy = hoy or dt.date.today()
    e = mo.EstudioGas(cliente=cliente, fecha=hoy, fecha_inicio=inicio or inicio_por_defecto(hoy),
                      suministros=suministros_de_fichas(fichas),
                      actual=mo.contrato_actual_nuevo())
    e.cif = next((f.get("cif") for f in fichas if f.get("cif")), "")
    return e


def estudio_desde_solicitud(sol: dict, hoy: dt.date = None) -> mo.EstudioGas:
    """sol: almacen.solicitud(id) de gas. Inicio = la fecha prevista de la solicitud;
    duraciones pedidas, informativas (y las de las ofertas nuevas)."""
    from ofertas import solicitud as so
    fichas = sol["datos"]["suministros"]
    inicio, duraciones = None, []
    for f in fichas:
        c = f.get("consideraciones") or {}
        if c.get("inicio") and not inicio:
            inicio = dt.datetime.strptime(c["inicio"], "%d/%m/%Y").date()
        for fin in so.plazos(c):
            meses = so.meses_de_plazo(c.get("inicio"), fin)
            if meses and meses not in duraciones:
                duraciones.append(meses)
    e = estudio_desde_fichas(fichas, sol.get("cliente") or "", inicio, hoy)
    e.id_solicitud = sol.get("id")
    e.ref = sol.get("ref") or ""
    e.duraciones_solicitadas = sorted(duraciones)
    return e


# ------------------------------------------------------------------- datos congelados
def congelar_regulados(e: mo.EstudioGas, guardados: dict = None) -> list:
    """Datos regulados de los años de gas del horizonte. Avisos de los años que son copia."""
    e.regulados = drg.parametros_motor(e.anios_gas(), guardados)
    avisos = []
    g = drg._guardados() if guardados is None else guardados
    for ag in e.anios_gas():
        d = drg.datos_anio_gas(ag, g)
        if d["origen"] == "copia":
            avisos.append(f"Año de gas {ag}: sin datos publicados, se usan los de "
                          f"{d['copia_de']} (Administración → Datos regulados → Gas natural).")
    return avisos


def congelar_mercado(e: mo.EstudioGas, ruta_omip=None, fecha_sesion: dt.date = None) -> list:
    """Curva de OMIP de gas del horizonte (la sesión ya congelada, si la hay)."""
    if fecha_sesion is None and e.mercado.get("sesion_omip"):
        fecha_sesion = dt.date.fromisoformat(e.mercado["sesion_omip"])
    try:
        e.mercado = dm.congelar_gas(e.fecha_inicio, e.meses_horizonte(), fecha_sesion, ruta_omip)
    except dm.DatosMercado as err:
        return [f"Curva de OMIP de gas: {err} Rellénala a mano en «Mercado»."]
    sin = [f for f in e.mercado["meses"] if f["aviso"]]
    if sin:
        return [f"{len(sin)} meses sin cotización de OMIP: se repite el último precio (desde "
                f"{sin[0]['mes']:02d}/{sin[0]['anio']}). Revísalos en «Mercado»."]
    return []


def completar_mercado(e: mo.EstudioGas, ruta_omip=None) -> list:
    """Si una oferta alarga el horizonte, amplía la curva con la misma sesión."""
    tiene = {(f["anio"], f["mes"]) for f in e.mercado.get("meses") or []}
    faltan = [m for m in dm.meses_horizonte(e.fecha_inicio, e.meses_horizonte()) if m not in tiene]
    if not faltan or not e.mercado.get("meses"):
        return []
    previos = list(e.mercado["meses"])
    avisos = congelar_mercado(e, ruta_omip)
    if not e.mercado.get("meses"):                 # sin fichero: se conserva lo que había
        e.mercado["meses"] = previos
    return avisos


def preparar(e: mo.EstudioGas, guardados: dict = None, ruta_omip=None) -> list:
    """Congela regulados y curva al crear el estudio. Devuelve los avisos."""
    return congelar_regulados(e, guardados) + congelar_mercado(e, ruta_omip)


# ------------------------------------------------------------------- controles
def controles(e: mo.EstudioGas, res: dict = None) -> list:
    """Avisos para revisar antes de dar por bueno el resultado."""
    from ofertas import solicitud as so
    mo.aplicar_actual(e)
    avisos = []
    par = e.parametros()
    for s in e.suministros:
        consumo = sum(s.perfil())
        anio = par["_anios"].get(min(par["_anios"])) if par.get("_anios") else None
        rango = ((anio or {}).get("tarifas") or {}).get(s.tarifa) or {}
        if s.tarifa not in motor.TARIFAS:
            avisos.append(f"{s.nombre}: tarifa «{s.tarifa}» no válida (RL.1 a RL.7).")
        elif rango and not (rango["consumo_min"] <= consumo <= rango["consumo_max"]):
            avisos.append(f"{s.nombre}: {consumo:,.0f} kWh/año no está en el rango de la "
                          f"{s.tarifa} ({rango['consumo_min']:,.0f}–{rango['consumo_max']:,.0f})."
                          .replace(",", "."))
        if (s.telemedida or s.tarifa == "RL.7") and not s.qd:
            avisos.append(f"{s.nombre}: término fijo por capacidad sin Qd (kWh/día).")
        if consumo > so.UMBRAL_TELEMEDIDA and not s.telemedida and s.tarifa != "RL.7":
            avisos.append(f"{s.nombre}: con más de 5 GWh/año la telemedida es obligatoria.")
        if not s.contrato_actual.definido():
            avisos.append(f"{s.nombre}: falta el precio del contrato actual.")
    curva = e.curva()
    if any(p.tipo == "Indexado MIBGAS" for s in e.suministros for p in [s.contrato_actual]) or \
            any(p.tipo == "Indexado MIBGAS" for o in e.ofertas
                for p in list(o.precios.values()) + list(o.precios_punto.values())):
        vacios = [k for k, v in curva.items() if v is None]
        if vacios:
            avisos.append(f"Hay ofertas indexadas y {len(vacios)} meses sin precio de mercado.")
    for o in e.ofertas:
        if not o.calculable():
            avisos.append(f"{o.nombre}: indexada a {o.indice}; el motor solo calcula MIBGAS "
                          "(PVB). No se incluye en el resultado.")
        sin_precio = [s.nombre for s in e.suministros
                      if s.nombre not in o.puntos_excluidos
                      and not (o.precio_de(s) and o.precio_de(s).definido())]
        if sin_precio and len(sin_precio) < len(e.suministros):
            avisos.append(f"{o.nombre}: sin precio para {', '.join(sin_precio)}: se toma el "
                          "contrato actual en esas fechas (oferta parcial).")
        elif sin_precio:
            avisos.append(f"{o.nombre}: no tiene precio para ningún suministro.")
        if e.duraciones_solicitadas and o.duracion_meses not in e.duraciones_solicitadas:
            avisos.append(f"{o.nombre}: {o.duracion_meses} meses, que no es ninguna de las "
                          "duraciones pedidas en la solicitud ("
                          + ", ".join(str(m) for m in e.duraciones_solicitadas) + ").")
    return avisos


# ------------------------------------------------------------------- guardar
def resumen(e: mo.EstudioGas, res: dict, estado: str = "En curso", ref: str = "") -> dict:
    """Fila de almacen.analisis_ofertas (producto «gas»). Mejor oferta: la de menor coste del
    año 1 frente al contrato actual."""
    mejor = min(res.get("ofertas") or [], key=lambda r: r["variacion"], default=None)
    return {"producto": "gas", "id_solicitud": e.id_solicitud, "ref": ref or e.ref,
            "cliente": e.cliente, "cups": [s.cups or s.nombre for s in e.suministros],
            "consumo": round(sum(sum(s.perfil()) for s in e.suministros)),
            "inicio": e.fecha_inicio.isoformat() if e.fecha_inicio else None,
            "ofertas": len(e.ofertas), "ronda": max((o.ronda for o in e.ofertas), default=1),
            "comercializadoras": [o.comercializadora for o in e.ofertas],
            "mejor": (f"{mejor['oferta']} {mejor['duracion_meses']} m" if mejor else None),
            "ahorro": mejor["ahorro"] if mejor else None, "estado": estado}


def datos(e: mo.EstudioGas, ref: str = "") -> dict:
    return {"version": VERSION, "producto": "gas", "ref": ref, "estudio": mo.estudio_a_dict(e)}


def estudio_de_datos(d: dict) -> mo.EstudioGas:
    return mo.estudio_de_dict(d.get("estudio", d))
