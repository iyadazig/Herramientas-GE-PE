# -*- coding: utf-8 -*-
"""
DATOS DE EJEMPLO para enseñar o probar «Estudios» (todo ficticio)
================================================================
Guarda en la base de datos de la carpeta que se indique:
  - una solicitud de ofertas de electricidad completa (2 suministros 6.1TD y 3.0TD, perfil de
    12 meses por periodo, potencias, consideraciones, Excel y texto del correo);
  - una solicitud de gas natural completa (3 suministros RL.4/RL.5 con Qd, telemedida, IEH
    exento al 60 % en uno, Excel y correo);
  - un análisis de electricidad guardado desde la primera (contrato actual, 3 ofertas —fijo 12 y
    24 meses e indexado Pass-Through—, informes Excel y PDF);
  - un análisis de gas guardado desde la segunda (contrato actual, 3 ofertas —fija, indexada
    con coberturas a 18 meses y una 2.ª ronda— e informes si ya existen).
Usa los datos de mercado y regulados de este PC (OMIP, OMIE, ESIOS). Cliente, CUPS, precios y
consumos son inventados («EJEMPLO»).

Uso (nunca contra la base de datos de la oficina, salvo que se quiera de verdad):
    python -m herramientas.datos_ejemplo --carpeta RUTA_DE_LA_CARPETA_DE_DATOS [--usuario prueba]
Si la carpeta es la de datos por defecto (config.CARPETA_DATOS), pide --forzar.
"""

import argparse
import datetime as dt
import sys
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import config  # noqa: E402

CLIENTE_E = "EJEMPLO · Colegios Ficticios S.L."
CLIENTE_G = "EJEMPLO · Polideportivos Ficticios S.A."
REF_E, REF_G = "EJEMPLO-ELEC-01", "EJEMPLO-GAS-01"
INICIO = dt.date(2027, 1, 1)
MESES = range(1, 13)


# ------------------------------------------------------------------- solicitudes
def _cabecera(producto: str, ref: str) -> dict:
    from ofertas import solicitud as so
    hoy = dt.date.today()
    return {"ref": ref, "fecha": hoy.strftime("%d/%m/%Y"), "gestor": "Técnico de ejemplo",
            "telefono": so.TELEFONO_GEYPE, "email": "ejemplo@example.com",
            "producto": so.PRODUCTOS[producto], "producto_tipo": producto,
            "recepcion_desde": hoy.strftime("%d/%m/%Y"),
            "recepcion_hasta": (hoy + dt.timedelta(days=14)).strftime("%d/%m/%Y"),
            "recepcion_hora": "12:00"}


def _ficha_electricidad(cups, alias, tarifa, potencias, base):
    """Perfil por periodo con más consumo en invierno y P6 de noche/fin de semana."""
    from ofertas import solicitud as so
    estacional = [1.25, 1.2, 1.05, 0.9, 0.85, 0.95, 1.1, 1.0, 0.9, 0.95, 1.1, 1.25]
    reparto = [0.16, 0.18, 0.12, 0.10, 0.08, 0.36] if tarifa == "6.1TD" else \
        [0.18, 0.20, 0.13, 0.11, 0.08, 0.30]
    return {"cups": cups, "alias": alias, "tipo": so.ELECTRICIDAD, "grupo": CLIENTE_E,
            "razon": "COLEGIOS FICTICIOS SL", "cif": "B00000000",
            "direccion": "Calle del Ejemplo 1, 41001 Sevilla", "tarifa": tarifa,
            "potencias": potencias, "fecha_inicio": INICIO.strftime("%d/%m/%Y"),
            "perfil": {m: [round(base * estacional[m - 1] * r) for r in reparto] for m in MESES},
            "aviso": "", "aviso_grave": False, "facturas": 12, "ultima_factura": None,
            "consideraciones": {
                "fijo": True, "indexado": ["Indexada Omie Pass Through"],
                "inicio": INICIO.strftime("%d/%m/%Y"),
                "duraciones": ["31/12/2027", "31/12/2028"], "temporada": False, "gdo": False,
                "excedentes": False, "exencion": False, "pct_consumo_exento": None,
                "pct_tipo_exencion": None}}


def _ficha_gas(cups, alias, tarifa, kwh_mes, qd=None, telemedida=False, ieh=None, pct=None):
    from ofertas import solicitud as so
    estacional = [1.6, 1.45, 1.2, 0.9, 0.6, 0.45, 0.35, 0.35, 0.55, 0.9, 1.3, 1.6]
    perfil = {m: {"anio": 2026, "kwh": round(kwh_mes * estacional[m - 1]), "dias": 30,
                  "qd": qd} for m in MESES}
    consumo = sum(p["kwh"] for p in perfil.values())
    t = so.tecnicos_por_defecto(consumo, qd)
    t.update(telemedida=telemedida, termino_fijo=so.VARIABLE if telemedida else so.CUOTA_FIJA,
             presion=0.4, dias=7)
    return {"cups": cups, "alias": alias, "tipo": so.GAS, "grupo": CLIENTE_G,
            "razon": "POLIDEPORTIVOS FICTICIOS SA", "cif": "A00000000",
            "direccion": "Avenida del Ejemplo 2, 41002 Sevilla", "tarifa": tarifa,
            "fecha_inicio": INICIO.strftime("%d/%m/%Y"), "perfil_gas": perfil, "tecnicos": t,
            "consideraciones": {
                "fijo": True, "indexado": ["Indexado MIBGAS (PVB)",
                                           "Indexado MIBGAS (PVB) con coberturas"],
                "inicio": INICIO.strftime("%d/%m/%Y"),
                "duraciones": ["31/12/2027", "30/06/2028"], "temporada": False, "gdo": False,
                "ieh": ieh or so.IEH_REDUCIDO, "pct_ieh": pct}}


def _guardar_solicitud(usuario, cabecera, suministros, cliente):
    from ofertas import correo
    from ofertas import solicitud as so
    import almacen
    excel = so.excel_solicitud(cabecera, suministros)
    texto = correo.texto_correo(cabecera, suministros)
    resumen = {"ref": cabecera["ref"], "cliente": cliente,
               "cups": [s["cups"] for s in suministros],
               "consumo": round(sum(so.consumo_anual(s) for s in suministros)),
               "recepcion_desde": cabecera["recepcion_desde"],
               "recepcion_hasta": f"{cabecera['recepcion_hasta']} {cabecera['recepcion_hora']}"}
    datos = {"formulario": {"sol_ref": cabecera["ref"],
                            "sol_producto": cabecera["producto_tipo"]},
             "comun": {}, "cabecera": cabecera, "suministros": suministros}
    return almacen.guardar_solicitud(usuario, resumen, datos, texto, excel)


def solicitud_electricidad(usuario: str) -> int:
    from ofertas import solicitud as so
    sums = [_ficha_electricidad("ES0031000000000001EJ0F", "COLEGIO NORTE", "6.1TD",
                                [150, 150, 150, 150, 150, 250], 60000),
            _ficha_electricidad("ES0031000000000002EJ0F", "COLEGIO SUR", "3.0TD",
                                [45, 45, 45, 45, 45, 60], 9000)]
    return _guardar_solicitud(usuario, _cabecera(so.ELECTRICIDAD, REF_E), sums, CLIENTE_E)


def solicitud_gas(usuario: str) -> int:
    from ofertas import solicitud as so
    sums = [_ficha_gas("ES0230000000000001EJ0F", "PISCINA CUBIERTA", "RL05", 90000, qd=5200,
                       telemedida=True),
            _ficha_gas("ES0230000000000002EJ0F", "PABELLÓN", "RL04", 9000),
            _ficha_gas("ES0230000000000003EJ0F", "VESTUARIOS", "RL04", 12000, ieh=so.IEH_EXENTO,
                       pct=60)]
    return _guardar_solicitud(usuario, _cabecera(so.GAS, REF_G), sums, CLIENTE_G)


# ------------------------------------------------------------------- análisis
def analisis_electricidad(usuario: str, id_solicitud: int) -> int:
    import almacen
    from analisis_ofertas import calculo, informe_pdf, informes, servicio
    from analisis_ofertas import modelo as mo
    e = servicio.estudio_desde_solicitud(almacen.solicitud(id_solicitud))
    avisos = servicio.preparar(e)

    def fijo(nombre, com, duracion, precios, **kw):
        o = mo.Oferta(nombre=nombre, comercializadora=com, duracion=duracion, **kw)
        for tarifa, p in precios.items():
            o.precios[tarifa] = [mo.PreciosAnio(energia=list(p) + [None] * (6 - len(p)))]
        return o

    e.actual = fijo("Contrato actual", "COMERCIALIZADORA ACTUAL (EJEMPLO)", 12, {
        "6.1TD": [0.168, 0.152, 0.139, 0.129, 0.121, 0.108],
        "3.0TD": [0.182, 0.165, 0.149, 0.138, 0.128, 0.115]}, es_actual=True)
    e.ofertas = [
        fijo("Energía A · Fijo 12 m", "ENERGÍA A (EJEMPLO)", 12, {
            "6.1TD": [0.151, 0.138, 0.126, 0.118, 0.111, 0.099],
            "3.0TD": [0.164, 0.149, 0.136, 0.126, 0.117, 0.105]},
            gestor="Gestor A (ejemplo)", email_gestor="gestor.a@example.com",
            condiciones={"validez": "15 días", "pago": "Domiciliación a 20 días"}),
        fijo("Energía B · Fijo 24 m", "ENERGÍA B (EJEMPLO)", 24, {
            "6.1TD": [0.147, 0.135, 0.124, 0.116, 0.109, 0.097],
            "3.0TD": [0.160, 0.146, 0.133, 0.124, 0.115, 0.103]},
            gestor="Gestor B (ejemplo)", email_gestor="gestor.b@example.com",
            condiciones={"validez": "7 días", "garantias": "Sin depósito"}),
        mo.Oferta(nombre="Energía C · Pass-Through", comercializadora="ENERGÍA C (EJEMPLO)",
                  modalidad=mo.PASS_THROUGH, duracion=12, fee=4.5,
                  gestor="Gestor C (ejemplo)", email_gestor="gestor.c@example.com",
                  condiciones={"validez": "10 días"})]
    res = calculo.calcular(e)
    tecnico = informe_pdf.tecnico_de(usuario)
    excel = informes.excel(e, res, REF_E, tecnico, grafica=res["ofertas"])
    pdf = informes.pdf(e, res, REF_E, tecnico, grafica=res["ofertas"])
    for o in e.ofertas:
        almacen.registrar_gestor(o.gestor, o.email_gestor, o.comercializadora, usuario)
    id_ = almacen.guardar_analisis(usuario, servicio.resumen(e, res, "En curso", REF_E),
                                   servicio.datos(e, REF_E), None, excel, pdf)
    for a in avisos:
        print("  aviso (electricidad):", a)
    return id_


def estudio_gas(id_solicitud: int):
    """Estudio de gas del ejemplo, con contrato actual y ofertas (sin guardar)."""
    import almacen
    from analisis_gas import modelo as mg
    from analisis_gas import motor
    from analisis_gas import servicio as sv
    e = sv.estudio_desde_solicitud(almacen.solicitud(id_solicitud))
    avisos = sv.preparar(e)
    e.actual.comercializadora = "GAS ACTUAL (EJEMPLO)"
    e.actual.condiciones = {"pago": "Domiciliación a 30 días"}
    e.actual.precios = {t: motor.Precio("Fijo", 58.4, tv_modo="Regulado", gts_cnmc_aparte=True,
                                        fee_mes=6.0) for t in ("RL.4", "RL.5")}
    for s in e.suministros:
        s.alquiler_mes = 1.85
    fija = mg.OfertaGas("GAS UNO (EJEMPLO)", "Fijo 12 m", nombre_propio="Gas Uno · Fijo 12 m",
                        modalidad=mg.FIJO, duracion_meses=12,
                        gestor="Gestor gas 1 (ejemplo)", email_gestor="gas1@example.com",
                        validez="15 días", precios={
                            "RL.4": motor.Precio("Fijo", 54.9, tv_modo="Regulado",
                                                 gts_cnmc_aparte=True),
                            "RL.5": motor.Precio("Fijo", 52.3, tv_modo="Regulado",
                                                 gts_cnmc_aparte=True)},
                        condiciones={"pago": "Domiciliación a 15 días"})
    indexada = mg.OfertaGas("GAS DOS (EJEMPLO)", "MIBGAS + spread 18 m",
                            nombre_propio="Gas Dos · MIBGAS 18 m", modalidad=mg.INDEXADO,
                            duracion_meses=18,
                            gestor="Gestor gas 2 (ejemplo)", email_gestor="gas2@example.com",
                            coberturas=[(0.5, 38.0), (0.3, 36.5)], precios={
                                "RL.4": motor.Precio("Indexado MIBGAS", coef_mibgas=1.0,
                                                     spread=7.5, tv_modo="Regulado",
                                                     gts_cnmc_aparte=True),
                                "RL.5": motor.Precio("Indexado MIBGAS", coef_mibgas=1.0,
                                                     spread=6.2, tv_modo="Regulado",
                                                     gts_cnmc_aparte=True)},
                            condiciones={"garantias": "Aval de un mes"})
    ronda2 = mg.duplicar(fija, nueva_ronda=True)
    for p in ronda2.precios.values():
        p.precio_fijo = round(p.precio_fijo - 1.2, 2)
    e.ofertas = [fija, indexada, ronda2]
    return e, avisos


def analisis_gas(usuario: str, id_solicitud: int) -> int:
    import almacen
    from analisis_gas import modelo as mg
    from analisis_gas import servicio as sv
    e, avisos = estudio_gas(id_solicitud)
    e.ref = REF_G
    res = mg.calcular(e)
    excel = pdf = None
    try:                                   # informes de gas (fase 5)
        from analisis_gas import informes
        from analisis_ofertas import informe_pdf
        tecnico = informe_pdf.tecnico_de(usuario)
        excel = informes.excel(e, res, REF_G, tecnico)
        pdf = informes.pdf(e, res, REF_G, tecnico)
    except ImportError:
        pass
    for o in e.ofertas:
        almacen.registrar_gestor(o.gestor, o.email_gestor, o.comercializadora, usuario)
    id_ = almacen.guardar_analisis(usuario, sv.resumen(e, res, "En curso", REF_G),
                                   sv.datos(e, REF_G), None, excel, pdf)
    for a in avisos:
        print("  aviso (gas):", a)
    return id_


# ------------------------------------------------------------------- principal
def crear(usuario: str) -> dict:
    import almacen
    try:                                   # apuntamientos para el análisis de electricidad
        from analisis_ofertas import apuntamientos
        apuntamientos.actualizar()
    except Exception as err:               # noqa: BLE001
        print("  sin apuntamientos calculados:", err)
    ids = {"solicitud_electricidad": solicitud_electricidad(usuario),
           "solicitud_gas": solicitud_gas(usuario)}
    ids["analisis_electricidad"] = analisis_electricidad(usuario, ids["solicitud_electricidad"])
    ids["analisis_gas"] = analisis_gas(usuario, ids["solicitud_gas"])
    almacen.registrar_actividad(usuario, "Análisis de ofertas", "Datos de ejemplo",
                                ", ".join(f"{k} {v}" for k, v in ids.items()))
    return ids


def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    p.add_argument("--carpeta", required=True, help="Carpeta de datos (la de revisor_ssaa.db)")
    p.add_argument("--usuario", default="prueba", help="Usuario que figura como autor")
    p.add_argument("--forzar", action="store_true",
                   help="Permite escribir en la carpeta de datos por defecto")
    a = p.parse_args(argv)
    try:                                   # la consola de Windows no tiene «→», «·»…
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass
    carpeta = Path(a.carpeta).resolve()
    if carpeta == Path(config.CARPETA_DATOS).resolve() and not a.forzar:
        sys.exit(f"{carpeta} es la carpeta de datos por defecto: usa --forzar si de verdad "
                 "quieres los ejemplos ahí.")
    import almacen
    with mock.patch.object(config, "CARPETA_DATOS", carpeta):
        almacen._iniciado.clear()
        print("Base de datos:", almacen.ruta_bd())
        ids = crear(a.usuario)
    for k, v in ids.items():
        print(f"  {k}: nº {v}")


if __name__ == "__main__":
    main()
