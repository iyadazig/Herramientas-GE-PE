"""Caso de prueba con todas las funciones de la plantilla de gas v8 (datos ficticios), copiado de
../Plantilla_estudios_gas/tests/caso_completo.py. Lo usa tests/test_motor_gas.py."""
import copy, datetime as dt, json, sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))  # raíz de la app
from analisis_gas.motor import Precio, Suministro, Oferta, curva_desde_lista, cargar_parametros

INICIO = dt.date(2027, 1, 1)
CURVA_L = [30 + ((i * 7) % 11) * 1.3 for i in range(48)]
PERF2 = [1.2e5, 1.0e5, 0.9e5, 0.7e5, 0.5e5, 0.4e5, 0.35e5, 0.3e5, 0.45e5, 0.7e5, 0.9e5, 1.1e5]
PERF3 = [1.2e6, 1.0e6, 0.9e6, 0.7e6, 0.5e6, 0.4e6, 0.35e6, 0.3e6, 0.45e6, 0.7e6, 0.9e6, 1.1e6]
# año de gas 2028 distinto (para probar el cambio del 1 de octubre): RL.4 redes locales TF +10 %, TV RL.5 +5 %, GTS 1,4 %
CAMBIOS_2028 = dict(cuota_gts=0.014, rl4_tf=1.10, rl5_tv=1.05)


def parametros(ruta):
    par = cargar_parametros(ruta)
    a = copy.deepcopy(par["_anios"][2027])
    a["cuota_gts"] = CAMBIOS_2028["cuota_gts"]; a["publicado"] = False
    a["tarifas"]["RL.4"]["cliente"]["redes_locales_tf"] *= CAMBIOS_2028["rl4_tf"]
    a["tarifas"]["RL.5"]["cliente"]["redes_locales_tv"] *= CAMBIOS_2028["rl5_tv"]
    a["tarifas"]["RL.5"]["capacidad"]["redes_locales_tv"] *= CAMBIOS_2028["rl5_tv"]
    par["_anios"][2028] = a
    return par


def caso():
    sums = [
        Suministro("P1", "RL.4", Precio("Indexado MIBGAS", coef_mibgas=1, spread=1.222, multiplicador=1.0353, otros_var=2.6577,
                                        tv_modo="Regulado", gts_cnmc_aparte=True), consumo_anual=216059, alquiler_mes=5),
        Suministro("P2", "RL.5", Precio("Fijo", 9.9237, unidad="c€/kWh", descuento=0.45, precio_fijo_anios=[9.5, None],
                                        tv_modo="Incluido en precio", fee_mes=10), consumo_mensual=PERF2, uso_ieh="Profesional",
                   telemedida=True, qd=3000),
        Suministro("P3", "RL.7", Precio("Fijo", 40, tv_modo="Ofertado", tv_ofertado=1.2, tf_modo="Ofertado", tf_ofertado=38000,
                                        gts_cnmc_aparte=True), consumo_mensual=PERF3, qd=40000, alquiler_mes=12),
        Suministro("P4", "RL.4", Precio("Fijo", 60, tv_modo="Regulado", gts_cnmc_aparte=True), consumo_anual=120000),
    ]
    o1 = Oferta("IDX", duracion_meses=36, coberturas=[(0.5, 30.0), (0.25, 28.0), (0.0, 0.0)], precios={
        "RL.4": Precio("Indexado MIBGAS", coef_mibgas=1.03, spread=3.766, otros_var=2.395, tv_modo="Regulado", gts_cnmc_aparte=True),
        "RL.5": Precio("Indexado MIBGAS", coef_mibgas=1, spread=2.4621, spread_anios=[None, 2.2], unidad="c€/kWh", descuento=0.6,
                       tv_modo="Incluido en precio", gts_cnmc_aparte=True),
        "RL.7": Precio("Indexado MIBGAS", coef_mibgas=1.033, spread=1.1014, otros_var=2.835, tv_modo="Regulado", gts_cnmc_aparte=True)},
        precios_punto={"P4": Precio("Fijo", 70, precio_fijo_anios=[72, None], tv_modo="Regulado", tf_modo="Ofertado", tf_ofertado=600,
                                    gts_cnmc_aparte=True)})
    o2 = Oferta("FIX", duracion_meses=24, fecha_inicio=dt.date(2027, 3, 15), puntos_excluidos={"P2"}, precios={
        "RL.4": Precio("Fijo", 0.064246, unidad="€/kWh", otros_var=0.002835, tv_modo="Regulado", gts_cnmc_aparte=True),
        "RL.5": Precio("Fijo", 65.791, precio_fijo_anios=[60, None], tv_modo="Regulado", gts_cnmc_aparte=True),
        "RL.7": Precio("Fijo", 50, multiplicador=1.015, tv_modo="Regulado", gts_cnmc_aparte=True)})
    o3 = Oferta("PARCIAL", precios={"RL.4": Precio("Fijo", 58, tv_modo="Incluido en precio", tf_modo="Ofertado", tf_ofertado=500)})
    return sums, [o1, o2, o3]


def curva():
    return curva_desde_lista(INICIO, CURVA_L)
