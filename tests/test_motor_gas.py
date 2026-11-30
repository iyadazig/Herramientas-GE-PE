# -*- coding: utf-8 -*-
"""Motor del análisis de gas (analisis_gas/motor.py).

- Las pruebas de la plantilla de gas v8 (../Plantilla_estudios_gas/tests/test_motor_gas.py):
  importes de la hoja Cálculo del Excel para el caso de tests/caso_gas.py (datos ficticios).
- Si está la carpeta de la plantilla, el mismo caso con su motor_gas.py original: con 12, 24 y
  36 meses todo coincide.
- Lo nuevo de la app: duración libre e Impuesto sobre Hidrocarburos exento o mixto.
"""

import copy
import datetime as dt
import sys
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ))
sys.path.insert(0, str(Path(__file__).parent))

from analisis_gas.motor import (Oferta, Precio, Suministro, a_dict, anio_gas, cargar_parametros,
                                coste_ventana, curva_desde_lista, de_dict, estudio, regulado_mes,
                                sumar_meses)
from caso_gas import INICIO, caso, curva, parametros

PARAMETROS = RAIZ / "regulados" / "regulados_gas.json"
PLANTILLA = RAIZ.parent / "Plantilla_estudios_gas"

# importes de la hoja Cálculo de la plantilla (€, sin IVA)
EXCEL_ACTUAL = {"P1": 12810.84, "P2": 87659.06, "P3": 408914.29, "P4": 9578.85}
EXCEL_OFERTAS = {"IDX": [461100.80, 481534.09, 494749.62], "FIX": [614715.23, 611055.98, 611055.98],
                 "PARCIAL": [517911.14, 514462.58, 514335.31]}
EXCEL_ACTUAL_MISMO = {"IDX": [518963.03, 515752.83, 515528.30],
                      "FIX": [519265.90, 515654.15, 515557.22]}


class CasoCompletoPlantilla(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sums, cls.ofs = caso()
        cls.res = estudio(cls.sums, cls.ofs, parametros(PARAMETROS), curva(), INICIO)
        cls.por = {r["oferta"]: r for r in cls.res["ofertas"]}

    def test_actual_por_punto(self):
        for n, v in EXCEL_ACTUAL.items():
            self.assertAlmostEqual(self.res["actual"]["puntos"][n]["total"], v, places=2)

    def test_ofertas_por_anio(self):
        for n, vs in EXCEL_OFERTAS.items():
            for y, v in enumerate(vs):
                self.assertAlmostEqual(self.por[n]["costes_anuales"][y], v, places=2)

    def test_actual_mismo_periodo(self):
        for n, vs in EXCEL_ACTUAL_MISMO.items():
            for y, v in enumerate(vs):
                self.assertAlmostEqual(self.por[n]["actual_mismo_periodo_anios"][y], v, places=2)

    def test_parcial_y_tipos(self):
        self.assertEqual(self.por["PARCIAL"]["puntos_ofertados"], 2)
        self.assertFalse(self.por["FIX"]["puntos"]["P2"]["ofertado"])       # P2 excluido
        self.assertEqual(self.por["IDX"]["tipo"], "Indexada")
        self.assertEqual(self.res["mejor_oferta"]["Fija"]["oferta"], "PARCIAL")

    def test_json_ida_y_vuelta(self):
        d = a_dict(self.sums, self.ofs, INICIO)
        s2, o2, ini, alq = de_dict(d)
        r2 = estudio(s2, o2, parametros(PARAMETROS), curva(), ini, alq)
        self.assertAlmostEqual(r2["actual"]["total"], self.res["actual"]["total"], places=6)
        self.assertAlmostEqual(r2["ofertas"][0]["total"], self.res["ofertas"][0]["total"], places=6)


class Reglas(unittest.TestCase):
    def setUp(self):
        self.par = cargar_parametros(PARAMETROS)

    def test_anio_gas(self):
        self.assertEqual(anio_gas(2026, 10), 2027)
        self.assertEqual(anio_gas(2027, 9), 2027)

    def test_precio_efectivo(self):
        p = Precio("Indexado MIBGAS", coef_mibgas=1, spread=2.4621, descuento=0.6, unidad="c€/kWh")
        self.assertAlmostEqual(p.spread_ef(), 18.621, places=6)
        f = Precio("Fijo", 0.064246, unidad="€/kWh", multiplicador=1.015,
                   precio_fijo_anios=[None, 0.07])
        self.assertAlmostEqual(f.fijo(1), 64.246 * 1.015, places=6)
        self.assertAlmostEqual(f.fijo(2), 64.246 * 1.015, places=6)   # vacío = el del año anterior
        self.assertAlmostEqual(f.fijo(3), 70 * 1.015, places=6)
        self.assertAlmostEqual(f.fijo(5), 70 * 1.015, places=6)       # más allá: el último

    def test_telemedida_por_capacidad(self):
        s = Suministro("T", "RL.6", Precio(), telemedida=True, qd=10000)
        tfp, car, tv, *_ = regulado_mes(self.par, s, 2027)
        self.assertAlmostEqual(tfp, (0.091488 + 1.344022) * 10000, places=4)
        self.assertAlmostEqual(car, 0.003724 * 10000, places=4)
        self.assertAlmostEqual(tv, 0.001468, places=6)
        s.telemedida = False
        tfp, car, tv, *_ = regulado_mes(self.par, s, 2027)
        self.assertAlmostEqual(tfp, 1413.569881 + 12307.010366, places=4)

    def test_rl7_siempre_por_capacidad(self):
        s = Suministro("T", "RL.7", Precio(), qd=40000)
        tfp, car, _, *_ = regulado_mes(self.par, s, 2027)
        self.assertAlmostEqual(tfp + car, 37362.64, places=2)

    def test_anio_sin_publicar_copia_el_ultimo(self):
        s = Suministro("T", "RL.4", Precio())
        self.assertEqual(regulado_mes(self.par, s, 2030), regulado_mes(self.par, s, 2027))

    def test_plantilla_v7(self):  # caso de la versión anterior (Excel v7)
        ini = dt.date(2027, 1, 1)
        cur = curva_desde_lista(ini, [26.17, 26.17, 27.2, 26.22, 25.7, 25.66, 25.64, 25.8, 25.8,
                                      26.35, 26.35, 26.35] * 4)
        s = Suministro("TEST", "RL.5", Precio("Fijo", 35.07, tv_modo="Regulado", otros_var=2.658,
                                              gts_cnmc_aparte=True), consumo_anual=263950)
        o = Oferta("REPSOL", precios={"RL.5": Precio("Fijo", 82.818, tv_modo="Incluido en precio")})
        r = estudio([s], [o], self.par, cur, ini)
        self.assertAlmostEqual(r["actual"]["total"], 16911.00, places=2)
        self.assertAlmostEqual(r["ofertas"][0]["total"], 25336.15, places=2)

    def test_parametros_de_la_app_igual_que_la_semilla(self):
        import datos_regulados_gas as drg
        par = drg.parametros_motor(guardados={})
        self.assertEqual(par["_anios"][2027], self.par["_anios"][2027])
        self.assertEqual((par["ieh_general"], par["ieh_profesional"]),
                         (self.par["ieh_general"], self.par["ieh_profesional"]))


@unittest.skipUnless((PLANTILLA / "motor_gas.py").exists(), "sin la carpeta de la plantilla")
class IgualQueElMotorDeLaPlantilla(unittest.TestCase):
    """Con 12, 24 y 36 meses, todo lo que da el motor original sale igual en la app."""

    def test_mismo_resultado(self):
        sys.path.insert(0, str(PLANTILLA))
        try:
            import motor_gas as original
        finally:
            sys.path.remove(str(PLANTILLA))
        par = parametros(PARAMETROS)
        sums, ofs = caso()
        for meses in (12, 24, 36):
            for o in ofs:
                o.duracion_meses = meses
            nuevo = estudio(copy.deepcopy(sums), copy.deepcopy(ofs), par, curva(), INICIO)
            d = a_dict(sums, ofs, INICIO)
            for x in d["suministros"]:          # campo nuevo de la app (IEH mixto)
                x.pop("pct_ieh")
            s_o, o_o, ini, alq = original.de_dict(d)
            viejo = original.estudio(s_o, o_o, par, curva(), ini, alq)
            self.assertAlmostEqual(nuevo["actual"]["total"], viejo["actual"]["total"], places=6)
            for a, b in zip(nuevo["ofertas"], viejo["ofertas"]):
                self.assertEqual(a["oferta"], b["oferta"])
                for clave in ("total", "variacion", "media_periodo", "actual_mismo_periodo",
                              "diferencia_periodo", "ranking_anio1", "ranking_periodo"):
                    self.assertAlmostEqual(a[clave], b[clave], places=6, msg=(meses, clave))
                for y in range(3):
                    self.assertAlmostEqual(a["costes_anuales"][y], b["costes_anuales"][y], places=6)
                for n in a["puntos"]:
                    for clave in ("energia", "termino_fijo", "ieh", "total"):
                        self.assertAlmostEqual(a["puntos"][n][clave], b["puntos"][n][clave],
                                               places=6)


class DuracionLibre(unittest.TestCase):
    def setUp(self):
        self.par = parametros(PARAMETROS)
        self.sums, ofs = caso()
        self.idx = ofs[0]

    def _oferta(self, meses):
        o = copy.deepcopy(self.idx)
        o.duracion_meses = meses
        return estudio(self.sums, [o], self.par, curva(), INICIO)["ofertas"][0]

    def test_periodo_cortado(self):
        for meses in (6, 18, 30, 42, 60):
            r = self._oferta(meses)
            self.assertEqual(len(r["costes_periodo"]), -(-meses // 12))
            # el total del periodo es la suma de los meses (ventanas de un mes, mismo motor)
            total = 0.0
            for s in self.sums:
                pr = r["puntos"][s.nombre]
                self.assertAlmostEqual(pr["total_periodo"], sum(pr["periodo"]), places=6)
            for k in range(meses):
                a, b = sumar_meses(INICIO, k), sumar_meses(INICIO, k + 1)
                anio = k // 12 + 1
                for s in self.sums:
                    precio = self.idx.precio_de(s)
                    total += coste_ventana(s, precio, self.par, curva(), a, b, anio=anio,
                                           cobertura=self.idx.cobertura(anio))["total"]
            self.assertAlmostEqual(r["total_periodo"], total, places=4, msg=meses)
            self.assertAlmostEqual(r["media_periodo"], total * 12 / meses, places=4)

    def test_anios_completos_iguales_a_36_meses(self):
        r18, r36 = self._oferta(18), self._oferta(36)
        self.assertAlmostEqual(r18["costes_periodo"][0], r36["costes_periodo"][0], places=6)
        self.assertLess(r18["costes_periodo"][1], r36["costes_periodo"][1])   # 6 de 12 meses
        self.assertEqual(r18["costes_anuales"][:3], r36["costes_anuales"][:3])

    def test_mas_de_tres_anios(self):
        r = self._oferta(60)
        self.assertEqual(len(r["costes_anuales"]), 5)
        self.assertEqual(len(r["actual_periodo"]), 5)
        self.assertGreater(r["costes_periodo"][4], 0)

    def test_coberturas_mas_alla_de_las_dadas(self):
        o = Oferta("X", coberturas=[(0.5, 30.0)])
        self.assertEqual(o.cobertura(1), (0.5, 30.0))
        self.assertEqual(o.cobertura(4), (0.0, 0.0))


class ImpuestoHidrocarburos(unittest.TestCase):
    def setUp(self):
        self.par = cargar_parametros(PARAMETROS)

    def _ieh(self, **kw):
        s = Suministro("T", "RL.4", Precio("Fijo", 50), consumo_anual=120000, **kw)
        return coste_ventana(s, s.contrato_actual, self.par, {}, INICIO,
                             sumar_meses(INICIO, 12))["ieh"]

    def test_tipos(self):
        self.assertAlmostEqual(self._ieh(), 120000 * 0.00234, places=6)
        self.assertAlmostEqual(self._ieh(uso_ieh="Profesional"), 120000 * 0.00054, places=6)
        self.assertEqual(self._ieh(uso_ieh="Exento"), 0.0)

    def test_mixto(self):
        # 60 % exento y el resto al tipo general
        self.assertAlmostEqual(self._ieh(uso_ieh="Exento", pct_ieh=0.6),
                               120000 * 0.4 * 0.00234, places=6)
        self.assertAlmostEqual(self._ieh(uso_ieh="Profesional", pct_ieh=0.25),
                               120000 * (0.25 * 0.00054 + 0.75 * 0.00234), places=6)


if __name__ == "__main__":
    unittest.main()
