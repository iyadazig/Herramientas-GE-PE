# -*- coding: utf-8 -*-
"""Datos regulados de gas (datos_regulados_gas.py, tabla datos_regulados_gas), su página de
Administración (tablas) y la curva de OMIP de gas (datos_mercado.curva_gas). Datos ficticios
salvo la semilla, que son los valores publicados."""

import copy
import datetime as dt
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import almacen
import config
import datos_mercado as dm
import datos_regulados_gas as drg
from analisis_gas import paginas_regulados as prg


class Semilla(unittest.TestCase):
    def test_semilla_valida(self):
        d = drg.datos_anio_gas(2027, guardados={})
        self.assertEqual(d["origen"], "semilla")
        self.assertEqual(drg.validar(d), [])
        self.assertEqual(drg.validar_generales(drg.generales({})), [])
        self.assertEqual(d["tarifas"]["RL.1"]["cliente"]["redes_locales_tv"], 0.01524)
        self.assertNotIn("cliente", d["tarifas"]["RL.7"])

    def test_anio_de_gas(self):
        self.assertEqual(drg.anio_gas(2026, 10), 2027)
        self.assertEqual(drg.anio_gas(2027, 9), 2027)
        self.assertEqual(drg.periodo_anio_gas(2027), "1-oct-2026 a 30-sep-2027")

    def test_anios_sin_datos_copian(self):
        d = drg.datos_anio_gas(2029, guardados={})
        self.assertEqual((d["origen"], d["copia_de"]), ("copia", 2027))
        d = drg.datos_anio_gas(2020, guardados={})        # antes del primero: el primero
        self.assertEqual(d["copia_de"], 2027)

    def test_parametros_en_formato_del_motor(self):
        par = drg.parametros_motor([2027, 2028], guardados={})
        semilla = json.loads(drg.SEMILLA.read_text(encoding="utf-8"))
        self.assertEqual(par["anios_gas"]["2027"], semilla["anios_gas"]["2027"])
        self.assertEqual(par["_anios"][2028], semilla["anios_gas"]["2027"])
        self.assertEqual(par["ieh_general"], 0.00234)
        self.assertEqual(par["ieh_profesional"], 0.00054)


class Validacion(unittest.TestCase):
    def setUp(self):
        self.d = drg.limpiar(drg.datos_anio_gas(2027, guardados={}))

    def test_tv_en_eur_kwh_y_cuotas_en_tanto_por_uno(self):
        self.d["tarifas"]["RL.2"]["cliente"]["redes_locales_tv"] = 13.17
        self.d["cuota_gts"] = 1.324
        errores = " ".join(drg.validar(self.d))
        self.assertIn("RL.2", errores)
        self.assertIn("Cuota GTS", errores)

    def test_vacios_y_rangos(self):
        self.d["tarifas"]["RL.7"]["capacidad"]["cargo"] = None
        self.d["tarifas"]["RL.3"]["consumo_min"] = 20000
        errores = " ".join(drg.validar(self.d))
        self.assertIn("RL.7", errores)
        self.assertIn("RL.3: el consumo mínimo", errores)
        self.assertTrue(drg.validar_generales({"ieh_general": 0.00234, "ieh_profesional": None,
                                               "iva": 21}))


class Tablas(unittest.TestCase):
    def test_ida_y_vuelta(self):
        d = drg.limpiar(drg.datos_anio_gas(2027, guardados={}))
        original = copy.deepcopy(d)
        for modo in drg.MODOS:
            t = prg.tabla_modo(d, modo)
            self.assertEqual(len(t), 6 if modo == "cliente" else 7)
            prg.aplicar_modo(d, modo, t)
        prg.aplicar_rangos(d, prg.tabla_rangos(d))
        self.assertEqual(d, original)

    def test_rangos_como_texto_del_editor(self):
        """El editor pasa los números a texto con coma y los vuelve a leer: los rangos de
        consumo (enteros, 0 decimales) tienen que llegar igual."""
        from analisis_ofertas.paginas import numero_es, texto_es
        d = drg.limpiar(drg.datos_anio_gas(2027, guardados={}))
        t = prg.tabla_rangos(d)
        for c in (prg.CONSUMO_MIN, prg.CONSUMO_MAX):
            t[c] = [numero_es(texto_es(v, 0)) for v in t[c]]
        prg.aplicar_rangos(d, t)
        self.assertEqual(drg.validar(d), [])
        self.assertEqual(d["tarifas"]["RL.6"]["consumo_max"], 5000000)

    def test_cambio_en_la_tabla(self):
        d = drg.limpiar(drg.datos_anio_gas(2027, guardados={}))
        t = prg.tabla_modo(d, "capacidad")
        col = prg.columnas("capacidad")[3]                 # cargo
        t.loc[t["Tarifa"] == "RL.7", col] = 0.02
        prg.aplicar_modo(d, "capacidad", t)
        self.assertEqual(d["tarifas"]["RL.7"]["capacidad"]["cargo"], 0.02)
        self.assertIn("€/(kWh/día)·año", col)


class BaseDeDatos(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.p = mock.patch.object(config, "CARPETA_DATOS", Path(self.tmp.name))
        self.p.start()
        almacen._iniciado.clear()
        almacen.crear_usuario("ana", "Ana", "clave-larga-1", cambiar_clave=False)

    def tearDown(self):
        self.p.stop()
        almacen._iniciado.clear()
        self.tmp.cleanup()

    def test_guardar_prevalece_y_volver_a_la_semilla(self):
        d = drg.limpiar(drg.datos_anio_gas(2028))
        d["cuota_gts"] = 0.015
        drg.guardar(2028, d, "ana")
        self.assertEqual(drg.anios_gas(), [2027, 2028])
        self.assertEqual(drg.datos_anio_gas(2028)["origen"], "guardado")
        self.assertEqual(drg.datos_anio_gas(2029)["cuota_gts"], 0.015)      # copia de 2028
        self.assertEqual(drg.parametros_motor()["_anios"][2028]["cuota_gts"], 0.015)
        self.assertEqual(len(almacen.historial_datos_regulados_gas("2028")), 1)
        almacen.borrar_datos_regulados_gas("2028")
        self.assertEqual(drg.anios_gas(), [2027])
        self.assertEqual(len(almacen.historial_datos_regulados_gas("2028")), 1)

    def test_no_guarda_datos_malos(self):
        d = drg.limpiar(drg.datos_anio_gas(2027))
        d["tasa_cnmc"] = 0.14 * 100
        with self.assertRaises(drg.DatosReguladosGas):
            drg.guardar(2027, d, "ana")
        self.assertEqual(almacen.datos_regulados_gas_guardados(), {})

    def test_generales(self):
        drg.guardar_generales({"ieh_general": 0.003, "ieh_profesional": 0.0006, "iva": 0.21,
                               "fuentes": ["Ley 38/1992", " "]}, "ana")
        g = drg.generales()
        self.assertEqual((g["origen"], g["ieh_general"], g["fuentes"]),
                         ("guardado", 0.003, ["Ley 38/1992"]))
        self.assertEqual(drg.parametros_motor()["ieh_general"], 0.003)
        self.assertEqual(json.loads(drg.exportar_json())["ieh_general"], 0.003)
        # los años de gas no cuentan la fila de generales
        self.assertEqual(drg.anios_gas(), [2027])


class CurvaGas(unittest.TestCase):
    SESION = {"fecha": dt.date(2026, 11, 27),
              "M": {(2027, 1): 30.0, (2027, 2): 29.0},
              "Q": {(2027, 1): 28.0, (2027, 2): 27.0},
              "YR": {2028: 25.0}}

    def test_mensual_trimestral_anual_y_relleno(self):
        meses = dm.meses_horizonte(dt.date(2027, 1, 15), 26)
        filas = {(f["anio"], f["mes"]): f for f in dm.curva_gas(meses, self.SESION)}
        self.assertEqual((filas[(2027, 1)]["precio"], filas[(2027, 1)]["contrato"]),
                         (30.0, "M ene-27"))
        self.assertEqual(filas[(2027, 3)]["precio"], 28.0)              # trimestre tal cual
        self.assertEqual(filas[(2027, 5)]["contrato"], "Q2-27")
        self.assertEqual(filas[(2028, 12)]["precio"], 25.0)             # año
        # sin cotización: Q3-27 no existe → el último precio (Q2-27), con aviso
        self.assertEqual(filas[(2027, 7)]["precio"], 27.0)
        self.assertIn("Q2-27", filas[(2027, 7)]["aviso"])
        self.assertEqual(filas[(2029, 2)]["precio"], 25.0)
        self.assertEqual(filas[(2027, 1)]["aviso"], "")

    def test_sin_nada(self):
        filas = dm.curva_gas([(2027, 1)], {"fecha": None, "M": {}, "Q": {}, "YR": {}})
        self.assertIsNone(filas[0]["precio"])
        self.assertEqual(filas[0]["aviso"], "Sin cotización de OMIP")

    def test_cache_distinta_para_electricidad_y_gas(self):
        """El mismo fichero (misma firma) leído por dos lectores no se pisa en la caché."""
        def lector_electricidad(_):
            return "electricidad"

        def lector_gas(_):
            return "gas"

        dm._cache.clear()
        with mock.patch.object(dm, "_firma", return_value=("f", 1, 1)), \
                mock.patch.object(dm, "copia_local", return_value=Path(tempfile.mkdtemp()) / "x"):
            a = dm._leer(Path("x"), lector_electricidad, "omip")
            b = dm._leer(Path("x"), lector_gas, "omip_gas")
        self.assertEqual((a, b), ("electricidad", "gas"))
        dm._cache.clear()


if __name__ == "__main__":
    unittest.main()
