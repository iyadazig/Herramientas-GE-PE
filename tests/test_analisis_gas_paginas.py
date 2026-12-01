# -*- coding: utf-8 -*-
"""Páginas del análisis de gas: conversión de las tablas (sin Streamlit) y recorrido completo de
«Nuevo análisis», «Análisis guardados», «Catálogo» y «Parámetros» con AppTest en una base de
datos temporal. Datos ficticios."""

import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).parent))

import almacen
import config
from analisis_gas import modelo as mo
from analisis_gas import motor
from analisis_gas import paginas as pg
from analisis_gas import resultados as rs
from test_analisis_gas import estudio_con_ofertas


class Tablas(unittest.TestCase):
    def setUp(self):
        self.e = estudio_con_ofertas()

    def test_columnas_segun_modalidad_y_ficha(self):
        comun = dict(mo.COMUNES)
        fijo = [t for _, t in pg.columnas_tabla(mo.FIJO, comun, 2)]
        self.assertEqual(fijo, ["Fijo año 1 (€/MWh)", "Fijo año 2 (€/MWh)",
                                "Otros variables (€/MWh)", "Fee (€/mes)"])
        comun.update(unidad="c€/kWh", tv_modo="Ofertado", tf_modo="Ofertado")
        idx = [t for _, t in pg.columnas_tabla(mo.INDEXADO, comun, 1)]
        self.assertEqual(idx, ["Coef. MIBGAS", "Spread año 1 (c€/kWh)", "TV ofertado (c€/kWh)",
                               "Otros variables (c€/kWh)", "TF ofertado (€/año)", "Fee (€/mes)"])

    def test_precio_ida_y_vuelta(self):
        comun = dict(mo.COMUNES, unidad="c€/kWh", descuento=0.4, tv_modo="Incluido en precio",
                     gts_cnmc_aparte=True)
        cols = pg.columnas_tabla(mo.FIJO, comun, 3)
        p = motor.Precio("Fijo", 9.9, precio_fijo_anios=[9.5, None], fee_mes=10, **comun)
        fila = pg.fila_tabla(p, cols)
        self.assertEqual((fila["Fijo año 2 (c€/kWh)"], fila["Fijo año 3 (c€/kWh)"]), (9.5, None))
        q = pg.precio_de_fila(fila, cols, mo.FIJO, comun, 3)
        for attr in ("tipo", "unidad", "precio_fijo", "descuento", "tv_modo", "fee_mes",
                     "gts_cnmc_aparte"):
            self.assertEqual(getattr(q, attr), getattr(p, attr), attr)
        self.assertEqual(q.precio_fijo_anios, [9.5, None])
        self.assertAlmostEqual(q.fijo(3), p.fijo(3))
        vacia = pg.fila_tabla(None, cols)
        self.assertIsNone(pg.precio_de_fila(vacia, cols, mo.FIJO, comun, 3))
        # indexado con spread y sin coeficiente: coeficiente 1
        cols_i = pg.columnas_tabla(mo.INDEXADO, comun, 1)
        fila_i = {t: None for _, t in cols_i}
        fila_i["Spread año 1 (c€/kWh)"] = 0.5
        q = pg.precio_de_fila(fila_i, cols_i, mo.INDEXADO, comun, 1)
        self.assertEqual((q.tipo, q.coef_mibgas, q.spread), (mo.INDEXADO, 1.0, 0.5))

    def test_ficha_comun_y_modalidad(self):
        o = self.e.ofertas[1]                                       # indexada
        self.assertEqual(o.modalidad_efectiva(), mo.INDEXADO)
        o.aplicar_comun(modalidad=mo.INDEXADO, unidad="€/MWh", descuento=0.2,
                        multiplicador=1.015, tv_modo="Incluido en precio", tf_modo="Regulado",
                        gts_cnmc_aparte=True)
        self.assertTrue(all(p.descuento == 0.2 and p.multiplicador == 1.015 and p.gts_cnmc_aparte
                            for p in o.precios.values()))
        self.assertEqual(o.resumen_peajes(), "peajes incluidos, coberturas")
        self.assertEqual(self.e.ofertas[0].resumen_peajes(), "peajes regulados")
        from analisis_gas import ayudas
        energia, coste, leyenda = ayudas.formula_latex(o)
        self.assertIn("MIBGAS", energia)
        self.assertIn("GTS", coste)
        self.assertNotIn("TV", coste)                               # incluido en el precio
        self.assertLess(len(coste), 200)                            # cabe en el recuadro

    def test_solo_ofertas_del_informe(self):
        """Las ofertas elegidas para el informe: ranking y mejor oferta entre ellas."""
        import io
        import openpyxl
        from analisis_gas import correo, informes
        res = mo.calcular(self.e)
        fijas = [r for r in res["ofertas"] if r["tipo"] == "Fija"]
        quitada = next(r for r in fijas if r["ranking_anio1"] == 1)
        sub = rs.solo_ofertas(res, [r["n"] for r in res["ofertas"] if r is not quitada])
        self.assertEqual(len(sub["ofertas"]), len(res["ofertas"]) - 1)
        nuevas = [r for r in sub["ofertas"] if r["tipo"] == "Fija"]
        self.assertEqual(sorted(r["ranking_anio1"] for r in nuevas), list(range(1, len(nuevas) + 1)))
        self.assertIsNot(sub["mejor_oferta"]["Fija"], quitada)
        self.assertEqual(quitada["ranking_anio1"], 1)                # el original no cambia
        wb = openpyxl.load_workbook(io.BytesIO(informes.excel(self.e, sub, "REF")))
        ws = wb["Precios ofertas"]
        filas = [r for r in ws.iter_rows(min_row=5, values_only=True) if r[0]]
        esperadas = sum(len(r["objeto"].precios) + len(r["objeto"].precios_punto)
                        for r in sub["ofertas"])
        self.assertEqual(len(filas), esperadas)                      # sin la quitada
        self.assertIn("RESULTADOS", correo.borrador(self.e, sub)["texto"])

    def test_ronda_del_informe_y_mejora(self):
        """Como electricidad: ofertas de una ronda y fila «Mejora frente a la ronda anterior»."""
        import io
        import fitz
        import openpyxl
        from analisis_gas import informes
        res = mo.calcular(self.e)
        self.assertEqual(rs.rondas_con_ofertas(res), [1, 2])
        r2 = rs.ofertas_de_ronda(res, 2)
        self.assertEqual(len(r2), 1)
        mejora = rs.mejora_ronda_anterior(res, r2)
        m = mejora[r2[0]]
        actual = next(r for r in res["ofertas"] if r["n"] == r2[0])
        self.assertEqual(m["ronda_anterior"], 1)
        self.assertAlmostEqual(m["dif"], actual["total"] - m["anio1_anterior"], places=6)
        self.assertEqual(rs.mejora_ronda_anterior(res, rs.ofertas_de_ronda(res, 1)), {})
        sub = rs.solo_ofertas(res, r2)
        pdf = informes.pdf(self.e, sub, "REF", ronda=2, mejora=mejora)
        with fitz.open(stream=pdf, filetype="pdf") as d:
            texto = " ".join(" ".join(p.get_text() for p in d).split())
        for trozo in ("GAS NATURAL · 2ª RONDA", "Mejora frente a la ronda anterior",
                      "vs 1ª ronda", "CONDICIONES DE LAS OFERTAS · 2ª RONDA"):
            self.assertIn(trozo, texto)
        wb = openpyxl.load_workbook(io.BytesIO(informes.excel(self.e, sub, "REF", ronda=2,
                                                              mejora=mejora)))
        textos = [c.value for row in wb["Resumen"].iter_rows() for c in row
                  if isinstance(c.value, str)]
        self.assertIn("Mejora frente a la ronda anterior (año 1)", textos)
        self.assertTrue(any("vs 1ª ronda" in t for t in textos))
        self.assertTrue(any("2ª ronda" in t for t in textos))

    def test_escenarios_por_oferta(self):
        """Con MIBGAS ±50 % cambia el orden del ranking: cada fila sigue siendo la misma oferta."""
        esc = rs.escenarios(self.e, (-0.5, 0.0, 0.5))
        self.assertNotEqual([f["n"] for f in esc[0]["filas"]], [f["n"] for f in esc[2]["filas"]])
        tabla = pg.tabla_escenarios(esc)
        for (_, fila), base in zip(tabla.iterrows(), esc[1]["filas"]):
            for x in esc:
                f = next(f for f in x["filas"] if f["n"] == base["n"])
                self.assertAlmostEqual(fila[f"MIBGAS {x['variacion'] * 100:+.0f} % (€)"],
                                       f["anio1"], places=6)

    def test_contrato_actual_como_ficha(self):
        e = self.e
        self.assertTrue(e.actual.es_actual)
        df = pg.tabla_precios_tarifa(e, e.actual)
        self.assertEqual(list(df["Tarifa"]), ["RL.4", "RL.5"])
        df.loc[0, df.columns[1]] = 47.0                           # Fijo año 1 de la RL.4
        pg.aplicar_precios_tarifa(e, e.actual, df)
        mo.aplicar_actual(e)
        self.assertEqual(e.suministros[0].contrato_actual.precio_fijo, 47.0)
        # precio propio de un suministro
        dp = pg.tabla_precios_punto(e, e.actual)
        dp.loc[1, dp.columns[2]] = 40.0
        pg.aplicar_precios_punto(e, e.actual, dp)
        mo.aplicar_actual(e)
        self.assertEqual(e.suministros[1].contrato_actual.precio_fijo, 40.0)
        tabla = pg.tabla_comparativa(rs.comparativa(mo.calcular(e)))
        self.assertEqual(len(tabla), 3)                              # sin la de TTF

    def test_guardado_antes_de_la_ficha(self):
        """Un análisis guardado con un precio por suministro se lee como precios propios."""
        d = mo.estudio_a_dict(self.e)
        mo.aplicar_actual(self.e)
        total = mo.calcular(self.e)["actual"]["total"]
        for x, s in zip(d["suministros"], self.e.suministros):
            x["contrato_actual"] = mo.suministro_a_dict(s)["contrato_actual"]
        d.pop("actual")
        e2 = mo.estudio_de_dict(d)
        self.assertEqual(set(e2.actual.precios_punto), {s.nombre for s in e2.suministros})
        self.assertAlmostEqual(mo.calcular(e2)["actual"]["total"], total, places=6)

    def test_precios_de_oferta_y_coberturas(self):
        e, o = self.e, self.e.ofertas[1]                            # indexada, 18 meses
        df = pg.tabla_precios_tarifa(e, o)
        self.assertEqual(list(df["Tarifa"]), ["RL.4", "RL.5"])
        self.assertIn("Spread año 2 (€/MWh)", df.columns)
        self.assertNotIn("Spread año 3 (€/MWh)", df.columns)
        self.assertNotIn("Fijo año 1 (€/MWh)", df.columns)
        df.loc[1, [c for c in df.columns if c != "Tarifa"]] = None  # deja de ofertar la RL.5
        pg.aplicar_precios_tarifa(e, o, df)
        self.assertNotIn("RL.5", o.precios)
        cob = pg.tabla_coberturas(o)
        self.assertEqual((len(cob), cob.loc[0, pg.COB_PCT]), (2, 50.0))
        cob.loc[1, pg.COB_PCT], cob.loc[1, pg.COB_PRECIO] = 25.0, 31.0
        pg.aplicar_coberturas(o, cob)
        self.assertEqual(o.coberturas, [(0.5, 32.0), (0.25, 31.0)])

    def test_suministros_y_renombrar(self):
        e = self.e
        e.ofertas[0].precios_punto = {e.suministros[0].nombre: motor.Precio("Fijo", 1.0)}
        e.ofertas[0].puntos_excluidos = {e.suministros[1].nombre}
        df = pg.tabla_suministros(e)
        antes0, antes1 = e.suministros[0].nombre, e.suministros[1].nombre
        df.loc[0, "Suministro"] = "SEDE"
        df.loc[1, "% del consumo con ese tipo"] = 25.0
        df.loc[2, "Suministro"] = "SEDE"                                   # repetido: no
        avisos = pg.aplicar_suministros(e, df)
        self.assertEqual(e.suministros[0].nombre, "SEDE")
        self.assertIn("SEDE", e.ofertas[0].precios_punto)
        self.assertNotIn(antes0, e.ofertas[0].precios_punto)
        self.assertEqual(e.ofertas[0].puntos_excluidos, {antes1})
        self.assertEqual(e.suministros[1].pct_ieh, 0.25)
        self.assertTrue(avisos)

    def test_consumos_y_mercado(self):
        e = self.e
        df = pg.tabla_consumos(e)
        df.loc[0, "Ene"] = 99999.0
        pg.aplicar_consumos(e, df)
        self.assertEqual(e.suministros[0].perfil()[0], 99999.0)
        m = pg.tabla_mercado(e)
        m.loc[2, "MIBGAS (€/MWh)"] = 50.0
        pg.aplicar_mercado(e, m)
        primero = e.mercado["meses"][2]
        self.assertEqual(e.curva()[(primero["anio"], primero["mes"])], 50.0)
        pg.aplicar_mercado(e, pg.tabla_mercado(e).assign(**{"MIBGAS (€/MWh)": [
            f["precio"] for f in e.mercado["meses"]]}))
        self.assertEqual(e.curva_manual, {})                       # vuelve a la congelada

    def test_porcentajes_de_fracciones(self):
        """Las variaciones del motor son fracciones: −0,0952 se ve «−9,52 %» (no «−0,10 %»)."""
        import numeros
        self.assertEqual(pg.pct(-0.0952), numeros.porcentaje(-9.52, 2, signo=True))
        self.assertIn("9,52", pg.pct(-0.0952))
        self.assertEqual(pg.FORMATOS_COMPARATIVA["Variación (%)"](0.2), pg.pct(0.2))

    def test_parametros(self):
        tablas = pg.tablas_regulados(self.e.regulados)
        self.assertEqual(set(tablas), {"Peajes y cargos", "Cuotas GTS y CNMC", "Impuestos",
                                       "Fuentes"})
        self.assertEqual(len(tablas["Peajes y cargos"]), 13 * len(self.e.regulados["anios_gas"]))


class Informes(unittest.TestCase):
    def test_pdf_y_excel(self):
        import io
        import fitz
        import openpyxl
        from analisis_gas import informes
        e = estudio_con_ofertas()
        res = mo.calcular(e)
        pdf = informes.pdf(e, res, "REF", {"nombre": "Técnico", "email": "t@example.com"})
        with fitz.open(stream=pdf, filetype="pdf") as d:
            texto = "".join(p.get_text() for p in d)
            self.assertEqual(len(d), 4)
        for trozo in ("RELACIÓN DE PUNTOS DE SUMINISTRO", "ofertas a precio fijo",
                      "ofertas indexadas", "Mejor oferta", "Precio de MIBGAS estimado",
                      "Notas:", "EVOLUCIÓN DEL COSTE MENSUAL", "CONDICIONES DE LAS OFERTAS",
                      "Técnico", "(peajes regulados)", "ACTUAL GAS SA"):
            self.assertIn(trozo, texto)
        self.assertNotIn("OTRA", texto)                      # la de TTF no se calcula
        wb = openpyxl.load_workbook(io.BytesIO(informes.excel(e, res, "REF")))
        self.assertEqual(wb.sheetnames[:5], ["Resumen", "Suministros", "Contrato actual",
                                             "Precios ofertas", "Coste por suministro"])
        # una hoja por oferta
        r = res["ofertas"][0]
        nombres = [x for x in wb.sheetnames if x not in ("Resumen", "Suministros",
                                                         "Contrato actual", "Precios ofertas",
                                                         "Coste por suministro",
                                                         "Coste mensual", "Parámetros")]
        self.assertEqual(len(nombres), 3)
        o = r["objeto"]                         # comercializadora (corto), modalidad y duración
        self.assertEqual(nombres[0], informes.nombre_informe(o).replace(" · ", " "))
        # en cada hoja de oferta, la suma de los suministros es el coste del año 1
        ws = wb[nombres[0]]
        total_col = [c.value for c in ws[4]].index("Total año 1 (€)") + 1
        suma = sum(ws.cell(f, total_col).value for f in range(5, 5 + len(e.suministros)))
        self.assertAlmostEqual(suma, r["total"], places=4)

    def test_sin_ofertas(self):
        from analisis_gas import informes
        e = estudio_con_ofertas()
        e.ofertas = []
        res = mo.calcular(e)
        self.assertTrue(informes.pdf(e, res).startswith(b"%PDF"))
        self.assertTrue(informes.excel(e, res))


class Recorrido(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.p = mock.patch.object(config, "CARPETA_DATOS", Path(self.tmp.name))
        self.p.start()
        almacen._iniciado.clear()

    def tearDown(self):
        self.p.stop()
        almacen._iniciado.clear()
        self.tmp.cleanup()

    def test_nuevo_guardar_y_guardados(self):
        from streamlit.testing.v1 import AppTest

        def app():
            import streamlit as st
            from analisis_gas import paginas as pg_
            from analisis_ofertas import paginas
            if "_inicial" in st.session_state:
                pg_.empezar(st.session_state.pop("_inicial"), ["aviso de prueba"])
            paginas.pagina_nuevo_analisis()

        e = estudio_con_ofertas()
        e.ofertas[0].email_gestor = "ana@example.com"
        with mock.patch("estilo._usuario", return_value="ana"):
            at = AppTest.from_function(app, default_timeout=120)
            at.session_state["_inicial"] = e
            at.run()
            self.assertFalse(at.exception, at.exception)
            self.assertTrue(any("aviso de prueba" in w.value for w in at.warning))
            self.assertTrue(any("TTF" in w.value for w in at.warning))     # control
            boton = next(b for b in at.button if b.label.startswith("Preparar informes"))
            boton.click().run()
            self.assertFalse(at.exception, at.exception)
            self.assertTrue(at.session_state.ag_pdf.startswith(b"%PDF"))
            boton = next(b for b in at.button if b.label.startswith("Guardar el análisis"))
            boton.click().run()
            self.assertFalse(at.exception, at.exception)
            self.assertTrue(any("guardado con el nº" in s.value for s in at.success))
        guardados = almacen.listar_analisis()
        self.assertEqual([(a["producto"], a["ofertas"], a["hay_excel"], a["hay_pdf"])
                          for a in guardados], [("gas", 4, 1, 1)])
        self.assertEqual(almacen.contactos_comercializadoras()["REPSOL"]["email"],
                         "ana@example.com")

        def guardados_app():
            import streamlit as st
            from analisis_ofertas import paginas
            st.session_state.setdefault("ao_lista", None)
            paginas.pagina_analisis_guardados()

        with mock.patch("estilo._usuario", return_value="ana"):
            at = AppTest.from_function(guardados_app, default_timeout=60).run()
            self.assertFalse(at.exception, at.exception)

        # cargar el guardado en «Nuevo análisis» (como el botón «Cargar»)
        def cargar_app():
            import streamlit as st
            from analisis_gas import paginas as pg_
            from analisis_ofertas import paginas
            if "_id" in st.session_state:
                st.session_state.cargado = pg_.cargar_analisis(st.session_state.pop("_id"))
            paginas.pagina_nuevo_analisis()

        with mock.patch("estilo._usuario", return_value="ana"):
            at = AppTest.from_function(cargar_app, default_timeout=120)
            at.session_state["_id"] = guardados[0]["id"]
            at.run()
            self.assertFalse(at.exception, at.exception)
            self.assertTrue(at.session_state.cargado)
            self.assertEqual(len(at.session_state.ag_estudio.ofertas), 4)
            self.assertTrue(any("nº %d cargado" % guardados[0]["id"] in i.value
                                for i in at.info))

    def test_paginas_de_gas(self):
        from streamlit.testing.v1 import AppTest

        def app():
            import streamlit as st
            from analisis_ofertas import paginas
            st.session_state.setdefault("cat_producto", "gas")
            st.session_state.setdefault("pu_producto", "gas")
            paginas.pagina_catalogo()
            paginas.pagina_parametros()

        import datos_mercado as dm
        with mock.patch("estilo._usuario", return_value="ana"), \
                mock.patch.object(dm, "congelar_gas", side_effect=dm.DatosMercado("sin fichero")):
            at = AppTest.from_function(app, default_timeout=60).run()
            self.assertFalse(at.exception, at.exception)
            self.assertTrue(any("catálogo de gas está vacío" in i.value for i in at.info))
            self.assertTrue(any("sin fichero" in w.value for w in at.warning))


if __name__ == "__main__":
    unittest.main()
