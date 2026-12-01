# -*- coding: utf-8 -*-
"""Análisis de ofertas de gas sin pantallas: modelo (JSON), servicio (desde una solicitud de gas,
datos congelados, controles, resumen), resultados, catálogo y la columna producto de almacen.
Datos ficticios."""

import copy
import datetime as dt
import json
import sqlite3
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).parent))

import almacen
import config
from analisis_gas import catalogo as cat
from analisis_gas import modelo as mo
from analisis_gas import motor
from analisis_gas import resultados as rs
from analisis_gas import servicio as sv
from test_datos_mercado import fichero_omip, fila

CUPS = ["ES0230000000000001AB", "ES0230000000000002CD", "ES0230000000000003EF"]
PERFIL_A = [12000, 11000, 9000, 7000, 5000, 3000, 2500, 2500, 4000, 7000, 10000, 12000]


def ficha(cups, alias, tarifa, perfil, telemedida=False, qd=None, ieh="Tipo reducido 0,15 €/GJ "
          "(usos profesionales)", pct_ieh=None, termino="Cuota fija"):
    return {"cups": cups, "alias": alias, "tarifa": tarifa, "tipo": "gas", "cif": "B00000000",
            "perfil_gas": {str(m + 1): {"anio": 2026, "kwh": v, "dias": 30, "qd": qd}
                           for m, v in enumerate(perfil)},
            "tecnicos": {"qd": qd, "telemedida": telemedida, "termino_fijo": termino},
            "consideraciones": {"inicio": "01/01/2027", "ieh": ieh, "pct_ieh": pct_ieh,
                                "duraciones": ["31/12/2027", "30/06/2028"]}}


def solicitud():
    return {"id": 7, "cliente": "CLIENTE FICTICIO", "ref": "G-1", "datos": {"suministros": [
        ficha(CUPS[0], "COLEGIO", "RL04", PERFIL_A),
        ficha(CUPS[1], "PISCINA", "RLTB.5", [v * 6 for v in PERFIL_A], ieh="Exento",
              pct_ieh=60, termino="Variable", qd=4000),
        ficha(CUPS[2], "COLEGIO", "RL.4", PERFIL_A, ieh="Tipo general 0,65 €/GJ")]}}


class DesdeSolicitud(unittest.TestCase):
    def setUp(self):
        self.e = sv.estudio_desde_solicitud(solicitud(), hoy=dt.date(2026, 11, 30))

    def test_suministros(self):
        a, b, c = self.e.suministros
        self.assertEqual([s.tarifa for s in self.e.suministros], ["RL.4", "RL.5", "RL.4"])
        self.assertEqual(a.consumo_mensual, [float(v) for v in PERFIL_A])
        self.assertEqual((a.uso_ieh, a.pct_ieh, a.telemedida), ("Profesional", None, False))
        # término fijo «Variable» = por capacidad
        self.assertEqual((b.uso_ieh, b.pct_ieh, b.telemedida, b.qd), ("Exento", 0.6, True, 4000))
        self.assertEqual(c.uso_ieh, "General")
        # alias repetido: se distinguen por el CUPS
        self.assertNotEqual(a.nombre, c.nombre)

    def test_cabecera(self):
        self.assertEqual((self.e.fecha_inicio, self.e.id_solicitud, self.e.ref),
                         (dt.date(2027, 1, 1), 7, "G-1"))
        self.assertEqual(self.e.duraciones_solicitadas, [12, 18])

    def test_tarifa(self):
        self.assertEqual([sv.tarifa_rl(t) for t in ("RL06", "RLTB.6", "RL.6", "3.0TD", "RL.9")],
                         ["RL.6", "RL.6", "RL.6", "", ""])


def estudio_con_ofertas():
    e = sv.estudio_desde_solicitud(solicitud(), hoy=dt.date(2026, 11, 30))
    # contrato actual: la ficha (como una oferta) con precio por tarifa
    e.actual.comercializadora = "ACTUAL GAS SA"
    e.actual.precios = {t: motor.Precio("Fijo", 45.0, tv_modo="Regulado", gts_cnmc_aparte=True)
                        for t in ("RL.4", "RL.5")}
    e.regulados = __import__("datos_regulados_gas").parametros_motor(e.anios_gas(), guardados={})
    e.mercado = {"sesion_omip": "2026-11-27", "meses": [
        {"anio": m.year, "mes": m.month, "precio": 30.0 + k % 5, "contrato": "M", "aviso": ""}
        for k, m in enumerate(motor.sumar_meses(e.fecha_inicio, i) for i in range(48))]}
    fija = mo.OfertaGas("REPSOL", "Fijo 12", duracion_meses=12, gestor="Ana", ronda=1, precios={
        "RL.4": motor.Precio("Fijo", 40.0, tv_modo="Regulado"),
        "RL.5": motor.Precio("Fijo", 38.0, tv_modo="Regulado")})
    idx = mo.OfertaGas("NATURGY", "Index 18", duracion_meses=18, precios={
        "RL.4": motor.Precio("Indexado MIBGAS", coef_mibgas=1.0, spread=6.0, tv_modo="Regulado"),
        "RL.5": motor.Precio("Indexado MIBGAS", coef_mibgas=1.0, spread=5.0, tv_modo="Regulado")},
        coberturas=[(0.5, 32.0)])
    ttf = mo.OfertaGas("OTRA", "TTF", indice="TTF", precios={
        "RL.4": motor.Precio("Indexado MIBGAS", coef_mibgas=1.0, spread=4.0)})
    # mismo nombre que la fija: no se pisan
    gemela = mo.OfertaGas("REPSOL", "Fijo 12", duracion_meses=24, ronda=2, precios={
        "RL.4": motor.Precio("Fijo", 39.0, tv_modo="Regulado")})
    e.ofertas = [fija, idx, ttf, gemela]
    return e


class ModeloYResultados(unittest.TestCase):
    def setUp(self):
        self.e = estudio_con_ofertas()
        self.res = mo.calcular(self.e)

    def test_json_ida_y_vuelta(self):
        e2 = mo.estudio_de_dict(json.loads(json.dumps(mo.estudio_a_dict(self.e))))
        r2 = mo.calcular(e2)
        self.assertEqual([r["total"] for r in r2["ofertas"]],
                         [r["total"] for r in self.res["ofertas"]])
        self.assertEqual(e2.ofertas[0].gestor, "Ana")
        self.assertEqual(e2.ofertas[1].coberturas[0], (0.5, 32.0))

    def test_sin_alquiler_guardado_antes(self):
        """Un análisis guardado con «Incluir el alquiler» en No se lee con alquiler 0."""
        self.e.suministros[0].alquiler_mes = 12.5
        d = json.loads(json.dumps(mo.estudio_a_dict(self.e)))
        d["incluir_alquiler"] = False
        self.assertTrue(any(s["alquiler_mes"] for s in d["suministros"]))
        e2 = mo.estudio_de_dict(d)
        self.assertTrue(e2.incluir_alquiler)
        self.assertEqual({s.alquiler_mes for s in e2.suministros}, {0.0})
        sin = copy.deepcopy(self.e)
        sin.incluir_alquiler = False
        self.assertAlmostEqual(mo.calcular(e2)["actual"]["total"],
                               mo.calcular(sin)["actual"]["total"], places=6)

    def test_ttf_fuera_y_mismo_nombre(self):
        self.assertEqual(len(self.res["ofertas"]), 3)
        objetos = [r["objeto"] for r in self.res["ofertas"]]
        self.assertIn(self.e.ofertas[0], objetos)
        self.assertIn(self.e.ofertas[3], objetos)
        self.assertTrue(any("TTF" in a for a in sv.controles(self.e, self.res)))

    def test_comparativa_y_mejores(self):
        filas = rs.comparativa(self.res)
        self.assertEqual({f["tipo"] for f in filas}, {"Fija", "Indexada"})
        idx = next(f for f in filas if f["tipo"] == "Indexada")
        self.assertEqual(idx["duracion"], 18)
        self.assertAlmostEqual(idx["media_periodo"], idx["total_periodo"] * 12 / 18, places=6)
        m = rs.mejores(filas)
        self.assertEqual(m["Indexada"]["n"], idx["n"])
        self.assertEqual(len(rs.rondas(filas)), 1)              # REPSOL en dos rondas

    def test_detalle_mensual_suma_el_anio_1(self):
        s = self.e.suministros[0]
        meses = rs.detalle_mensual(self.e, s.nombre)
        self.assertEqual(len(meses), 12)
        self.assertAlmostEqual(sum(m["total"] for m in meses),
                               self.res["actual"]["puntos"][s.nombre]["total"], places=2)
        con_oferta = rs.detalle_mensual(self.e, s.nombre, self.e.ofertas[1])
        r = next(x for x in self.res["ofertas"] if x["objeto"] is self.e.ofertas[1])
        self.assertAlmostEqual(sum(m["total"] for m in con_oferta),
                               r["puntos"][s.nombre]["total"], places=2)

    def test_coste_suministros_y_mensual(self):
        filas = rs.coste_suministros(self.res)
        self.assertEqual(len(filas), 3)
        cm = rs.coste_mensual(self.e)
        actual = cm["series"][0]["valores"]
        self.assertAlmostEqual(sum(actual[:12]), self.res["actual"]["total"], places=2)
        fija = next(x for x in cm["series"] if x["nombre"].startswith("REPSOL · Fijo 12 · 12"))
        self.assertIsNone(fija["valores"][12])                   # 12 meses y no más

    def test_escenarios(self):
        esc = {x["variacion"]: {f["n"]: f for f in x["filas"]} for x in rs.escenarios(self.e)}
        fija_n = next(r["n"] for r in self.res["ofertas"] if r["objeto"] is self.e.ofertas[0])
        idx_n = next(r["n"] for r in self.res["ofertas"] if r["objeto"] is self.e.ofertas[1])
        self.assertAlmostEqual(esc[0.2][fija_n]["anio1"], esc[0.0][fija_n]["anio1"], places=6)
        self.assertGreater(esc[0.2][idx_n]["anio1"], esc[0.0][idx_n]["anio1"])

    def test_controles(self):
        e = copy.deepcopy(self.e)
        e.suministros[1].qd = 0
        e.actual.precios.pop("RL.5")                     # la piscina queda sin precio
        avisos = " ".join(sv.controles(e))
        self.assertIn("sin Qd", avisos)
        self.assertIn("PISCINA: falta el precio del contrato actual", avisos)
        self.assertIn("24 meses, que no es ninguna", avisos)

    def test_nombres_de_informe(self):
        from analisis_gas import informes as inf
        from analisis_ofertas import comercializadoras as coms
        self.assertEqual(set(coms.CORTOS), set(coms.COMERCIALIZADORAS))   # todas con nombre corto
        self.assertEqual(coms.corto("REPSOL COMERCIALIZADORA DE ELECTRICIDAD Y GAS, S.L.U."),
                         "REPSOL")
        self.assertEqual(coms.corto("Comercializadora Nueva, SL"), "COMERCIALIZADORA")
        o = copy.deepcopy(self.e.ofertas[1])
        o.comercializadora = "NATURGY IBERIA, S.A."
        self.assertEqual(inf.nombre_informe(o), "NATURGY · index. MIBGAS · 18M")
        o.ronda = 2
        self.assertEqual(inf.nombre_informe(o), "NATURGY · index. MIBGAS · 18M · R2")
        self.assertEqual(coms.nombre_informe("ENDESA ENERGÍA, S.A.U.", "Indexado Pass-Pool", 24),
                         "ENDESA · index. PP · 24M")
        self.assertEqual(coms.nombre_informe("AXPO IBERIA S.L.", "Indexado Pass-Through", 12),
                         "AXPO · index. PT · 12M")
        f = next(x for x in inf.filas_informe(self.res) if x["clave"] == next(
            r["n"] for r in self.res["ofertas"] if r["objeto"] is self.e.ofertas[1]))
        self.assertRegex(inf.cabecera(f), r"^[A-Z]+ · index\. MIBGAS · 18M \(")

    def test_correo(self):
        from analisis_gas import correo
        b = correo.borrador(self.e, self.res, "REF-1")
        self.assertIn("gas natural", b["asunto"])
        self.assertIn("REF-1", b["asunto"])
        for trozo in ("1. CONTRATO ACTUAL", "RESULTADOS", "Precio fijo – 12 meses",
                      "Indexado – más de 12 meses", "CONCLUSIONES", "RECOMENDACIÓN", "MIBGAS"):
            self.assertIn(trozo, b["texto"])
        self.assertIn("<table", b["html"])
        self.assertNotIn("TTF", b["texto"])                     # la de TTF no se calcula

    def test_resumen(self):
        r = sv.resumen(self.e, self.res)
        self.assertEqual((r["producto"], r["ofertas"], r["ronda"], r["id_solicitud"]),
                         ("gas", 4, 2, 7))
        self.assertEqual(len(r["cups"]), 3)


class Congelar(unittest.TestCase):
    def test_regulados_y_curva(self):
        e = sv.estudio_desde_solicitud(solicitud(), hoy=dt.date(2026, 11, 30))
        with tempfile.TemporaryDirectory() as d:
            ruta = fichero_omip(Path(d) / "omip.xlsx", [
                fila("2026-11-27", "FGE M Jan-27", 30.0, "Gas natural", "FGE"),
                fila("2026-11-27", "FGE Q1-27", 29.0, "Gas natural", "FGE"),
                fila("2026-11-27", "FGE YR-28", 25.0, "Gas natural", "FGE"),
                fila("2026-11-27", "FTB YR-27", 70.0)])
            avisos = sv.preparar(e, guardados={}, ruta_omip=ruta)
        c = e.curva()
        self.assertEqual((c[(2027, 1)], c[(2027, 2)], c[(2028, 5)]), (30.0, 29.0, 25.0))
        self.assertEqual(e.mercado["sesion_omip"], "2026-11-27")
        self.assertTrue(any("sin cotización" in a for a in avisos))        # abr-dic 2027
        self.assertTrue(any("Año de gas 2028" in a for a in avisos))       # copia de 2027
        self.assertIn("2027", e.regulados["anios_gas"])
        self.assertEqual(e.parametros()["_anios"][2027]["cuota_gts"], 0.01324)


class Catalogo(unittest.TestCase):
    def test_generico(self):
        e = estudio_con_ofertas()
        o = e.ofertas[1]
        o.fecha_inicio = dt.date(2027, 3, 1)
        o.precios_punto = {"COLEGIO": motor.Precio("Fijo", 1.0)}
        datos = cat.a_catalogo(o)
        for campo in ("coberturas", "precios_punto", "gestor", "fecha_inicio"):
            self.assertNotIn(campo, datos)
        ficha_ = cat.ficha_de(o, "Index nov-26", "2026-11-01", "2026-12-31", "2027-01-01",
                              "2027-06-30")
        self.assertEqual((ficha_["producto"], ficha_["modalidad"], ficha_["tarifas"]),
                         ("gas", "Indexado MIBGAS", ["RL.4", "RL.5"]))
        self.assertEqual(cat.validar(ficha_, datos), [])
        o2 = cat.desde_catalogo(dict(ficha_, id=3, version=1, datos=datos))
        self.assertEqual((o2.nombre, o2.coberturas[0], o2.origen_catalogo["id"]),
                         ("Index nov-26", (0.0, 0.0), 3))
        self.assertTrue(cat.cubre(dict(ficha_, datos=datos), e))
        self.assertEqual(cat.sin_precio({"tarifas": ["RL.4"], "datos": datos}, e), ["RL.5"])


class BaseDeDatos(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.p = mock.patch.object(config, "CARPETA_DATOS", Path(self.tmp.name))
        self.p.start()
        almacen._iniciado.clear()

    def tearDown(self):
        self.p.stop()
        almacen._iniciado.clear()
        self.tmp.cleanup()

    def test_analisis_y_catalogo_por_producto(self):
        e = estudio_con_ofertas()
        res = mo.calcular(e)
        id_gas = almacen.guardar_analisis("ana", sv.resumen(e, res), sv.datos(e))
        id_luz = almacen.guardar_analisis("ana", {"cliente": "X", "cups": ["ES1"]}, {"x": 1})
        por_id = {a["id"]: a["producto"] for a in almacen.listar_analisis()}
        self.assertEqual(por_id, {id_gas: "gas", id_luz: "electricidad"})
        e2 = sv.estudio_de_datos(almacen.analisis(id_gas)["datos"])
        self.assertEqual(len(e2.ofertas), 4)
        # el producto no cambia al actualizar (aunque el resumen no lo traiga)
        sin_producto = {k: v for k, v in sv.resumen(e, res, "Adjudicado").items()
                        if k != "producto"}
        almacen.actualizar_analisis(id_gas, "luis", sin_producto, sv.datos(e))
        self.assertEqual((almacen.analisis(id_gas)["producto"],
                          almacen.analisis(id_gas)["estado"]), ("gas", "Adjudicado"))

        o = e.ofertas[0]
        ficha_ = cat.ficha_de(o, "Fijo", "2026-11-01", "2026-12-31", "2027-01-01", "2027-06-30")
        id_cat = almacen.guardar_catalogo("ana", ficha_, cat.a_catalogo(o))
        almacen.guardar_catalogo("ana", {"comercializadora": "E", "nombre": "Luz",
                                         "vigencia_desde": "2026-11-01"}, {})
        self.assertEqual([r["id"] for r in almacen.listar_catalogo(producto="gas")], [id_cat])
        self.assertEqual(len(almacen.listar_catalogo(producto="electricidad")), 1)
        self.assertEqual(len(almacen.listar_catalogo()), 2)
        almacen.actualizar_catalogo(id_cat, "ana", dict(ficha_, producto="electricidad"))
        self.assertEqual(almacen.catalogo(id_cat)["producto"], "gas")   # no cambia
        # Supervisión: el producto en el tipo de cada registro
        from supervision import datos as sd
        hoy = dt.date.today()
        tipos = {r["tipo"] for r in sd.trabajo(hoy, hoy, modulos=[sd.ANALISIS])}
        self.assertTrue({"Análisis de gas", "Análisis de electricidad", "Alta en el catálogo de gas",
                         "Alta en el catálogo de electricidad",
                         "Actualización del análisis de gas"} <= tipos, tipos)

    def test_base_antigua_sin_producto(self):
        """Una base de datos de antes: lo guardado queda como electricidad, sin tocar nada más."""
        ruta = almacen.ruta_bd()
        con = sqlite3.connect(ruta)
        con.executescript(
            "CREATE TABLE analisis_ofertas (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT "
            "NOT NULL, usuario TEXT, id_solicitud INTEGER, ref TEXT, cliente TEXT, cups TEXT, "
            "suministros INTEGER, consumo REAL, inicio TEXT, ofertas INTEGER, ronda INTEGER, "
            "comercializadoras TEXT, mejor TEXT, ahorro REAL, estado TEXT NOT NULL, actualizado "
            "TEXT, actualizado_por TEXT, datos TEXT NOT NULL, curvas BLOB, excel BLOB, pdf BLOB);"
            "INSERT INTO analisis_ofertas (fecha, usuario, cliente, estado, datos) VALUES "
            "('2026-10-01', 'ana', 'ANTIGUO', 'En curso', '{}');")
        con.close()
        almacen._iniciado.clear()
        filas = almacen.listar_analisis()
        self.assertEqual([(f["cliente"], f["producto"]) for f in filas],
                         [("ANTIGUO", "electricidad")])


if __name__ == "__main__":
    unittest.main()
