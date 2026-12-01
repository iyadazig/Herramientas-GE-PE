# -*- coding: utf-8 -*-
"""Informes del análisis de ofertas: PDF con el formato de la plantilla (informe, relación de
suministros o ficha monopunto, condiciones; A4 o A3 según las columnas) y Excel de cálculo con
fórmulas vivas. Datos ficticios. La igualdad de las fórmulas con el motor se comprobó con Excel
en local (no hay Excel en las pruebas)."""

import io
import re
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import openpyxl

from analisis_ofertas import calculo, informe_excel, informe_pdf, informes
from analisis_ofertas import modelo as mo
from test_analisis_calculo import estudio, fijo, oferta


def _ofertas(e, n_fijas=2, n_index=2):
    e.actual = oferta(nombre="Contrato actual", es_actual=True, modalidad=mo.PASS_THROUGH,
                      atr_incluido=False, comercializadora="ELEIA ENERGÍA", duracion=12)
    e.actual.precios["6.1TD"] = [mo.PreciosAnio(termino_b=[0.0] * 6)]
    e.ofertas = []
    for i in range(n_fijas):
        e.ofertas.append(fijo(0.1 + i / 100, nombre=f"Fijo {i}", duracion=12 * (i % 3 + 1),
                              comercializadora=f"TOTALENERGIES {i}"))
    for i in range(n_index):
        o = oferta(nombre=f"Index PP {i}", modalidad=mo.PASS_POOL, ci_media_mensual=False,
                   atr_incluido=False, duracion=24, comercializadora="AXPO IBERIA",
                   condiciones={"validez": "Hasta el 28/11/2026", "pago": "15 días"})
        o.precios["6.1TD"] = [mo.PreciosAnio(termino_b=[20.0] * 6, ci=[1.08] * 6)]
        e.ofertas.append(o)
    return e


def _paginas(pdf: bytes) -> list:
    """[(ancho, alto, texto)] de cada página."""
    import fitz
    with fitz.open(stream=pdf, filetype="pdf") as d:
        return [(round(p.rect.width), round(p.rect.height), p.get_text().replace("\xa0", " "))
                for p in d]


def _invade_papel(pdf: bytes) -> list:
    """Palabras de los datos (no del papel ni el nº de página) que caen en la zona del logo, del
    texto del margen o del «GE&PE» gris."""
    import fitz
    malas = []
    with fitz.open(stream=pdf, filetype="pdf") as d:
        for n, p in enumerate(d):
            o = "horizontal" if p.rect.width > p.rect.height else "vertical"
            ruta = informe_pdf.papel(o, 1)
            z = informe_pdf.zona_libre(ruta)
            f = p.rect.width / z["ancho"]
            with fitz.open(str(ruta)) as papel:
                propias = {w[4] for w in papel[0].get_text("words")}
            for x0, y0, x1, y1, w, *_ in p.get_text("words"):
                if w in propias or w.startswith("Página") or w.isdigit() and y0 > p.rect.height - 45:
                    continue
                arriba = (z["arriba"] - informe_pdf.HUECO) * f
                abajo = p.rect.height - (z["abajo"] - informe_pdf.HUECO) * f
                if y0 < arriba - 1 or y1 > abajo + 1 or x0 < (z["izq"] - informe_pdf.HUECO) * f:
                    malas.append((n, w, round(y0), round(y1)))
    return malas


class Pdf(unittest.TestCase):
    def test_multipunto_ficha_resumen_y_condiciones(self):
        e = _ofertas(estudio(n_cups=2))
        res = calculo.calcular(e)
        b = informes.pdf(e, res, "REF", {"nombre": "Técnica GE&PE", "email": "tecnica@geype.com"})
        self.assertTrue(b.startswith(b"%PDF"))
        paginas = _paginas(b)
        self.assertGreaterEqual(len(paginas), 3)
        textos = [t for _, _, t in paginas]
        orden = [next(i for i, t in enumerate(textos) if clave in t)
                 for clave in ("RELACIÓN DE PUNTOS", "RESUMEN DEL ESTUDIO", "CONDICIONES DE LAS")]
        self.assertEqual(orden, sorted(orden))                 # ficha → resumen → condiciones
        self.assertIn("Consumo mensual por periodo", textos[0])   # gráficas de la cartera
        self.assertIn("Suministros de mayor consumo", textos[0])
        # cada hoja lleva el papel de GE&PE (marca de agua) y sin Fax
        self.assertTrue(all("Productividad" in t for t in textos))
        self.assertFalse(any("Fax" in t or "902 511 341" in t for t in textos))
        apaisadas = [t for a, al, t in paginas if a > al]
        self.assertTrue(apaisadas and all("954 636 737" in t for t in apaisadas))
        self.assertEqual(_invade_papel(b), [])

    def test_muchas_ofertas_pasan_a_a3(self):
        e = _ofertas(estudio(n_cups=2), n_fijas=3, n_index=14)
        b = informes.pdf(e, calculo.calcular(e))
        resumen = next(p for p in _paginas(b) if "RESUMEN DEL ESTUDIO" in p[2])
        self.assertEqual(resumen[:2], (1191, 842))             # A3 apaisado: letra legible
        # todas las hojas en el mismo papel (A3), también las condiciones
        self.assertEqual({max(a, al) for a, al, _ in _paginas(b)}, {1191})
        self.assertEqual(_invade_papel(b), [])

    def test_monopunto_ficha_vertical_primero(self):
        e = _ofertas(estudio(n_cups=1))
        b = informes.pdf(e, calculo.calcular(e))
        paginas = _paginas(b)
        ancho, alto = paginas[0][:2]
        self.assertLess(ancho, alto)                            # ficha vertical, la primera
        self.assertIn((ancho, alto), ((595, 842), (842, 1191)))  # A4 o A3 (todas iguales)
        self.assertIn("FICHA DEL PUNTO DE SUMINISTRO", paginas[0][2])
        self.assertEqual(_invade_papel(b), [])

    def test_zona_libre_de_los_papeles(self):
        for o in ("vertical", "horizontal"):
            z = informe_pdf.zona_libre(informe_pdf.papel(o, 1))
            # los datos pueden ir sobre el «GE&PE» gris, pero no sobre el pie (nombre y
            # dirección de GE&PE)
            self.assertTrue(25 < z["abajo"] < 60, z["abajo"])
            self.assertGreater(z["arriba"], 50)                # el logo
            self.assertGreater(z["izq"], 25)                   # texto del Registro Mercantil

    def test_nombre_de_la_oferta_duracion_y_ssaa(self):
        f = {"comercializadora": "TOTALENERGIES CLIENTES, S.A.U.", "nombre": "Total PP",
             "producto": "", "tipo": "Indexado", "modalidad": mo.PASS_POOL, "duracion": 24,
             "ssaa": "SSAA incluidos", "cierres": ""}
        self.assertEqual(informe_pdf.cabecera_oferta(f), "Total PP · 24 meses<br/>(SSAA incluidos)")
        f.update(nombre="", cierres="Por %")
        self.assertEqual(informe_pdf.cabecera_oferta(f),
                         "TOTALENERGIES CLIENTES, S.A.U. · 24 meses<br/>(SSAA incluidos, cierres)")


class Rondas(unittest.TestCase):
    """Informe de una ronda: sus ofertas (y las que se añadan a mano), la ronda en el título y
    la fila opcional de mejora frente a la ronda anterior."""

    def setUp(self):
        from analisis_ofertas import resultados
        self.R = resultados
        self.e = _ofertas(estudio(n_cups=2))                 # Fijo 0, Fijo 1, Index PP 0, Index PP 1
        r2 = mo.duplicar(self.e.ofertas[0], nombre="Fijo 0 R2", nueva_ronda=True)
        r2.precios["6.1TD"] = [mo.PreciosAnio(energia=[0.09] * 6)]   # baja el precio
        self.e.ofertas.append(r2)
        self.res = calculo.calcular(self.e)

    def test_rondas_filtro_y_mejora(self):
        self.assertEqual(self.R.rondas_con_ofertas(self.res), [1, 2])
        # posiciones: Fijo 0, Fijo 1, Index PP 0, Index PP 1, Fijo 0 R2
        self.assertEqual(self.R.ofertas_de_ronda(self.res, 2), [4])
        sub = self.R.solo_ofertas(self.res, [4, 3])
        self.assertEqual([r.oferta.nombre for r in sub["ofertas"]], ["Index PP 1", "Fijo 0 R2"])
        self.assertIs(sub["actual"], self.res["actual"])
        m = self.R.mejora_ronda_anterior(self.res, [4, 3])
        k = self.R.clave(self.e.ofertas[4])
        self.assertEqual(list(m), [k])                       # Index PP 1 no tiene ronda anterior
        self.assertEqual((m[k]["anterior"], m[k]["ronda_anterior"]), ("Fijo 0", 1))
        self.assertLess(m[k]["variacion"], 0)                # ha bajado
        self.assertAlmostEqual(m[k]["dif"], m[k]["variacion"] * m[k]["anio1_anterior"])

    def test_pdf_y_excel_de_la_segunda_ronda(self):
        nombres = self.R.ofertas_de_ronda(self.res, 2)
        sub = self.R.solo_ofertas(self.res, nombres)
        mejora = self.R.mejora_ronda_anterior(self.res, nombres)
        texto = " ".join(" ".join(p[2] for p in _paginas(
            informes.pdf(self.e, sub, ronda=2, mejora=mejora))).split())  # sin saltos de línea
        self.assertIn("RESUMEN DEL ESTUDIO DE OFERTAS DE RENOVACIÓN · 2ª RONDA", texto)
        self.assertIn("CONDICIONES DE LAS OFERTAS · 2ª RONDA", texto)
        self.assertIn("Mejora frente a la ronda anterior", texto)
        self.assertIn("vs 1ª ronda", texto)
        self.assertNotIn("Index PP 0", texto)                 # solo las ofertas del informe
        sin = " ".join(" ".join(p[2] for p in _paginas(informes.pdf(self.e, sub, ronda=2))).split())
        self.assertNotIn("Mejora frente a la ronda anterior", sin)   # sin la fila si no se pide
        wb = openpyxl.load_workbook(io.BytesIO(informes.excel(self.e, sub, ronda=2, mejora=mejora)))
        ws = wb["Resumen"]
        self.assertIn("2ª RONDA", ws["B5"].value)
        valores = [c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str)]
        self.assertIn("Mejora frente a la ronda anterior (primer año)", valores)
        self.assertTrue(any("vs 1ª ronda" in v for v in valores))
        self.assertEqual(len(wb.sheetnames), 4 + 1)            # solo la oferta de la 2ª ronda


class OfertasConElMismoNombre(unittest.TestCase):
    """Dos ofertas pueden llamarse igual (p. ej. «EDP» a 36 y a 60 meses): cada una tiene su
    ranking, su hoja del Excel y su fila de mejora (antes se pisaban por el nombre)."""

    def setUp(self):
        from analisis_ofertas import resultados
        self.R = resultados
        self.e = _ofertas(estudio(n_cups=1), n_fijas=0, n_index=0)
        for precio, meses, nombre in ((0.12, 12, "EDP"), (0.10, 24, "EDP"), (0.11, 12, "Endesa")):
            self.e.ofertas.append(fijo(precio, nombre=nombre, duracion=meses,
                                       comercializadora=nombre.upper()))
        self.res = calculo.calcular(self.e)

    def test_ranking_del_pdf(self):
        filas = self.R.comparativa(self.res)
        act = {"nombre": "ELEIA", "total": 1.0, "eur_mwh": 1.0}
        t = informe_pdf._tabla_ofertas("Fijo", filas, act, 3, 30)
        rank1 = [c.text for c in t._cellvalues[6][1:4]]
        rankp = [c.text for c in t._cellvalues[11][1:4]]
        # el más barato (EDP 24 m, 0,10) primero, luego Endesa (0,11) y EDP 12 m (0,12)
        self.assertEqual(rank1, ["3", "1", "2"])
        self.assertEqual(sorted(rankp), ["1", "2", "3"])
        esperado = {f["clave"]: i for i, f in enumerate(sorted(filas, key=self.R.orden), 1)}
        self.assertEqual(rankp, [str(esperado[f["clave"]]) for f in filas])

    def test_excel_una_hoja_por_oferta(self):
        wb = openpyxl.load_workbook(io.BytesIO(informes.excel(self.e, self.res)))
        self.assertEqual(len(wb.sheetnames), 4 + 3)          # las dos EDP tienen su hoja
        # el resumen enlaza cada columna con su propia hoja
        ws = wb["Resumen"]
        refs = {re.search(r"'?([^'!=]+)'?!", c.value).group(1) for row in ws.iter_rows()
                for c in row if isinstance(c.value, str) and c.value.startswith("=")
                and "!" in c.value and "Contrato" not in c.value
                and "Información" not in c.value and "Parámetros" not in c.value}
        self.assertEqual(len(refs), 3)

    def test_seleccion_de_ronda_por_posicion(self):
        sub = self.R.solo_ofertas(self.res, [0])
        self.assertEqual([(r.oferta.nombre, r.n_meses) for r in sub["ofertas"]], [("EDP", 12)])


class Excel(unittest.TestCase):
    def setUp(self):
        self.e = _ofertas(estudio(n_cups=2))
        self.res = calculo.calcular(self.e)
        self.wb = openpyxl.load_workbook(io.BytesIO(informes.excel(self.e, self.res, "REF")))

    def test_hojas(self):
        self.assertEqual(self.wb.sheetnames[:4], ["Resumen", "Info suministro",
                                                  "Parámetros utilizados", "Contrato actual"])
        self.assertEqual(len(self.wb.sheetnames), 4 + len(self.e.ofertas))

    def test_formulas_vivas(self):
        ws = self.wb["AXPO IBERIA index. PP 24M"]   # la oferta «Index PP 0»
        self.assertTrue(str(ws["H8"].value).startswith("="))           # coste total del contrato
        formulas = [c.value for row in ws.iter_rows() for c in row
                    if isinstance(c.value, str) and c.value.startswith("=")]
        self.assertTrue(any("SUMPRODUCT" in f for f in formulas))       # consumo × precio
        self.assertTrue(any("'Parámetros utilizados'!" in f for f in formulas))
        self.assertTrue(any("'Info suministro'!" in f for f in formulas))
        rs = self.wb["Resumen"]
        enlaces = [c.value for row in rs.iter_rows() for c in row
                   if isinstance(c.value, str) and "'AXPO IBERIA index. PP 24M'!" in c.value]
        self.assertTrue(enlaces)

    def test_total_por_tarifa_en_multipunto(self):
        ws = self.wb["TOTALENERGIES 0 Fijo 12M"]      # la oferta «Fijo 0»
        textos = [c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str)]
        self.assertTrue(any(t.startswith("TOTAL DE LA CARTERA") for t in textos))
        self.assertTrue(any(t.startswith("TOTAL TARIFA 6.1TD") for t in textos))

    def test_indexado_una_columna_por_concepto(self):
        """Pass-Through: cada concepto de la fórmula en su columna; Pass-Pool: término B aparte."""
        pt = mo.Oferta(nombre="PT", modalidad=mo.PASS_THROUGH, atr_incluido=False,
                       pagos_capacidad=True, om=True, os=True, srad=True, desvios=0.4, fee=0.9,
                       k=0.015, fnee=mo.NETO, ssaa_modo=mo.SSAA_PERIODO)
        titulos = [t for t, _, _ in informe_excel.columnas_oferta(pt, hay_b=False)]
        self.assertEqual(titulos, ["ATR potencia", "ATR energía", "Precio OMIE",
                                   "Costes de ajuste (SSAA)", "Pagos por capacidad", "Pago O.M.",
                                   "Pago O.S.", "Desvíos / CC", "SRAD", "FNEE", "CG (fee)",
                                   "Impuesto municipal", "IEE", "Servicios y alquiler"])
        pp = mo.Oferta(nombre="PP", modalidad=mo.PASS_POOL, atr_incluido=True)
        self.assertEqual([t for t, _, _ in informe_excel.columnas_oferta(pp, hay_b=True)],
                         ["ATR potencia", "Energía fijo", "Precio OMIE", "IEE", "Servicios y alquiler"])
        self.assertEqual(informe_excel.columnas_oferta(fijo(0.1), hay_b=False), informe_excel.COLS_FIJO)

    def test_nombres_de_hoja_unicos_y_validos(self):
        usados = set()
        a = informe_excel._nombre_hoja("Oferta: 12/24 [x]", usados)
        b = informe_excel._nombre_hoja("Oferta: 12/24 [x]", usados)
        self.assertNotEqual(a, b)
        self.assertFalse(re.search(r"[\[\]\*\?/\\:]", a))


if __name__ == "__main__":
    unittest.main()


class GraficaCosteMensual(unittest.TestCase):
    def setUp(self):
        from analisis_ofertas import resultados
        self.R = resultados
        self.e = _ofertas(estudio(n_cups=2))             # duraciones 12 y 24 meses
        self.res = calculo.calcular(self.e)
        self.graf = [self.res["ofertas"][0], self.res["ofertas"][1]]

    def test_datos(self):
        d = self.R.coste_mensual(self.res, self.graf)
        self.assertEqual([s["nombre"] for s in d["series"]][0], "Contrato actual")
        self.assertEqual(len(d["series"]), 3)
        n = len(d["meses"])
        self.assertEqual(n, 24)
        corta = d["series"][1]                           # 12 meses: el resto, sin dato
        self.assertEqual(sum(v is not None for v in corta["valores"]), 12)
        self.assertAlmostEqual(sum(v for v in corta["valores"] if v), self.graf[0].total, 2)
        self.assertTrue(all(v is not None for v in d["series"][0]["valores"]))

    def test_nombre_como_el_informe(self):
        """Comercializadora corta · modalidad · duración; el «Nombre de la oferta» no sale."""
        r = self.res["ofertas"][0]
        r.oferta.nombre = "Endesa PF 12 m"
        r.oferta.comercializadora = "ENDESA ENERGÍA, S.A.U."
        self.assertEqual(self.R.nombre_serie(r), "ENDESA · Fijo · 12M")
        r.oferta.modalidad = mo.PASS_THROUGH
        self.assertEqual(self.R.nombre_serie(r), "ENDESA · index. PT · 12M")

    def test_pdf_con_y_sin_grafica(self):
        sin = _paginas(informes.pdf(self.e, self.res))
        b = informes.pdf(self.e, self.res, grafica=self.graf)
        con = _paginas(b)
        self.assertEqual(len(con), len(sin) + 1)
        textos = [t for _, _, t in con]
        orden = [next(i for i, t in enumerate(textos) if c in t)
                 for c in ("RESUMEN DEL ESTUDIO", "EVOLUCIÓN DEL COSTE MENSUAL", "CONDICIONES DE")]
        self.assertEqual(orden, sorted(orden))
        g = textos[orden[1]]
        self.assertIn("Contrato actual", g)
        self.assertIn("TOTALENERGIES 0 · Fijo · 12M", g)
        self.assertEqual(_invade_papel(b), [])

    def test_excel_hoja_grafica_enlazada(self):
        wb = openpyxl.load_workbook(io.BytesIO(informes.excel(self.e, self.res, "REF",
                                                              grafica=self.graf)))
        self.assertEqual(wb.sheetnames[:2], ["Resumen", "Gráfica"])
        ws = wb["Gráfica"]
        self.assertEqual(len(ws._charts), 1)
        self.assertEqual(len(ws._images), 1)                # marca de agua
        cab = next(r for r in range(1, 60) if ws.cell(r, 1).value == "Mes")
        self.assertEqual([ws.cell(cab, c).value for c in (2, 3)], ["Contrato actual",
                                                                   self.R.nombre_serie(self.graf[0])])
        self.assertTrue(str(ws.cell(cab + 1, 3).value).startswith("='TOTALENERGIES 0 Fijo 12M'!"))
        self.assertIsNone(ws.cell(cab + 13, 3).value)        # la de 12 meses acaba
        sin = openpyxl.load_workbook(io.BytesIO(informes.excel(self.e, self.res, "REF")))
        self.assertNotIn("Gráfica", sin.sheetnames)
