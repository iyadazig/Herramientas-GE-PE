# -*- coding: utf-8 -*-
"""Excel de cálculo del análisis de gas (analisis_gas/informe_excel.py): estructura como el de
electricidad, fórmulas vivas y, si está Excel (solo en local), que recalculado da lo mismo que el
motor de gas al céntimo. Datos ficticios."""
import datetime as dt
import io
import os
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_analisis_gas import estudio_con_ofertas  # noqa: E402

from analisis_gas import informe_excel as ix  # noqa: E402
from analisis_gas import modelo as mo  # noqa: E402
from analisis_gas import resultados as rs  # noqa: E402


def variantes():
    """Oferta con inicio a mitad de mes, una de 6 meses, alquiler, TF/TV ofertados, GTS aparte y
    un suministro sin precio en la oferta (va al contrato actual)."""
    e = estudio_con_ofertas()
    e.suministros[0].alquiler_mes = 12.5
    e.ofertas[1].fecha_inicio = dt.date(2027, 3, 15)
    e.ofertas[0].duracion_meses = 6
    for p in e.ofertas[3].precios.values():
        p.tf_modo, p.tf_ofertado, p.fee_mes = "Ofertado", 900.0, 15.0
        p.tv_modo, p.tv_ofertado, p.gts_cnmc_aparte = "Ofertado", 2.5, True
    return e


class Calendario(unittest.TestCase):
    def test_tramos(self):
        cal = ix.calendario(dt.date(2027, 3, 15), 18)
        self.assertEqual(cal[0]["desde"], dt.date(2027, 3, 15))
        self.assertEqual(cal[-1]["hasta"], dt.date(2028, 9, 15))
        self.assertEqual(sum(t["dias"] for t in cal),
                         (dt.date(2028, 9, 15) - dt.date(2027, 3, 15)).days)
        # el mes de la ventana se parte: 1-14 de marzo de 2028 en el año 1, el resto en el 2
        marzo = [t for t in cal if (t["anio"], t["mes"]) == (2028, 3)]
        self.assertEqual([(t["dias"], t["anio_contrato"]) for t in marzo], [(14, 1), (17, 2)])
        self.assertEqual({t["periodo"] for t in cal}, {1})
        corto = ix.calendario(dt.date(2027, 1, 1), 6)         # año 1 entero, periodo de 6 meses
        self.assertEqual(len(corto), 12)
        self.assertEqual([t["periodo"] for t in corto], [1] * 6 + [0] * 6)


class Estructura(unittest.TestCase):
    def test_hojas_y_formulas(self):
        e = variantes()
        res = mo.calcular(e)
        wb = openpyxl.load_workbook(io.BytesIO(ix.excel(e, res, "REF")))
        self.assertEqual(wb.sheetnames[:6], ["Resumen", "Gráfica", "Info suministro",
                                             "Parámetros utilizados", "Contrato actual",
                                             "Contrato actual 15-03-27"])
        self.assertEqual(len(wb.sheetnames), 6 + len(res["ofertas"]))
        for n in wb.sheetnames[4:]:
            ws = wb[n]
            formulas = sum(1 for r in ws.iter_rows() for c in r
                           if isinstance(c.value, str) and c.value.startswith("="))
            self.assertGreater(formulas, 100, n)
        # el suministro sin precio en la oferta va al contrato actual
        ws = wb["REPSOL Fijo 24M R2"]
        textos = [c.value for r in ws.iter_rows() for c in r if isinstance(c.value, str)]
        self.assertTrue(any("NO OFERTADO" in t for t in textos))
        self.assertTrue(any(t.startswith("=SUMIFS('Contrato actual'!") for t in textos))

    def test_sin_grafica(self):
        e = estudio_con_ofertas()
        res = mo.calcular(e)
        wb = openpyxl.load_workbook(io.BytesIO(ix.excel(e, res, grafica=[])))
        self.assertNotIn("Gráfica", wb.sheetnames)


def _hay_excel():
    try:
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        return False


@unittest.skipUnless(_hay_excel(), "sin Excel (solo en local)")
class RecalculadoConExcel(unittest.TestCase):
    def test_igual_que_el_motor(self):
        import win32com.client
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        try:
            for est in (estudio_con_ofertas(), variantes()):
                res = mo.calcular(est)
                ofs = [r["objeto"] for r in res["ofertas"]]
                with tempfile.TemporaryDirectory() as tmp:
                    ruta = os.path.join(tmp, "gas.xlsx")
                    Path(ruta).write_bytes(ix.excel(est, res, "REF"))
                    wb = xl.Workbooks.Open(ruta)
                    try:
                        xl.CalculateFull()

                        def resultado(hoja, etiqueta):
                            ws = wb.Worksheets(hoja)
                            for r in range(7, 30):
                                if ws.Range(f"E{r}").Value == etiqueta:
                                    return ws.Range(f"H{r}").Value
                            raise KeyError(etiqueta)
                        self.assertAlmostEqual(resultado("Contrato actual", "Coste año 1 (€/año)"),
                                               res["actual"]["total"], places=6)
                        usados = set()
                        for r in res["ofertas"]:
                            hoja = ix._nombre_hoja(
                                ix.nombre_oferta(r["objeto"]).replace(" · ", " "), usados)
                            for et, v in (("Coste año 1 (€/año)", r["total"]),
                                          ("Coste medio anual (€/año)", r["media_periodo"]),
                                          ("Contrato actual en el primer año de la oferta (€/año)",
                                           r["actual_mismo_periodo_anios"][0]),
                                          ("Contrato actual en los mismos meses (€/año)",
                                           r["actual_mismo_periodo"]),
                                          ("Coste unitario año 1 (€/MWh)", r["eur_mwh"])):
                                self.assertAlmostEqual(resultado(hoja, et), v, places=6,
                                                       msg=f"{hoja}: {et}")
                        # gráfica: igual que el coste mensual de la app y del PDF
                        ws = wb.Worksheets("Gráfica")
                        cm = rs.coste_mensual(est, ofs, ix.nombre_oferta)
                        f_tab = next(f for f in range(1, 80) if ws.Range(f"A{f}").Value == "Mes")
                        for k in range(len(cm["meses"])):
                            for j, sr in enumerate(cm["series"]):
                                v = ws.Cells(f_tab + 1 + k, 2 + j).Value
                                if sr["valores"][k] is None:
                                    self.assertIsNone(v)
                                else:
                                    self.assertAlmostEqual(v, sr["valores"][k], places=6)
                    finally:
                        wb.Close(False)
        finally:
            xl.Quit()


if __name__ == "__main__":
    unittest.main()
