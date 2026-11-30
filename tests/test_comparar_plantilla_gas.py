# -*- coding: utf-8 -*-
"""herramientas/comparar_plantilla_gas.py con un estudio ficticio: se rellena la plantilla de gas
con el caso de tests/caso_gas.py (y el año de gas 2028 distinto), Excel la recalcula y la app
tiene que dar los mismos importes al céntimo. Solo en local: hace falta la carpeta
../Plantilla_estudios_gas y Excel (se salta si no están)."""

import shutil
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).parent))

from herramientas import comparar_plantilla_gas as cpg

PLANTILLA_XLSX = cpg.PLANTILLA / "Plantilla_Estudio_Gas_Multipunto_2027.xlsx"


def _hay_excel() -> bool:
    try:
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        return False


@unittest.skipUnless(PLANTILLA_XLSX.exists() and _hay_excel(),
                     "sin la plantilla de gas o sin Excel")
class CompararConLaPlantilla(unittest.TestCase):
    def test_caso_completo_cuadra(self):
        import openpyxl
        import win32com.client  # noqa: F401 (solo para saber si está)
        from caso_gas import CAMBIOS_2028, CURVA_L, INICIO, caso
        imp, original = cpg._importador(cpg.PLANTILLA)
        sys.path.insert(0, str(cpg.PLANTILLA / "tests"))
        try:
            from caso_completo import caso as caso_original
        finally:
            sys.path.remove(str(cpg.PLANTILLA / "tests"))
        self.assertEqual(len(caso()[1]), len(caso_original()[1]))
        with tempfile.TemporaryDirectory() as d:
            ruta = Path(d) / "estudio_prueba.xlsx"
            shutil.copy(PLANTILLA_XLSX, ruta)
            wb = openpyxl.load_workbook(ruta)
            sums, ofs = caso_original()
            imp.escribir_estudio(wb, sums, ofs, INICIO, curva_lista=CURVA_L)
            tr = wb["Tarifas reguladas"]
            tr["H24"] = CAMBIOS_2028["cuota_gts"]
            tr["F29"] = f"=F18*{CAMBIOS_2028['rl4_tf']}"
            tr["G30"] = f"=G19*{CAMBIOS_2028['rl5_tv']}"
            tr["L30"] = f"=L19*{CAMBIOS_2028['rl5_tv']}"
            wb.save(ruta)
            xl = win32com.client.DispatchEx("Excel.Application")
            xl.Visible, xl.DisplayAlerts = False, False
            try:
                libro = xl.Workbooks.Open(str(ruta))
                xl.CalculateFull()
                libro.Save()
                libro.Close(False)
            finally:
                xl.Quit()
            lineas = []
            mal = cpg.comparar(ruta, salida=lineas.append)
        self.assertEqual(mal, 0, "\n".join(l for l in lineas if l.startswith("MAL")))
        self.assertGreater(len(lineas), 30)


if __name__ == "__main__":
    unittest.main()
