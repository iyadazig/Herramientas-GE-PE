# -*- coding: utf-8 -*-
"""Producto (electricidad o gas) en «Estudios»: selector al principio de «Nueva solicitud»,
filtro de «Solicitudes guardadas» y producto que pasa Mi espacio. Datos ficticios."""

import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from streamlit.testing.v1 import AppTest

from mi_espacio import datos as P
from ofertas import paginas as op
from ofertas import solicitud as so

CUPS_E, CUPS_G = "ES0031000000000001AB", "ES0230000000000001CD"


def _sol(id_, producto, estado="Preparada", cliente="CLIENTE PRUEBA"):
    return {"id": id_, "producto": producto, "estado": estado, "cliente": cliente,
            "cups": CUPS_G if producto == so.GAS else CUPS_E, "ref": "R%d" % id_,
            "comercializadoras": ""}


class FiltroGuardadas(unittest.TestCase):
    def setUp(self):
        # None: guardada antes de haber solicitudes de gas (es de electricidad)
        self.sols = [_sol(1, None), _sol(2, so.ELECTRICIDAD), _sol(3, so.GAS, "Enviada")]

    def test_producto_de_las_antiguas(self):
        self.assertEqual(op.producto_guardada(self.sols[0]), so.ELECTRICIDAD)
        self.assertEqual(op.producto_guardada(self.sols[2]), so.GAS)

    def test_filtro_de_producto(self):
        ids = lambda **kw: [s["id"] for s in op.filtrar_guardadas(self.sols, **kw)]
        self.assertEqual(ids(), [1, 2, 3])
        self.assertEqual(ids(producto=op.TODOS), [1, 2, 3])
        self.assertEqual(ids(producto=so.ELECTRICIDAD), [1, 2])
        self.assertEqual(ids(producto=so.GAS), [3])
        self.assertEqual(ids(producto=so.GAS, estados=["Preparada"]), [])
        self.assertEqual(ids(producto=so.ELECTRICIDAD, buscar="r2"), [2])


def _script_selector():
    import streamlit as st
    from ofertas import paginas as op
    st.session_state.elegido = op.selector_producto()


class Selector(unittest.TestCase):
    def _elegido(self, **estado):
        at = AppTest.from_function(_script_selector)
        for k, v in estado.items():
            at.session_state[k] = v
        at.run()
        self.assertFalse(at.exception)
        return at

    def test_por_defecto_electricidad(self):
        at = self._elegido()
        self.assertEqual(at.session_state.elegido, so.ELECTRICIDAD)

    def test_producto_pedido_desde_otra_pagina(self):
        at = self._elegido(**{op.PRODUCTO_PEDIDO: so.GAS})
        self.assertEqual(at.session_state.elegido, so.GAS)

    def test_el_de_la_solicitud_cargada(self):
        at = self._elegido(sol_valores={"sol_producto": so.GAS},
                           **{op.PRODUCTO_PEDIDO: so.ELECTRICIDAD})
        self.assertEqual(at.session_state.elegido, so.GAS)
        # cargada antes de guardar el producto en el formulario: el de sus suministros
        at = self._elegido(sol_valores={}, sol_cargada={"fichas": [{"tipo": so.GAS}]})
        self.assertEqual(at.session_state.elegido, so.GAS)

    def test_cambiar_y_recordar(self):
        at = self._elegido()
        at.radio(key="sol_producto").set_value(so.GAS).run()
        self.assertEqual(at.session_state.elegido, so.GAS)
        self.assertEqual(at.session_state[op.PRODUCTO_PEDIDO], so.GAS)


class ProductoMiEspacio(unittest.TestCase):
    def test_producto_del_cuadro(self):
        sums = [{"datos": {"CUPS": CUPS_E, "Tipo suministro": "Electricidad"}},
                {"datos": {"CUPS": CUPS_G, "Tipo suministro": "Gas"}},
                {"datos": {"CUPS": "ES0031000000000002AB", "Tipo suministro": ""}}]
        self.assertEqual(P.producto_de_cups(sums, [CUPS_G]), so.GAS)
        self.assertEqual(P.producto_de_cups(sums, [CUPS_E, "ES0031000000000002AB"]),
                         so.ELECTRICIDAD)
        self.assertIsNone(P.producto_de_cups(sums, [CUPS_E, CUPS_G]))       # se mezclan
        self.assertIsNone(P.producto_de_cups(sums, ["ES0031000000000002AB"]))  # sin tipo


def _script_origen():
    from unittest import mock
    import streamlit as st
    from analisis_ofertas import paginas as ap
    sols = [{"id": 1, "producto": None, "usuario": "u", "fecha": "2026-11-30T10:00:00",
             "ref": "E", "cliente": "CLIENTE E", "suministros": 1, "estado": "Preparada"},
            {"id": 2, "producto": "gas", "usuario": "u", "fecha": "2026-11-30T10:00:00",
             "ref": "G", "cliente": "CLIENTE G", "suministros": 1, "estado": "Preparada"}]
    # la descarga se anota en la sesion: (contenido, nombre del fichero)
    anotar = lambda *a, **k: st.session_state.update(descarga=(a[3], a[4]))  # noqa: E731
    with mock.patch.object(ap.almacen, "listar_solicitudes", return_value=sols), \
            mock.patch.object(ap.almacen, "listar_usuarios", return_value=[]), \
            mock.patch.object(ap.estilo, "boton_descarga", side_effect=anotar):
        ap._origen()


class OrigenAnalisis(unittest.TestCase):
    def _at(self, producto, modo):
        at = AppTest.from_function(_script_origen)
        at.session_state["ao_producto"] = producto
        at.session_state["ao_modo_origen"] = modo
        at.session_state["ao_f_usuarios"] = []
        at.run()
        self.assertFalse(at.exception)
        return at

    def test_plantilla_del_producto(self):
        from ofertas import plantilla as pl
        for producto in (so.ELECTRICIDAD, so.GAS):
            at = self._at(producto, "Suministros de la plantilla Excel")
            datos, nombre = at.session_state.descarga
            self.assertEqual(nombre, "plantilla_suministros_%s.xlsx" % producto)
            self.assertEqual(datos, pl.plantilla_excel([], (), producto))
        self.assertNotEqual(pl.plantilla_excel([], (), so.GAS),
                            pl.plantilla_excel([], (), so.ELECTRICIDAD))

    def test_solicitudes_del_producto(self):
        at = self._at(so.ELECTRICIDAD, "Una solicitud de ofertas guardada")
        self.assertEqual(at.selectbox(key="ao_sol").options, ["Nº 1 · CLIENTE E · Ref. E · "
                                                              "1 suministros · Preparada"])
        at = self._at(so.GAS, "Una solicitud de ofertas guardada")
        self.assertEqual(at.selectbox(key="ao_sol").value, 2)
        # el análisis de gas ya se puede crear
        self.assertFalse(at.button[0].disabled)
        self.assertFalse(any("en preparación" in i.value for i in at.info))


def _script_sin_suministros():
    from unittest import mock
    import streamlit as st
    from analisis_ofertas import paginas as ap
    vacia = {"id": 1, "producto": None, "usuario": "u", "fecha": "2026-11-30T10:00:00",
             "ref": "E", "cliente": "CLIENTE E", "suministros": 0, "estado": "Preparada",
             "datos": {"cabecera": {}, "suministros": []}}
    with mock.patch.object(ap.almacen, "listar_solicitudes", return_value=[vacia]),             mock.patch.object(ap.almacen, "listar_usuarios", return_value=[]),             mock.patch.object(ap.almacen, "solicitud", return_value=vacia):
        ap.pagina_nuevo_analisis()


def _script_estudio_vacio():
    import streamlit as st
    from analisis_gas import paginas as gp
    from analisis_ofertas import paginas as ap
    from analisis_ofertas import modelo as mo
    if st.session_state.get("_gas"):
        from analisis_gas import modelo as mg
        import datetime as dt
        gp.empezar(mg.EstudioGas(fecha_inicio=dt.date(2027, 1, 1)), [])
    elif "ao_estudio" not in st.session_state:
        import datetime as dt
        e = mo.Estudio(inicio=dt.date(2027, 1, 1))
        e.actual = mo.Oferta(nombre="Contrato actual", es_actual=True)
        st.session_state.ao_estudio = e
    st.session_state._gas = False
    ap.pagina_nuevo_analisis()


class SinSuministros(unittest.TestCase):
    """Una solicitud sin suministros no crea el análisis, y un estudio vacío no rompe la
    página (KeyError 'Reducción IEE (%)' de la tabla de suministros vacía)."""

    def test_no_se_crea(self):
        for producto in (so.ELECTRICIDAD, so.GAS):
            at = AppTest.from_function(_script_sin_suministros)
            at.session_state["ao_producto"] = producto
            at.session_state["ao_modo_origen"] = "Una solicitud de ofertas guardada"
            at.session_state["ao_f_usuarios"] = []
            if producto == so.GAS:
                at.session_state["ao_producto"] = so.ELECTRICIDAD   # la ficticia es de electricidad
            at.run()
            next(b for b in at.button if b.label == "Crear el análisis").click().run()
            self.assertFalse(at.exception, at.exception)
            self.assertTrue(any("No hay ningún suministro" in x.value for x in at.error))
            self.assertNotIn("ao_estudio", at.session_state)

    def test_estudio_vacio_no_rompe(self):
        for gas in (False, True):
            at = AppTest.from_function(_script_estudio_vacio, default_timeout=60)
            at.session_state["_gas"] = gas
            at.run()
            self.assertFalse(at.exception, (gas, at.exception))
            self.assertTrue(any("No hay ningún suministro" in x.value for x in at.error), gas)


if __name__ == "__main__":
    unittest.main()
