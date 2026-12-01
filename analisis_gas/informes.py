# -*- coding: utf-8 -*-
"""
INFORMES DEL ANÁLISIS DE OFERTAS DE GAS (sin Streamlit)
=======================================================
    pdf(e, res, ref, tecnico)    informe para el cliente sobre el papel de GE&PE (A4 apaisado),
                                 con las mismas piezas que el de electricidad (informe_pdf):
        1. Relación de puntos de suministro (con quién hace el estudio) y consumo mensual.
        2. Resumen del estudio de ofertas con las tablas del de electricidad (precio fijo e
           indexado frente al contrato actual, mejor oferta, primer año y periodo total), el
           precio de MIBGAS estimado por trimestre y las notas.
        3. Evolución del coste mensual (las ofertas elegidas para la gráfica, sin IVA).
        4. Condiciones de las ofertas (y del contrato actual).
    Las ofertas se nombran como en electricidad: «Nombre · N meses (peajes …)».
    excel(e, res, ref, tecnico)  Excel de resultados en valores: Resumen, Suministros, Contrato
                                 actual (ficha y precio de cada suministro), Precios de las
                                 ofertas, Coste por suministro, una hoja por oferta con su nombre
                                 (suministro × concepto, año 1, y coste por año de contrato),
                                 Coste mensual con su gráfica y Parámetros utilizados.
Importes sin IVA. res = modelo.calcular(e).
"""

import datetime as dt
import io
import re
from xml.sax.saxutils import escape

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XlImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.graphics.charts.barcharts import VerticalBarChart
from reportlab.graphics.shapes import Drawing
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.platypus import (BaseDocTemplate, Frame, PageBreak, PageTemplate, Paragraph,
                                Spacer, Table, TableStyle)

from analisis_gas import modelo as mo
from analisis_gas import motor
from analisis_gas import parametros
from analisis_gas import resultados as rs
from analisis_ofertas import comercializadoras as coms
from analisis_ofertas import informe_pdf as ip

MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
C = ip.C
_st, _eur, _num, _pct = ip._st, ip._eur, ip._num, ip._pct


# =================================================================== PDF
def _cabecera(e: mo.EstudioGas, ancho: float, titulo: str, ref: str) -> list:
    sub = " · ".join(x for x in (f"CIF {e.cif}" if e.cif else "", f"Ref. {ref}" if ref else "",
                                  f"Inicio de suministro {e.fecha_inicio:%d/%m/%Y}"
                                  if e.fecha_inicio else "", "Gas natural") if x)
    arriba = Table([[Paragraph(escape((e.cliente or "").upper()), _st("g_cli", 12, True, alin=0)),
                     Paragraph(escape(sub), _st("g_sub", 8, color=C["gris"], alin=2))]],
                   colWidths=[ancho * 0.6, ancho * 0.4])
    arriba.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "BOTTOM"),
                                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                ("RIGHTPADDING", (0, 0), (-1, -1), 0)]))
    barra = Table([[Paragraph(titulo, _st("g_tit", 11, True, colors.white))]], colWidths=[ancho],
                  rowHeights=[8 * mm])
    barra.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), C["navy"]),
                               ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    return [arriba, Spacer(1, 2 * mm), barra, Spacer(1, 3 * mm)]


def _estilo_tabla(t: Table, cabecera_filas: int = 1, primera_col: bool = False) -> Table:
    estilo = [("GRID", (0, 0), (-1, -1), 0.4, C["linea"]),
              ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
              ("BACKGROUND", (0, 0), (-1, cabecera_filas - 1), C["teal"]),
              ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]
    if primera_col:
        estilo.append(("BACKGROUND", (0, cabecera_filas), (0, -1), C["lteal"]))
    t.setStyle(TableStyle(estilo))
    return t


def _relacion(e: mo.EstudioGas, ancho: float) -> list:
    cab = ["Suministro", "CUPS", "Tarifa", "Término fijo", "Qd (kWh/día)", "Impuesto (IEH)",
           "Consumo anual (kWh)"]
    filas = [[Paragraph(c, _st(f"g_rc{i}", 7.5, True, colors.white)) for i, c in enumerate(cab)]]
    for s in e.suministros:
        ieh = s.uso_ieh + (f" ({_num(s.pct_ieh * 100, 0)} %)" if s.pct_ieh is not None else "")
        filas.append([Paragraph(escape(s.nombre), _st("g_r0", 7.5, alin=0)),
                      Paragraph(escape(s.cups or "-"), _st("g_r1", 7.5)),
                      s.tarifa, "Por capacidad" if s.telemedida or s.tarifa == "RL.7"
                      else "Por cliente", _num(s.qd, 0) if s.qd else "-", ieh,
                      _eur(sum(s.perfil()))])
    total = sum(sum(s.perfil()) for s in e.suministros)
    filas.append([Paragraph("<b>Total</b>", _st("g_rt", 7.5, alin=0)), "", "", "", "", "",
                  _eur(total)])
    pesos = [0.2, 0.2, 0.07, 0.12, 0.11, 0.15, 0.15]
    t = Table(filas, colWidths=[ancho * p for p in pesos], repeatRows=1)
    _estilo_tabla(t)
    t.setStyle(TableStyle([("FONTSIZE", (0, 1), (-1, -1), 7.5),
                           ("ALIGN", (2, 1), (-1, -1), "CENTER"),
                           ("BACKGROUND", (0, -1), (-1, -1), C["total"])]))
    return [t]


def _grafica_consumo(e: mo.EstudioGas, ancho: float, alto: float) -> Drawing:
    """Barras del consumo de cada mes de la cartera (kWh)."""
    d = Drawing(ancho, alto)
    g = VerticalBarChart()
    g.x, g.y, g.width, g.height = 22 * mm, 10 * mm, ancho - 28 * mm, alto - 16 * mm
    g.data = [[sum(s.perfil()[m] for s in e.suministros) for m in range(12)]]
    g.categoryAxis.categoryNames = [m.capitalize() for m in MESES]
    g.bars[0].fillColor = C["teal"]
    g.valueAxis.valueMin = 0
    g.valueAxis.labelTextFormat = lambda v: f"{v:,.0f}".replace(",", ".")
    g.valueAxis.visibleGrid = 1
    g.valueAxis.gridStrokeColor = C["linea"]
    for eje in (g.categoryAxis, g.valueAxis):
        eje.labels.fontName, eje.labels.fontSize = "Helvetica", 7
    d.add(g)
    return d


def _realizado(tecnico: dict, fecha: dt.date, ancho: float):
    return ip._realizado(tecnico, fecha, ancho)


def nombre_actual(e: mo.EstudioGas) -> str:
    """«ENDESA · Fijo» o «ENDESA · index. MIBGAS» (columna «Contrato actual», como electricidad)."""
    a = e.actual
    if a is None:
        return ""
    return coms.nombre_informe(a.comercializadora, a.modalidad_efectiva())


def corto(comercializadora: str) -> str:
    """Nombre corto de la comercializadora (lista de analisis_ofertas.comercializadoras)."""
    return coms.corto(comercializadora)


def nombre_informe(o) -> str:
    """Nombre de la oferta en el PDF, el Excel y la gráfica, como electricidad: nombre corto de
    la comercializadora · modalidad · duración («REPSOL · index. MIBGAS · 18M»; «· R2» desde la
    2.ª ronda)."""
    return coms.nombre_informe(o.comercializadora, o.modalidad_efectiva(), o.duracion_meses,
                               o.ronda, o.nombre)


def filas_informe(res: dict) -> list:
    """Filas de rs.comparativa con los nombres de campo de las de electricidad, para dibujar las
    tablas del resumen con informe_pdf._tabla_ofertas (mismo formato) y la cabecera de cada
    oferta con informe_pdf.cabecera_oferta: «Nombre · N meses» y, entre paréntesis, cómo van
    los peajes (y si lleva coberturas)."""
    salida = []
    for f in rs.comparativa(res):
        o = f["objeto"]
        salida.append({
            "clave": f["n"], "nombre": o.nombre, "nombre_informe": nombre_informe(o),
            "comercializadora": o.comercializadora,
            "tipo": "Fijo" if f["tipo"] == "Fija" else "Indexado", "duracion": f["duracion"],
            "ronda": f["ronda"], "ssaa": o.resumen_peajes(), "cierres": "",
            "anio1": f["anio1"], "anio1_eur_mwh": f["eur_mwh"],
            "actual_anio1": f["actual_anio1"], "dif_anio1": f["variacion"],
            "variacion_anio1": f["variacion_pct"], "media_anual": f["media_periodo"],
            "actual_mismo_periodo": f["actual_periodo"], "variacion": f["diferencia_periodo_pct"],
            "objeto": o})
    return salida


def cabecera(f: dict) -> str:
    """Cabecera de una oferta (como electricidad) en una línea."""
    return ip.cabecera_oferta(f).replace("<br/>", " ")


def _cuadro_mercado(e: mo.EstudioGas, ofertas: list = None) -> tuple:
    """Precio de MIBGAS estimado por trimestre de cada año que cubren las ofertas y su media
    anual (como el «Precio de mercado estimado» de electricidad)."""
    c = rs.cuadro_mercado(e, ofertas)
    anios = c["anios"]
    cab = [Paragraph("Trimestre", _st("gq0", 8, True))] + [
        Paragraph(str(a), _st("gqa", 8, True)) for a in anios]
    datos = [[Paragraph("Precio de MIBGAS estimado (€/MWh)", _st("gqt", 8.5, True, colors.white,
                                                              0))] + [""] * len(anios), cab]
    for q in range(1, 5):
        datos.append([Paragraph(f"Q{q}", _st("gqq", 8, True))] + [
            Paragraph(_num(c["trimestres"][a][q]), _st("gqv", 8, alin=1))
            if c["trimestres"][a][q] is not None else "" for a in anios])
    datos.append([Paragraph("Media anual", _st("gqm", 8, True, colors.white, 1))] + [
        Paragraph(_num(c["medias"][a]), _st("gqmv", 8, True, colors.white, 1)) for a in anios])
    t = Table(datos, colWidths=[28 * mm] + [22 * mm] * len(anios))
    t.setStyle(TableStyle([("SPAN", (0, 0), (-1, 0)), ("BACKGROUND", (0, 0), (-1, 0), C["teal"]),
                           ("BACKGROUND", (0, 1), (-1, 1), C["lteal"]),
                           ("BACKGROUND", (0, 2), (0, 5), C["lteal"]),
                           ("BACKGROUND", (0, 6), (-1, 6), C["teal"]),
                           ("GRID", (0, 1), (-1, -1), 0.4, C["linea"]),
                           ("BOX", (0, 0), (-1, -1), 1.2, colors.black),
                           ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                           ("ALIGN", (0, 1), (-1, -1), "CENTER"),
                           ("TOPPADDING", (0, 0), (-1, -1), 1.5),
                           ("BOTTOMPADDING", (0, 0), (-1, -1), 1.5)]))
    return t, anios, [c["medias"][a] for a in anios]


def notas(e: mo.EstudioGas, anios: list, medias: list) -> list:
    """Notas del resumen (como las de electricidad, para el gas)."""
    m = e.mercado or {}
    sesion = (dt.date.fromisoformat(m["sesion_omip"]).strftime("%d/%m/%Y")
              if m.get("sesion_omip") else "-")
    lista = [f"{_num(v)} €/MWh en {a}" for a, v in zip(anios, medias)]
    texto_m = (", ".join(lista[:-1]) + " y " + lista[-1]) if len(lista) > 1 else \
        (lista[0] if lista else "-")
    primera = (f"El precio de MIBGAS para el análisis de las ofertas indexadas se ha estimado con "
               f"las cotizaciones de OMIP del gas natural (PVB-ES) publicadas el {sesion} para el "
               f"periodo de contrato: el contrato mensual y, si no cotiza, el trimestral o el "
               f"anual. Resulta un precio de MIBGAS estimado (media de los meses que cubren las "
               f"ofertas) de {texto_m}.")
    if e.curva_manual:
        primera += " Algunos meses de la curva se han ajustado a mano."
    return [
        primera,
        "El coste recoge todos los conceptos de la factura de gas (energía, término fijo y "
        "término variable de los peajes y cargos, cuota GTS y tasa CNMC cuando se repercuten "
        "aparte, alquiler de equipos de medida e Impuesto sobre Hidrocarburos) salvo IVA.",
        "€/año y €/MWh: coste del primer año de cada oferta y del contrato actual. La variación, "
        "el ranking y la mejor oferta comparan ese primer año con el contrato actual en esos "
        "mismos meses.",
        "En gris, el periodo total de cada oferta: su coste medio anual durante toda su duración "
        "frente al contrato actual en esos mismos meses, la diferencia y el ranking por esa "
        "diferencia. Las ofertas con cabecera naranja duran más de 12 meses."]


def _resumen(e: mo.EstudioGas, res: dict, ref: str, ancho: float, n_cols: int,
             ancho_of: float, sufijo: str = "", mejora: dict = None) -> list:
    filas = filas_informe(res)
    act = {"nombre": nombre_actual(e), "total": res["actual"]["total"],
           "eur_mwh": res["actual"]["eur_mwh"]}
    h = _cabecera(e, ancho, "RESUMEN DEL ESTUDIO DE OFERTAS DE RENOVACIÓN · GAS NATURAL"
                  + sufijo, ref)
    for tipo, titulo in (("Fijo", "Estimación facturación ofertas a precio fijo (€/año)"),
                         ("Indexado", "Estimación facturación ofertas indexadas (€/año)")):
        de_tipo = [f for f in filas if f["tipo"] == tipo]
        if de_tipo:
            h += [ip._tabla_ofertas(titulo, de_tipo, act, n_cols, ancho_of, mejora),
                  Spacer(1, 3 * mm)]
    if not filas:
        h += [Paragraph("No hay ofertas calculadas.", _st("g_sin", 9, alin=0)), Spacer(1, 3 * mm)]
    cuadro, anios, medias = _cuadro_mercado(e, [r["objeto"] for r in res["ofertas"]])
    m = e.mercado or {}
    sesion = (dt.date.fromisoformat(m["sesion_omip"]).strftime("%d/%m/%Y")
              if m.get("sesion_omip") else "-")
    izq = [cuadro, Spacer(1, 1 * mm),
           Paragraph(f"Cotización OMIP (gas natural PVB-ES) del {sesion}",
                     _st("g_cot", 7, color=C["gris"], alin=0, cursiva=True))]
    der = [Paragraph("Notas:", _st("g_nt", 8.5, True, alin=0))]
    for n in notas(e, anios, medias):
        der += [Spacer(1, 1 * mm), Paragraph(escape(n), _st("g_nn", 7.5, alin=4, cursiva=True))]
    ancho_cuadro = 28 * mm + 22 * mm * len(anios) + 8 * mm
    bloque = Table([[izq, der]], colWidths=[ancho_cuadro, ancho - ancho_cuadro])
    bloque.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"),
                                ("LEFTPADDING", (0, 0), (-1, -1), 0)]))
    h.append(bloque)
    return h


def datos_grafica(e: mo.EstudioGas, ofertas: list = None) -> dict:
    """coste_mensual en el formato de informe_pdf.grafica_coste_mensual (las series con el
    nombre de la oferta y su duración, como en electricidad)."""
    cm = rs.coste_mensual(e, ofertas, nombre_informe)
    return {"meses": [(a, m) for a, m, _ in cm["meses"]], "series": cm["series"]}


def _condiciones(e: mo.EstudioGas, filas: list, ancho: float) -> Table:
    """Como la hoja de condiciones de electricidad: el contrato actual y cada oferta."""
    s_h = _st("g_ch", 7.5, True, colors.white)
    s_v = _st("g_cv", 7, alin=0)
    cab = ["Oferta", "Comercializadora", "Validez y duración", "Pago y garantías",
           "Volumen y coberturas", "Rescisión anticipada", "GdO y otros"]
    datos = [[Paragraph(x, s_h) for x in cab]]
    todas = ([(e.actual, None)] if e.actual is not None else []) + \
        [(f["objeto"], f) for f in filas]
    for o, f in todas:
        c = o.condiciones or {}
        juntar = lambda *xs: "<br/>".join(escape(str(x)) for x in xs if x)  # noqa: E731
        nombre = ("Contrato actual<br/>" + escape(o.comercializadora or "")) if f is None \
            else ip.cabecera_oferta(f)
        cob = ""
        if f is not None and o.modalidad_efectiva() == mo.INDEXADO:
            partes = [f"año {k}: {_num(x * 100, 0)} % a {_num(pc)} €/MWh"
                      for k, (x, pc) in enumerate(o.coberturas or [], 1) if x]
            cob = ("Coberturas " + "; ".join(partes)) if partes else ""
        datos.append([Paragraph(nombre, _st("g_cn", 7, True, alin=0)),
                      Paragraph(juntar(o.comercializadora), s_v),
                      Paragraph(juntar(o.validez or c.get("validez"),
                                       f"{o.duracion_meses} meses" if f else ""), s_v),
                      Paragraph(juntar(c.get("pago"), c.get("garantias")), s_v),
                      Paragraph(juntar(c.get("penalizaciones"), cob), s_v),
                      Paragraph(juntar(c.get("rescision")), s_v),
                      Paragraph(juntar(c.get("gdo"), c.get("notas")), s_v)])
    pesos = [0.13, 0.14, 0.15, 0.14, 0.15, 0.13, 0.16]
    t = Table(datos, colWidths=[ancho * p for p in pesos], repeatRows=1)
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), C["azul"]),
                           ("BACKGROUND", (0, 1), (0, -1), ip._transp(C["lteal"], 0.75)),
                           ("ROWBACKGROUNDS", (1, 1), (-1, -1),
                            [None, ip._transp(colors.HexColor("#DCE6F1"), 0.35)]),
                           ("GRID", (0, 0), (-1, -1), 0.4, C["linea"]),
                           ("VALIGN", (0, 0), (-1, -1), "TOP"),
                           ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                           ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5)]))
    return t


def pdf(e: mo.EstudioGas, res: dict, ref: str = "", tecnico: dict = None,
        grafica: list = None, ronda: int = None, mejora: dict = None) -> bytes:
    """Informe PDF sobre el papel de GE&PE, con el formato del de electricidad. grafica: ofertas
    (OfertaGas) de la gráfica de coste mensual (None: todas las calculadas; []: sin gráfica).
    ronda: informe de una ronda (va en los títulos); mejora: fila «Mejora frente a la ronda
    anterior» (resultados.mejora_ronda_anterior), como electricidad."""
    tecnico = tecnico or {}
    sufijo = f" · {ronda}ª RONDA" if ronda else ""
    filas = filas_informe(res)
    n_cols = max(1, sum(f["tipo"] == "Fijo" for f in filas),
                 sum(f["tipo"] == "Indexado" for f in filas))
    # el papel de logo pequeño (más sitio); si no está, el otro; si no hay ninguno, sin papel
    ruta = ip.papel("horizontal", 2) or ip.papel("horizontal", 1)
    # A4 apaisado si el resumen (tablas, cuadro de MIBGAS y notas) cabe en una hoja y las
    # columnas se leen bien; si no, A3, y todas las hojas del mismo tamaño (como electricidad)
    tam, ancho_of = ip._tam_informe(n_cols)
    from reportlab.lib.pagesizes import A3, landscape
    for candidato in dict.fromkeys([tam, landscape(A3)]):
        x, y, ancho, alto = ip._marco(candidato, ruta)
        util = ancho - ip.COL_ETIQ - ip.COL_MIN
        ancho_c = min(max(ip.COL_OF_MAX, 90 * mm / n_cols), util / n_cols)
        tam, ancho_of = candidato, ancho_c
        if ip._alto(_resumen(e, res, ref, ancho, n_cols, ancho_c, sufijo, mejora),
                    ancho) <= alto:
            break
    hoy = e.fecha or dt.date.today()
    if grafica is None:
        grafica = [f["objeto"] for f in filas]

    h = _cabecera(e, ancho, "RELACIÓN DE PUNTOS DE SUMINISTRO", ref)
    h += [_realizado(tecnico, hoy, min(ancho, 230 * mm)), Spacer(1, 4 * mm)]
    h += _relacion(e, ancho)
    h += [Spacer(1, 5 * mm), Paragraph("<b>Consumo de cada mes de la cartera (kWh)</b>",
                                       _st("g_gc", 9, alin=0)),
          _grafica_consumo(e, ancho, 62 * mm), PageBreak()]
    h += _resumen(e, res, ref, ancho, n_cols, ancho_of, sufijo, mejora)
    if filas and grafica:
        h += [PageBreak()] + _cabecera(e, ancho, "EVOLUCIÓN DEL COSTE MENSUAL" + sufijo, ref)
        h += [Paragraph("Coste mensual sin IVA de todos los suministros (energía, peajes y "
                        "cargos, cuota GTS y tasa CNMC, alquiler e Impuesto sobre "
                        "Hidrocarburos). Cada oferta llega hasta donde dura; el contrato actual "
                        "se proyecta con sus precios.",
                        _st("g_nota_graf", 7.5, color=C["gris"], alin=0, cursiva=True)),
              Spacer(1, 2 * mm),
              ip.grafica_coste_mensual(datos_grafica(e, grafica), ancho,
                                       min(alto - 40 * mm, ancho * 0.45))]
    h += [PageBreak()] + _cabecera(e, ancho, "CONDICIONES DE LAS OFERTAS" + sufijo, ref)
    h += [_condiciones(e, filas, ancho)]

    paginas = []

    def _pie(canvas, doc):
        paginas.append(ruta)
        canvas.saveState()
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(C["gris"])
        if ruta is None:
            canvas.drawString(ip.MARGEN, 6 * mm, " · ".join(
                x for x in ("GE&PE Ingeniería · Estudio de ofertas de gas natural", e.cliente,
                            f"{hoy:%d/%m/%Y}") if x))
        canvas.drawRightString(tam[0] - ip.MARGEN, 6 * mm, f"Página {doc.page}")
        canvas.restoreState()

    salida = io.BytesIO()
    doc = BaseDocTemplate(salida, pagesize=tam, title="Estudio de ofertas de gas natural",
                          author=tecnico.get("nombre") or "GE&PE",
                          pageTemplates=[PageTemplate(id="g", pagesize=tam, onPage=_pie, frames=[
                              Frame(x, y, ancho, alto, leftPadding=0, rightPadding=0,
                                    topPadding=0, bottomPadding=0)])])
    doc.build(h)
    return ip._poner_papel(salida.getvalue(), paginas)


# =================================================================== Excel
GRANATE, BEIS = "970000", "F5F0EB"
_FINA = Side(style="thin", color="BFBFBF")
BORDE = Border(left=_FINA, right=_FINA, top=_FINA, bottom=_FINA)
EUR, EUR2, PCT, KWH = "#,##0", "#,##0.00", "0.00%", "#,##0"


def _hoja(wb, nombre: str, titulo: str, e: mo.EstudioGas, ref: str):
    ws = wb.create_sheet(re.sub(r"[\[\]\*\?/\\:]", "-", nombre)[:31])
    ws["A1"] = titulo
    ws["A1"].font = Font(name="Arial", bold=True, size=13, color=GRANATE)
    ws["A2"] = " · ".join(x for x in (e.cliente, f"Ref. {ref}" if ref else "",
                                       f"Inicio {e.fecha_inicio:%d/%m/%Y}") if x)
    ws["A2"].font = Font(name="Arial", size=9, color="7F7F7F")
    return ws


def _tabla(ws, fila: int, cabecera: list, filas: list, formatos: dict = None,
           anchos: dict = None) -> int:
    """Escribe una tabla con cabecera granate desde `fila`. Devuelve la fila siguiente."""
    formatos = formatos or {}
    for j, c in enumerate(cabecera, 1):
        celda = ws.cell(fila, j, c)
        celda.font = Font(name="Arial", bold=True, color="FFFFFF", size=9)
        celda.fill = PatternFill("solid", fgColor=GRANATE)
        celda.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        celda.border = BORDE
    ws.row_dimensions[fila].height = 30
    for i, f in enumerate(filas, fila + 1):
        for j, v in enumerate(f, 1):
            celda = ws.cell(i, j, v)
            celda.font = Font(name="Arial", size=9)
            celda.border = BORDE
            fmt = formatos.get(cabecera[j - 1])
            if fmt and isinstance(v, (int, float)):
                celda.number_format = fmt
    for j, c in enumerate(cabecera, 1):
        ancho = (anchos or {}).get(c) or max(12, min(40, len(str(c)) + 2))
        letra = get_column_letter(j)
        ws.column_dimensions[letra].width = max(ws.column_dimensions[letra].width or 0, ancho)
    return fila + len(filas) + 2


def _precio_filas(p: motor.Precio, n: int) -> list:
    if p is None:
        return [None] * (13 + 2 * (n - 1))
    anios = []
    for k in range(2, n + 1):
        anios += [(list(p.precio_fijo_anios or []) + [None] * k)[k - 2],
                  (list(p.spread_anios or []) + [None] * k)[k - 2]]
    return [p.tipo, p.unidad, p.precio_fijo or None, p.coef_mibgas or None, p.spread or None] \
        + anios + [p.descuento or None, p.multiplicador, p.modo_tv, p.tv_ofertado or None,
                   p.otros_var or None, p.tf_modo, p.tf_ofertado or None, p.fee_mes or None,
                   "Sí" if p.gts_cnmc_aparte else "No"]


def _precio_cab(n: int) -> list:
    anios = []
    for k in range(2, n + 1):
        anios += [f"Fijo año {k}", f"Spread año {k}"]
    return ["Tipo", "Unidad", "Fijo año 1", "Coef. MIBGAS", "Spread año 1"] + anios + [
        "Descuento", "Multiplicador", "Término variable", "TV ofertado", "Otros variables",
        "Término fijo", "TF ofertado (€/año)", "Fee (€/mes)", "GTS y CNMC aparte"]


def _grafica_excel(ws, n_meses: int, n_series: int) -> None:
    """Gráfica de líneas del coste mensual (la del PDF) junto a la tabla de la hoja."""
    from openpyxl.chart import LineChart, Reference
    if not n_meses or not n_series:
        return
    g = LineChart()
    g.title = "Evolución del coste mensual (€, sin IVA)"
    g.height, g.width = 9, 22
    g.y_axis.number_format = "#,##0"
    datos = Reference(ws, min_col=2, max_col=1 + n_series, min_row=4, max_row=4 + n_meses)
    g.add_data(datos, titles_from_data=True)
    g.set_categories(Reference(ws, min_col=1, min_row=5, max_row=4 + n_meses))
    if g.series:
        g.series[0].graphicalProperties.line.solidFill = GRANATE      # contrato actual
        g.series[0].graphicalProperties.line.dashStyle = "dash"
    ws.add_chart(g, f"{get_column_letter(n_series + 3)}4")


def excel(e: mo.EstudioGas, res: dict, ref: str = "", tecnico: dict = None,
          grafica: list = None, ronda: int = None, mejora: dict = None) -> bytes:
    """grafica: ofertas (OfertaGas) de la gráfica de coste mensual (None: todas). ronda y
    mejora: como en pdf()."""
    from analisis_ofertas.informe_excel import _nombre_hoja
    tecnico = tecnico or {}
    filas = rs.comparativa(res)
    nombre_de = {fi["clave"]: cabecera(fi) for fi in filas_informe(res)}   # como electricidad
    wb = Workbook()
    wb.remove(wb.active)
    mo.aplicar_actual(e)

    # ---- Resumen
    ws = _hoja(wb, "Resumen", "Estudio de ofertas de renovación · Gas natural"
               + (f" · {ronda}ª ronda" if ronda else ""), e, ref)
    ws["A3"] = (f"Realizado por {tecnico.get('nombre') or '-'}"
                + (f" ({tecnico['email']})" if tecnico.get("email") else "")
                + f" el {(e.fecha or dt.date.today()):%d/%m/%Y}. Importes sin IVA.")
    ws["A3"].font = Font(name="Arial", size=9)
    act = res["actual"]
    sig = _tabla(ws, 5, ["Contrato actual", "Coste año 1 (€)", "€/MWh", "Consumo (kWh)"],
                 [[" · ".join(x for x in ("Contrato actual", nombre_actual(e)) if x),
                   act["total"], act["eur_mwh"], res["consumo_total"]]],
                 {"Coste año 1 (€)": EUR, "€/MWh": EUR2, "Consumo (kWh)": KWH},
                 {"Contrato actual": 34})
    cab = ["Oferta", "Tipo", "Ronda", "Meses", "Inicio", "Suministros ofertados", "Año 1 (€)",
           "€/MWh", "Actual año 1 (€)", "Variación (€)", "Variación (%)", "Ranking año 1",
           "Media anual del periodo (€)", "Actual en el periodo (€/año)",
           "Diferencia periodo (%)", "Ranking periodo"]
    datos = [[nombre_de[f["n"]], f["tipo"], f["ronda"], f["duracion"], f["inicio"],
              f["puntos_ofertados"], f["anio1"], f["eur_mwh"], f["actual_anio1"], f["variacion"],
              f["variacion_pct"], f["ranking_anio1"], f["media_periodo"], f["actual_periodo"],
              f["diferencia_periodo_pct"], f["ranking_periodo"]] for f in filas]
    if mejora is not None:                       # como la fila del PDF
        cab = cab + ["Mejora frente a la ronda anterior (año 1)"]
        datos = [d + [ip.texto_mejora(mejora.get(f["n"]))] for d, f in zip(datos, filas)]
    sig = _tabla(ws, sig, cab, datos, {
        "Año 1 (€)": EUR, "€/MWh": EUR2, "Actual año 1 (€)": EUR, "Variación (€)": EUR,
        "Variación (%)": PCT, "Media anual del periodo (€)": EUR,
        "Actual en el periodo (€/año)": EUR, "Diferencia periodo (%)": PCT}, {"Oferta": 46})
    for celda in ws["E"]:
        if isinstance(celda.value, dt.date):
            celda.number_format = "DD/MM/YYYY"
    mejores = rs.mejores(filas)
    _tabla(ws, sig, ["Mejor oferta", "Oferta", "Variación año 1 (%)"],
           [[t, nombre_de[m["n"]] if m else "-", m["variacion_pct"] if m else None]
            for t, m in mejores.items()], {"Variación año 1 (%)": PCT})
    if ip.LOGO.exists():
        logo = XlImage(str(ip.LOGO))
        logo.width, logo.height = 128, 64
        ws.add_image(logo, "N1")

    # ---- Suministros
    ws = _hoja(wb, "Suministros", "Suministros y consumo (kWh)", e, ref)
    cab = ["Suministro", "CUPS", "Tarifa", "Telemedida", "Qd (kWh/día)", "Impuesto (IEH)",
           "% con ese tipo", "Alquiler (€/mes)"] + [m.capitalize() for m in MESES] + ["Total"]
    _tabla(ws, 4, cab, [[s.nombre, s.cups, s.tarifa, "Sí" if s.telemedida else "No",
                         s.qd or None, s.uso_ieh,
                         None if s.pct_ieh is None else s.pct_ieh, s.alquiler_mes or None]
                        + s.perfil() + [sum(s.perfil())] for s in e.suministros],
           {**{m.capitalize(): KWH for m in MESES}, "Total": KWH, "% con ese tipo": PCT,
            "Qd (kWh/día)": KWH, "Alquiler (€/mes)": EUR2}, {"Suministro": 26, "CUPS": 24})

    del_informe = [r["objeto"] for r in res["ofertas"]]            # las elegidas
    n = max([1] + [motor.n_ventanas(int(o.duracion_meses or 12)) for o in del_informe])
    # ---- Contrato actual (la ficha, como una oferta, y el precio de cada suministro)
    ws = _hoja(wb, "Contrato actual", "Contrato actual", e, ref)
    a = e.actual or mo.contrato_actual_nuevo()
    comun = a.comun()
    sig = _tabla(ws, 4, ["Comercializadora", "Producto", "Modalidad", "Unidad", "Descuento",
                         "Multiplicador", "Término variable", "Término fijo", "GTS y CNMC aparte"],
                 [[a.comercializadora, a.producto, a.modalidad_efectiva(), comun["unidad"],
                   comun["descuento"] or None, comun["multiplicador"], comun["tv_modo"],
                   comun["tf_modo"], "Sí" if comun["gts_cnmc_aparte"] else "No"]],
                 anchos={"Comercializadora": 30})
    _tabla(ws, sig, ["Suministro", "Tarifa"] + _precio_cab(n),
           [[s.nombre, s.tarifa] + _precio_filas(s.contrato_actual, n) for s in e.suministros],
           anchos={"Suministro": 26})

    # ---- Precios de las ofertas
    ws = _hoja(wb, "Precios ofertas", "Precios de las ofertas (por tarifa y por suministro)",
               e, ref)
    datos = []
    for o in del_informe:
        indice = o.indice if o.modalidad_efectiva() == mo.INDEXADO else ""
        for t, p in sorted(o.precios.items()):
            datos.append([o.nombre, o.comercializadora, o.duracion_meses, o.ronda, indice,
                          f"Tarifa {t}"] + _precio_filas(p, n))
        for s_, p in sorted(o.precios_punto.items()):
            datos.append([o.nombre, o.comercializadora, o.duracion_meses, o.ronda, indice, s_]
                         + _precio_filas(p, n))
    _tabla(ws, 4, ["Oferta", "Comercializadora", "Meses", "Ronda", "Índice", "Para"]
           + _precio_cab(n), datos, anchos={"Oferta": 30, "Comercializadora": 24, "Para": 22})

    # ---- Coste por suministro (año 1)
    ws = _hoja(wb, "Coste por suministro", "Coste del primer año por suministro (€)", e, ref)
    cab = ["Suministro", "Consumo (kWh)", "Contrato actual (€)"] + [nombre_de[f["n"]] for f in filas]
    _tabla(ws, 4, cab, [[c["suministro"], c["consumo"], c["actual"]]
                        + [c["ofertas"][f["n"]]["total"] for f in filas]
                        for c in rs.coste_suministros(res)],
           {c: EUR for c in cab[1:]}, {"Suministro": 26})

    # ---- una hoja por oferta, con su nombre (como electricidad)
    usados = {w.title.lower() for w in wb.worksheets} | {"coste mensual", "parámetros"}
    for f, r in zip(filas, res["ofertas"]):
        o = f["objeto"]
        ws = _hoja(wb, _nombre_hoja(nombre_informe(o).replace(" · ", " "), usados),
                   nombre_de[f["n"]], e, ref)
        cab = ["Suministro", "Ofertado", "Consumo (kWh)"] + [t for _, t in rs.CONCEPTOS] + \
            ["Total año 1 (€)", "€/MWh"]
        datos = []
        for nombre, p in r["puntos"].items():
            datos.append([nombre, "Sí" if p["ofertado"] else "No (contrato actual)",
                          p["consumo"]] + [p[c] for c, _ in rs.CONCEPTOS]
                         + [p["total"], p["total"] / p["consumo"] * 1000 if p["consumo"] else None])
        sig = _tabla(ws, 4, cab, datos, {**{t: EUR2 for _, t in rs.CONCEPTOS},
                                         "Total año 1 (€)": EUR, "Consumo (kWh)": KWH,
                                         "€/MWh": EUR2}, {"Suministro": 26, "Ofertado": 20})
        cab = ["Año de contrato", "Meses", "Oferta (€)", "Contrato actual (€)", "Diferencia (€)"]
        datos = []
        for y, (v, a) in enumerate(zip(r["costes_periodo"], r["actual_periodo"]), 1):
            meses = min(12, r["duracion_meses"] - 12 * (y - 1))
            datos.append([y, meses, v, a, v - a])
        datos.append(["Total", r["duracion_meses"], r["total_periodo"],
                      r["actual_total_periodo"], r["total_periodo"] - r["actual_total_periodo"]])
        _tabla(ws, sig, cab, datos, {c: EUR for c in cab[2:]})
        ws.cell(sig + len(datos) + 2, 1,
                f"Gestor: {o.gestor or '-'} {o.email_gestor or ''} · Validez: {o.validez or '-'}"
                ).font = Font(name="Arial", size=9)

    # ---- Coste mensual
    ws = _hoja(wb, "Coste mensual", "Coste mensual de la cartera (€, sin IVA)", e, ref)
    cm = rs.coste_mensual(e, grafica, nombre_informe)
    cab = ["Mes"] + [s["nombre"] for s in cm["series"]]
    _tabla(ws, 4, cab, [[f"{MESES[m - 1]}-{a % 100:02d}"] + [s["valores"][i] for s in cm["series"]]
                        for i, (a, m, _) in enumerate(cm["meses"])],
           {c: EUR for c in cab[1:]})
    _grafica_excel(ws, len(cm["meses"]), len(cm["series"]))

    # ---- Parámetros utilizados
    ws = _hoja(wb, "Parámetros", "Parámetros utilizados (congelados con el análisis)", e, ref)
    sig = 4
    for nombre, df in parametros.tablas(e.regulados, e.mercado, e.curva()).items():
        ws.cell(sig, 1, nombre).font = Font(name="Arial", bold=True, size=10, color=GRANATE)
        sig = _tabla(ws, sig + 1, list(df.columns),
                     [[None if v != v else v for v in fila] for fila in df.itertuples(index=False)])
    for hoja in wb.worksheets:
        hoja.sheet_view.showGridLines = False
        hoja.page_setup.orientation = "landscape"
        hoja.page_setup.fitToWidth = 1
        hoja.sheet_properties.pageSetUpPr.fitToPage = True
    salida = io.BytesIO()
    wb.save(salida)
    return salida.getvalue()
