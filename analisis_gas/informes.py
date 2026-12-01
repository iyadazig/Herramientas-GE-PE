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
    excel(...)                   Excel de cálculo con fórmulas vivas, con el formato del de
                                 electricidad: analisis_gas/informe_excel.py.
Importes sin IVA. res = modelo.calcular(e).
"""

import datetime as dt
import io
from xml.sax.saxutils import escape

from reportlab.graphics.charts.barcharts import VerticalBarChart
from reportlab.graphics.shapes import Drawing
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.platypus import (BaseDocTemplate, Frame, PageBreak, PageTemplate, Paragraph,
                                Spacer, Table, TableStyle)

from analisis_gas import modelo as mo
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
def excel(e: mo.EstudioGas, res: dict, ref: str = "", tecnico: dict = None,
          grafica: list = None, ronda: int = None, mejora: dict = None) -> bytes:
    """Excel de cálculo con fórmulas vivas y el formato del de electricidad
    (analisis_gas.informe_excel)."""
    from analisis_gas import informe_excel
    return informe_excel.excel(e, res, ref, tecnico, grafica, ronda, mejora)
