# -*- coding: utf-8 -*-
"""
INFORMES DEL ANÁLISIS DE OFERTAS DE GAS (sin Streamlit)
=======================================================
    pdf(e, res, ref, tecnico)    informe para el cliente sobre el papel de GE&PE (A4 apaisado),
                                 con las mismas piezas que el de electricidad (informe_pdf):
        1. Relación de puntos de suministro (con quién hace el estudio) y consumo mensual.
        2. Resumen del estudio de ofertas: precio fijo e indexado frente al contrato actual
           (primer año y periodo total, variación y ranking) y notas.
        3. Evolución del coste mensual (contrato actual y ofertas, sin IVA).
        4. Coste del primer año por suministro y condiciones de las ofertas.
    excel(e, res, ref, tecnico)  Excel de resultados en valores: Resumen, Suministros, Contrato
                                 actual, Precios de las ofertas, Coste por suministro, una hoja
                                 por oferta (suministro × concepto, año 1, y coste por año de
                                 contrato), Coste mensual y Parámetros utilizados.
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
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import mm
from reportlab.platypus import (BaseDocTemplate, Frame, PageBreak, PageTemplate, Paragraph,
                                Spacer, Table, TableStyle)

from analisis_gas import modelo as mo
from analisis_gas import motor
from analisis_gas import parametros
from analisis_gas import resultados as rs
from analisis_ofertas import informe_pdf as ip

MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
C = ip.C
_st, _eur, _num, _pct = ip._st, ip._eur, ip._num, ip._pct


def _nombre(f: dict) -> str:
    return f"{f['oferta']} · {f['duracion']} meses" + (f" · {f['ronda']}ª ronda"
                                                       if f["ronda"] > 1 else "")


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


FILAS_RESUMEN = [("Comercializadora", lambda f: f["comercializadora"]),
                 ("Duración", lambda f: f"{f['duracion']} meses"),
                 ("Inicio", lambda f: f"{f['inicio']:%d/%m/%Y}"),
                 ("Suministros ofertados", lambda f: str(f["puntos_ofertados"])),
                 ("Coste año 1 (€)", lambda f: _eur(f["anio1"])),
                 ("Precio medio año 1 (€/MWh)", lambda f: _num(f["eur_mwh"])),
                 ("Contrato actual año 1 (€)", lambda f: _eur(f["actual_anio1"])),
                 ("Variación año 1 (€)", lambda f: _eur(f["variacion"])),
                 ("Variación año 1 (%)", lambda f: _pct(f["variacion_pct"])),
                 ("Ranking año 1", lambda f: str(f["ranking_anio1"])),
                 ("Media anual del periodo (€)", lambda f: _eur(f["media_periodo"])),
                 ("Contrato actual en el periodo (€/año)", lambda f: _eur(f["actual_periodo"])),
                 ("Diferencia en el periodo (%)", lambda f: _pct(f["diferencia_periodo_pct"])),
                 ("Ranking periodo", lambda f: str(f["ranking_periodo"]))]


def _tabla_tipo(titulo: str, filas: list, ancho: float) -> list:
    if not filas:
        return []
    n = len(filas)
    ancho_etq = 52 * mm
    ancho_col = min(42 * mm, (ancho - ancho_etq) / n)
    cab = [Paragraph(f"<b>{escape(titulo)}</b>", _st("g_tt", 8, True, colors.white, 0))] + \
        [Paragraph(escape(_nombre(f)), _st(f"g_to{i}", 7.5, True, colors.white))
         for i, f in enumerate(filas)]
    datos = [cab] + [[Paragraph(etq, _st("g_te", 7.5, alin=0))] + [fn(f) for f in filas]
                     for etq, fn in FILAS_RESUMEN]
    t = Table(datos, colWidths=[ancho_etq] + [ancho_col] * n, hAlign="LEFT")
    _estilo_tabla(t, primera_col=True)
    estilo = [("FONTSIZE", (1, 1), (-1, -1), 7.5), ("ALIGN", (1, 1), (-1, -1), "CENTER")]
    for j, f in enumerate(filas, 1):
        color = C["verde"] if f["variacion"] < 0 else colors.HexColor("#FFC7CE")
        estilo += [("BACKGROUND", (j, 8), (j, 9), color)]
        if f["ranking_anio1"] == 1:
            estilo += [("BACKGROUND", (j, 0), (j, 0), C["minh"])]
    t.setStyle(TableStyle(estilo))
    return [t, Spacer(1, 4 * mm)]


def _tabla_conjunta(fijas: list, indexadas: list, ancho: float) -> list:
    """Fijas e indexadas en una sola tabla (cabe en una hoja), con una fila que las separa."""
    filas = fijas + indexadas
    n = len(filas)
    ancho_etq = 52 * mm
    ancho_col = min(40 * mm, (ancho - ancho_etq) / n)
    grupos = [""] + ["PRECIO FIJO"] * len(fijas) + ["PRECIO INDEXADO (MIBGAS)"] * len(indexadas)
    cab = [Paragraph("", _st("g_tc0", 7.5))] +         [Paragraph(escape(_nombre(f)), _st(f"g_tc{i}", 7.5, True, colors.white))
         for i, f in enumerate(filas, 1)]
    datos = [[Paragraph(g, _st("g_tg", 7.5, True, colors.white)) for g in grupos], cab] +         [[Paragraph(etq, _st("g_te", 7.5, alin=0))] + [fn(f) for f in filas]
         for etq, fn in FILAS_RESUMEN]
    t = Table(datos, colWidths=[ancho_etq] + [ancho_col] * n, hAlign="LEFT")
    _estilo_tabla(t, cabecera_filas=2, primera_col=True)
    estilo = [("FONTSIZE", (1, 2), (-1, -1), 7.5), ("ALIGN", (1, 2), (-1, -1), "CENTER"),
              ("BACKGROUND", (0, 0), (0, 1), colors.white),
              ("GRID", (0, 0), (0, 1), 0, colors.white)]
    if fijas:
        estilo += [("SPAN", (1, 0), (len(fijas), 0)),
                   ("BACKGROUND", (1, 0), (len(fijas), 0), C["navy"])]
    if indexadas:
        estilo += [("SPAN", (len(fijas) + 1, 0), (n, 0)),
                   ("BACKGROUND", (len(fijas) + 1, 0), (n, 0), C["azul"])]
    for j, f in enumerate(filas, 1):
        color = C["verde"] if f["variacion"] < 0 else colors.HexColor("#FFC7CE")
        estilo += [("BACKGROUND", (j, 9), (j, 10), color)]
        if f["ranking_anio1"] == 1:
            estilo += [("BACKGROUND", (j, 1), (j, 1), C["minh"])]
    t.setStyle(TableStyle(estilo))
    return [t, Spacer(1, 4 * mm)]


def _notas(e: mo.EstudioGas) -> Paragraph:
    m = e.mercado or {}
    sesion = (f"sesión de OMIP del {dt.date.fromisoformat(m['sesion_omip']):%d/%m/%Y}"
              if m.get("sesion_omip") else "curva de mercado introducida a mano")
    texto = ("Importes sin IVA, con peajes, cargos, cuota GTS y tasa CNMC (cuando se repercuten "
             "aparte), alquiler de equipos e Impuesto sobre Hidrocarburos. <b>Año 1</b>: los 12 "
             "primeros meses de cada oferta frente al contrato actual en esos mismos días. "
             "<b>Periodo</b>: media anual en su duración frente al contrato actual en los mismos "
             f"meses. Indexadas valoradas con la curva de MIBGAS ({sesion}; fuente: OMIP - "
             "www.omip.pt); el resultado real dependerá del mercado. Ranking por separado de "
             "fijas e indexadas.")
    if e.curva_manual:
        texto += " Algunos meses de la curva se han cambiado a mano."
    return Paragraph(texto, _st("g_notas", 7.5, color=C["gris"], alin=0, cursiva=True))


def _coste_suministros(res: dict, filas: list, ancho: float) -> list:
    ofertas = [(f["n"], _nombre(f)) for f in filas]
    cab = ["Suministro", "Consumo (kWh)", "Actual (€)"] + [n for _, n in ofertas]
    datos = [[Paragraph(escape(c), _st(f"g_cs{i}", 7, True, colors.white))
              for i, c in enumerate(cab)]]
    nota = False
    for fila in rs.coste_suministros(res):
        celdas = [Paragraph(escape(fila["suministro"]), _st("g_cs_s", 7.5, alin=0)),
                  _eur(fila["consumo"]), _eur(fila["actual"])]
        for n, _ in ofertas:
            v = fila["ofertas"][n]
            celdas.append(_eur(v["total"]) + ("" if v["ofertado"] else " *"))
            nota = nota or not v["ofertado"]
        datos.append(celdas)
    ancho_s = 48 * mm
    resto = (ancho - ancho_s) / (len(cab) - 1)
    t = Table(datos, colWidths=[ancho_s] + [resto] * (len(cab) - 1), repeatRows=1)
    _estilo_tabla(t)
    t.setStyle(TableStyle([("FONTSIZE", (1, 1), (-1, -1), 7.5),
                           ("ALIGN", (1, 1), (-1, -1), "RIGHT")]))
    flujo = [t]
    if nota:
        flujo += [Spacer(1, 2 * mm),
                  Paragraph("* La oferta no incluye ese suministro: se valora con el contrato "
                            "actual en esas fechas.", _st("g_csn", 7, color=C["gris"], alin=0))]
    return flujo


def datos_grafica(e: mo.EstudioGas, ofertas: list = None) -> dict:
    """coste_mensual en el formato de informe_pdf.grafica_coste_mensual."""
    cm = rs.coste_mensual(e, ofertas)
    return {"meses": [(a, m) for a, m, _ in cm["meses"]], "series": cm["series"]}


CONDICIONES = [("validez", "Validez"), ("pago", "Pago"), ("garantias", "Garantías"),
               ("penalizaciones", "Volumen / penalizaciones"), ("rescision", "Rescisión"),
               ("gdo", "GdO"), ("notas", "Notas")]


def _condiciones(e: mo.EstudioGas, filas: list, ancho: float) -> list:
    cab = ["Oferta", "Gestor"] + [t for _, t in CONDICIONES]
    datos = [[Paragraph(c, _st(f"g_cd{i}", 7, True, colors.white)) for i, c in enumerate(cab)]]
    for f in filas:
        o = f["objeto"]
        cond = dict(o.condiciones or {}, validez=o.validez or (o.condiciones or {}).get("validez"))
        gestor = " · ".join(x for x in (o.gestor, o.email_gestor) if x)
        datos.append([Paragraph(escape(_nombre(f)), _st("g_cd_o", 7, alin=0)),
                      Paragraph(escape(gestor or "-"), _st("g_cd_g", 7, alin=0))]
                     + [Paragraph(escape(str(cond.get(k) or "-")), _st("g_cd_v", 7, alin=0))
                        for k, _ in CONDICIONES])
    pesos = [0.16, 0.14] + [0.7 / len(CONDICIONES)] * len(CONDICIONES)
    t = Table(datos, colWidths=[ancho * p for p in pesos], repeatRows=1)
    return [_estilo_tabla(t)]


def pdf(e: mo.EstudioGas, res: dict, ref: str = "", tecnico: dict = None,
        grafica: list = None) -> bytes:
    """Informe PDF (A4 apaisado sobre el papel de GE&PE). grafica: ofertas (OfertaGas) de la
    gráfica de coste mensual (None: todas las calculadas)."""
    tecnico = tecnico or {}
    tam = landscape(A4)
    # el papel de logo pequeño (más sitio); si no está, el otro; si no hay ninguno, sin papel
    ruta = ip.papel("horizontal", 2) or ip.papel("horizontal", 1)
    x, y, ancho, alto = ip._marco(tam, ruta)
    hoy = e.fecha or dt.date.today()
    filas = rs.comparativa(res)
    fijas = [f for f in filas if f["tipo"] == "Fija"]
    indexadas = [f for f in filas if f["tipo"] == "Indexada"]

    h = _cabecera(e, ancho, "RELACIÓN DE PUNTOS DE SUMINISTRO", ref)
    h += [_realizado(tecnico, hoy, min(ancho, 230 * mm)), Spacer(1, 4 * mm)]
    h += _relacion(e, ancho)
    h += [Spacer(1, 5 * mm), Paragraph("<b>Consumo de cada mes de la cartera (kWh)</b>",
                                       _st("g_gc", 9, alin=0)),
          _grafica_consumo(e, ancho, 62 * mm), PageBreak()]
    h += _cabecera(e, ancho, "RESUMEN DEL ESTUDIO DE OFERTAS DE RENOVACIÓN · GAS NATURAL", ref)
    act = res["actual"]
    h += [Paragraph(f"Contrato actual: <b>{_eur(act['total'])} €</b> el primer año "
                    f"({_num(act['eur_mwh'])} €/MWh, {_eur(res['consumo_total'])} kWh).",
                    _st("g_act", 9, alin=0)), Spacer(1, 3 * mm)]
    if 0 < len(filas) <= 7:
        h += _tabla_conjunta(fijas, indexadas, ancho)
    else:
        h += _tabla_tipo("PRECIO FIJO", fijas, ancho)
        h += _tabla_tipo("PRECIO INDEXADO (MIBGAS)", indexadas, ancho)
    if not filas:
        h += [Paragraph("No hay ofertas calculadas.", _st("g_sin", 9, alin=0))]
    h += [_notas(e), PageBreak()]
    if filas:
        h += _cabecera(e, ancho, "EVOLUCIÓN DEL COSTE MENSUAL", ref)
        h += [Paragraph("Coste mensual sin IVA de todos los suministros. Cada oferta llega hasta "
                        "donde dura; el contrato actual se proyecta con sus precios.",
                        _st("g_nota_graf", 7.5, color=C["gris"], alin=0, cursiva=True)),
              Spacer(1, 2 * mm),
              ip.grafica_coste_mensual(datos_grafica(e, grafica), ancho,
                                       min(alto - 40 * mm, ancho * 0.45)), PageBreak()]
        # coste por suministro y condiciones en la misma hoja (si caben)
        h += _cabecera(e, ancho, "COSTE DEL PRIMER AÑO POR SUMINISTRO", ref)
        h += _coste_suministros(res, filas, ancho) + [Spacer(1, 6 * mm)]
        h += _cabecera(e, ancho, "CONDICIONES DE LAS OFERTAS", ref)[2:]
        h += _condiciones(e, filas, ancho)
    else:
        h = h[:-1]                         # sin el último salto de página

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


def excel(e: mo.EstudioGas, res: dict, ref: str = "", tecnico: dict = None) -> bytes:
    tecnico = tecnico or {}
    filas = rs.comparativa(res)
    wb = Workbook()
    wb.remove(wb.active)

    # ---- Resumen
    ws = _hoja(wb, "Resumen", "Estudio de ofertas de renovación · Gas natural", e, ref)
    ws["A3"] = (f"Realizado por {tecnico.get('nombre') or '-'}"
                + (f" ({tecnico['email']})" if tecnico.get("email") else "")
                + f" el {(e.fecha or dt.date.today()):%d/%m/%Y}. Importes sin IVA.")
    ws["A3"].font = Font(name="Arial", size=9)
    act = res["actual"]
    sig = _tabla(ws, 5, ["Contrato actual", "Coste año 1 (€)", "€/MWh", "Consumo (kWh)"],
                 [["Contrato actual", act["total"], act["eur_mwh"], res["consumo_total"]]],
                 {"Coste año 1 (€)": EUR, "€/MWh": EUR2, "Consumo (kWh)": KWH},
                 {"Contrato actual": 34})
    cab = ["Oferta", "Tipo", "Ronda", "Meses", "Inicio", "Suministros ofertados", "Año 1 (€)",
           "€/MWh", "Actual año 1 (€)", "Variación (€)", "Variación (%)", "Ranking año 1",
           "Media anual del periodo (€)", "Actual en el periodo (€/año)",
           "Diferencia periodo (%)", "Ranking periodo"]
    datos = [[f["oferta"], f["tipo"], f["ronda"], f["duracion"], f["inicio"],
              f["puntos_ofertados"], f["anio1"], f["eur_mwh"], f["actual_anio1"], f["variacion"],
              f["variacion_pct"], f["ranking_anio1"], f["media_periodo"], f["actual_periodo"],
              f["diferencia_periodo_pct"], f["ranking_periodo"]] for f in filas]
    sig = _tabla(ws, sig, cab, datos, {
        "Año 1 (€)": EUR, "€/MWh": EUR2, "Actual año 1 (€)": EUR, "Variación (€)": EUR,
        "Variación (%)": PCT, "Media anual del periodo (€)": EUR,
        "Actual en el periodo (€/año)": EUR, "Diferencia periodo (%)": PCT}, {"Oferta": 34})
    for celda in ws["E"]:
        if isinstance(celda.value, dt.date):
            celda.number_format = "DD/MM/YYYY"
    mejores = rs.mejores(filas)
    _tabla(ws, sig, ["Mejor oferta", "Oferta", "Variación año 1 (%)"],
           [[t, m["oferta"] if m else "-", m["variacion_pct"] if m else None]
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

    n = max([1] + [motor.n_ventanas(int(o.duracion_meses or 12)) for o in e.ofertas])
    # ---- Contrato actual
    ws = _hoja(wb, "Contrato actual", "Contrato actual (precios)", e, ref)
    _tabla(ws, 4, ["Suministro"] + _precio_cab(n),
           [[s.nombre] + _precio_filas(s.contrato_actual, n) for s in e.suministros],
           anchos={"Suministro": 26})

    # ---- Precios de las ofertas
    ws = _hoja(wb, "Precios ofertas", "Precios de las ofertas (por tarifa y por suministro)",
               e, ref)
    datos = []
    for o in e.ofertas:
        for t, p in sorted(o.precios.items()):
            datos.append([o.nombre, o.duracion_meses, o.ronda, o.indice, f"Tarifa {t}"]
                         + _precio_filas(p, n))
        for s, p in sorted(o.precios_punto.items()):
            datos.append([o.nombre, o.duracion_meses, o.ronda, o.indice, s] + _precio_filas(p, n))
    _tabla(ws, 4, ["Oferta", "Meses", "Ronda", "Índice", "Para"] + _precio_cab(n), datos,
           anchos={"Oferta": 30, "Para": 22})

    # ---- Coste por suministro (año 1)
    ws = _hoja(wb, "Coste por suministro", "Coste del primer año por suministro (€)", e, ref)
    cab = ["Suministro", "Consumo (kWh)", "Contrato actual (€)"] + [_nombre(f) for f in filas]
    _tabla(ws, 4, cab, [[c["suministro"], c["consumo"], c["actual"]]
                        + [c["ofertas"][f["n"]]["total"] for f in filas]
                        for c in rs.coste_suministros(res)],
           {c: EUR for c in cab[1:]}, {"Suministro": 26})

    # ---- una hoja por oferta
    for k, (f, r) in enumerate(zip(filas, res["ofertas"]), 1):
        o = f["objeto"]
        ws = _hoja(wb, f"Oferta {k}", _nombre(f), e, ref)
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
    cm = rs.coste_mensual(e)
    cab = ["Mes"] + [s["nombre"] for s in cm["series"]]
    _tabla(ws, 4, cab, [[f"{MESES[m - 1]}-{a % 100:02d}"] + [s["valores"][i] for s in cm["series"]]
                        for i, (a, m, _) in enumerate(cm["meses"])],
           {c: EUR for c in cab[1:]})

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
