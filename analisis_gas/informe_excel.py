# -*- coding: utf-8 -*-
"""
EXCEL DEL ANÁLISIS DE OFERTAS DE GAS (fórmulas vivas, con el formato del de electricidad)
=========================================================================================
    excel(e, res, ref, tecnico, grafica, ronda, mejora) -> bytes
Mismas hojas, colores y estilo que el Excel de electricidad (analisis_ofertas.informe_excel):
    Resumen                 formato «Informe» (fijas e indexadas, contrato actual, mejor oferta,
                            periodo total en gris), cuadro «Precio de MIBGAS estimado» por
                            trimestre y notas; enlazado a la hoja de cada oferta
    Gráfica                 coste mensual del contrato actual y de las ofertas elegidas, enlazado
                            a sus hojas, con la gráfica de líneas y la marca de agua de GE&PE
    Info suministro         datos de los suministros (tarifa, telemedida, Qd, IEH, alquiler) y
                            consumo de cada mes
    Parámetros utilizados   IEH, peajes y cargos por año de gas, tarifa y modo (por cliente o por
                            capacidad), cuota GTS y tasa CNMC, y MIBGAS previsto por mes
    Contrato actual y una hoja por oferta:
        condiciones (celdas amarillas): fechas, precios por grupo (tarifa o suministro) y año de
        contrato, coberturas
        resultado (año 1, periodo total y comparación con el contrato actual en esas fechas)
        TOTAL de la cartera por tramo y TOTAL por tarifa
        cálculo de cada suministro por tramo: consumo × precio, peajes, término fijo, fee, cuota
        GTS, tasa CNMC, alquiler e Impuesto sobre Hidrocarburos
Igual que el motor de gas (analisis_gas.motor.coste_ventana): cada oferta va en ventanas de 12
meses desde su inicio (la última, cortada), cada tramo es un mes natural (o la parte de él que
cae en la ventana), los términos fijos, el fee y el alquiler se prorratean por días / 365 y los
regulados son los del año de gas de cada mes. El contrato actual de cada oferta se calcula en sus
mismas fechas (hoja «Contrato actual», o una por cada otra fecha de inicio). Sin Streamlit.
"""

import datetime as dt
import io

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter as CL

from analisis_gas import modelo as mo
from analisis_gas import motor
from analisis_gas import resultados as rs
from analisis_ofertas import informe_pdf as ip
from analisis_ofertas.comercializadoras import nombre_informe as _nombre_informe
from analisis_ofertas.informe_excel import (EUR, EUR2, KWH, LOGO, MARCA_GRAFICA, MESES, PCT,
                                            _hdr, _nombre_hoja, _put, _px_a_celda, _q, _titulo)

PAR, INFO, RES, GRAF = "Parámetros utilizados", "Info suministro", "Resumen", "Gráfica"
QP = "'Parámetros utilizados'!"
QI = "'Info suministro'!"
P6 = "0.000000"
FECHA = "dd/mm/yyyy"


def nombre_oferta(o) -> str:
    """«REPSOL · index. MIBGAS · 18M» (como el PDF)."""
    from analisis_gas.informes import nombre_informe
    return nombre_informe(o)


# ------------------------------------------------------------------- calendario (tramos)
def calendario(ini: dt.date, meses: int, cortes=()) -> list:
    """Tramos del contrato que empieza en `ini` y dura `meses` (al menos el año 1 entero, como
    el motor): meses naturales partidos por las ventanas de 12 meses, por el final del contrato
    y por `cortes`. Cada uno: desde, hasta (excluido), año, mes, días, días del mes, año de
    contrato, año de gas y si está en el periodo del contrato."""
    fin = motor.sumar_meses(ini, meses)
    tope = max(fin, motor.sumar_meses(ini, 12))
    nv = max(1, motor.n_ventanas(meses))
    puntos = {ini, tope, fin} | {motor.sumar_meses(ini, 12 * k) for k in range(nv + 1)}
    puntos |= {c for c in cortes if ini < c < tope}
    cur = dt.date(ini.year, ini.month, 1)
    while cur < tope:
        puntos.add(cur)
        cur = motor.sumar_meses(cur, 1)
    puntos = sorted(p for p in puntos if ini <= p <= tope)
    filas = []
    for a, b in zip(puntos, puntos[1:]):
        k = 0
        while motor.sumar_meses(ini, 12 * (k + 1)) <= a:
            k += 1
        filas.append({"desde": a, "hasta": b, "anio": a.year, "mes": a.month,
                      "dias": (b - a).days,
                      "dias_mes": (motor.sumar_meses(dt.date(a.year, a.month, 1), 1)
                                   - dt.date(a.year, a.month, 1)).days,
                      "anio_contrato": k + 1, "anio_gas": motor.anio_gas(a.year, a.month),
                      "periodo": 1 if b <= fin else 0})
    return filas


def _modo(par: dict, s, ag: int) -> str:
    t = motor.regulados_anio(par, ag)["tarifas"][s.tarifa]
    return "Capacidad" if (s.telemedida or "cliente" not in t) else "Cliente"


# ------------------------------------------------------------------- Info suministro
class Info:
    def __init__(self, wb, e: mo.EstudioGas, tecnico: dict, ref: str):
        self.ws = ws = wb.create_sheet(INFO)
        ws.sheet_view.showGridLines = False
        _titulo(ws, 1, "INFORMACIÓN DEL SUMINISTRO", 1, 13)
        datos = [("Estudio realizado por", tecnico.get("nombre") or ""),
                 ("Email del técnico", tecnico.get("email") or ""),
                 ("Fecha", e.fecha or dt.date.today()), ("Commodity", "GAS NATURAL"),
                 ("Titular del contrato", e.cliente), ("CIF", getattr(e, "cif", "") or ""),
                 ("Inicio de suministro", e.fecha_inicio), ("Referencia", ref)]
        for i, (k, v) in enumerate(datos):
            _put(ws, f"A{3 + i}", k, b=True, color="FFFFFF", fill="azul", borde=True)
            ws.merge_cells(f"B{3 + i}:E{3 + i}")
            _put(ws, f"B{3 + i}", v, FECHA if isinstance(v, dt.date) else None,
                 fill="azul_c", borde=True)
        r = 12
        _titulo(ws, r, "PUNTOS DE SUMINISTRO", 1, 13, "teal")
        cab = ["Nº", "Suministro", "CUPS", "Tarifa", "Telemedida", "Qd (kWh/día)",
               "Término fijo por", "Uso IEH", "% con ese tipo", "Tipo IEH (€/kWh)",
               "Alquiler (€/mes)", "Consumo anual (kWh)"]
        for i, h in enumerate(cab):
            _hdr(ws, f"{CL(1 + i)}{r + 1}", h)
        ws.row_dimensions[r + 1].height = 32
        self.fila, self.n = {}, {}
        s0 = r + 2
        par = e.parametros()
        for n, s in enumerate(e.suministros):
            f = s0 + n
            self.fila[s.nombre], self.n[s.nombre] = f, n + 1
            modo = _modo(par, s, motor.anio_gas(e.fecha_inicio.year, e.fecha_inicio.month))
            for i, v in enumerate([n + 1, s.nombre, s.cups, s.tarifa,
                                   "Sí" if s.telemedida else "No"]):
                _put(ws, f"{CL(1 + i)}{f}", v, borde=True, size=9)
            _put(ws, f"F{f}", float(s.qd or 0), "#,##0.##", fill="in", borde=True)
            _put(ws, f"G{f}", modo, borde=True, size=9)
            _put(ws, f"H{f}", s.uso_ieh or "General", fill="in", borde=True, size=9)
            pct = 1.0 if s.pct_ieh is None else min(1.0, max(0.0, float(s.pct_ieh)))
            _put(ws, f"I{f}", pct, "0%", fill="in", borde=True)
            # tipo medio del IEH: el del uso en su %, el resto al tipo general
            gen, pro = f"{QP}$B$6", f"{QP}$B$7"
            _put(ws, f"J{f}", f'=IF(LEFT(LOWER(H{f}),4)="exen",0,IF(LEFT(LOWER(H{f}),4)="prof",'
                               f'{pro},{gen}))*I{f}+(1-I{f})*{gen}', P6, borde=True)
            _put(ws, f"K{f}", float(s.alquiler_mes or 0), EUR2, fill="in", borde=True)
        r = s0 + len(e.suministros) + 1
        _titulo(ws, r, "CONSUMO DE CADA MES (kWh) — año tipo por mes natural", 1, 13, "teal")
        for i, h in enumerate(["Clave", "Nº", "Suministro", "Mes nº", "Mes", "kWh"]):
            _hdr(ws, f"{CL(1 + i)}{r + 1}", h)
        self.c0 = r + 2
        f = self.c0
        for s in e.suministros:
            ini = f
            for m, v in enumerate(s.perfil(), 1):
                _put(ws, f"A{f}", f'=B{f}&"|"&D{f}', size=8, borde=True)
                _put(ws, f"B{f}", self.n[s.nombre], al="center", borde=True)
                _put(ws, f"C{f}", s.nombre, size=9, borde=True)
                _put(ws, f"D{f}", m, al="center", borde=True)
                _put(ws, f"E{f}", MESES[m - 1], borde=True)
                _put(ws, f"F{f}", float(v), KWH, fill="in", borde=True)
                f += 1
            _put(ws, f"E{f}", "Total", b=True, fill="tot", borde=True)
            _put(ws, f"F{f}", f"=SUM(F{ini}:F{f - 1})", KWH, b=True, fill="tot", borde=True)
            ws[f"L{self.fila[s.nombre]}"].value = f"=F{f}"
            ws[f"L{self.fila[s.nombre]}"].number_format = KWH
            f += 2
        self.c1 = f
        for c, w in {"A": 12, "B": 26, "C": 24, "D": 10, "E": 11, "F": 12, "G": 13, "H": 13,
                     "I": 10, "J": 12, "K": 11, "L": 14}.items():
            ws.column_dimensions[c].width = w

    def consumo(self, nombre: str, mes_ref: str) -> str:
        return (f"INDEX({QI}$F${self.c0}:$F${self.c1},MATCH(\"{self.n[nombre]}|\"&{mes_ref},"
                f"{QI}$A${self.c0}:$A${self.c1},0))")

    def celda(self, nombre: str, col: str) -> str:
        return f"{QI}${col}${self.fila[nombre]}"


# ------------------------------------------------------------------- Parámetros utilizados
class Parametros:
    def __init__(self, wb, e: mo.EstudioGas, calendarios: list, meses_informe: list):
        self.ws = ws = wb.create_sheet(PAR)
        ws.sheet_view.showGridLines = False
        par = e.parametros()
        _titulo(ws, 1, "PARÁMETROS UTILIZADOS EN EL CÁLCULO", 1, 12)
        _put(ws, "A2", "Valores congelados al guardar el análisis. Las celdas amarillas se pueden "
                       "cambiar: todas las hojas se recalculan.", it=True, color="7F7F7F", size=9)
        # --- 1. impuestos
        _titulo(ws, 4, "1. IMPUESTO SOBRE HIDROCARBUROS (€/kWh)", 1, 6, "teal")
        _hdr(ws, "A5", "Tipo")
        _hdr(ws, "B5", "€/kWh")
        for f, (k, v) in ((6, ("General (epígrafe 1.10.1)", par["ieh_general"])),
                          (7, ("Profesional (epígrafe 1.10.2)", par["ieh_profesional"]))):
            _put(ws, f"A{f}", k, borde=True, size=9)
            _put(ws, f"B{f}", v, P6, fill="in", borde=True)
        ws.column_dimensions["A"].width = 30
        # --- 2. cuota GTS y tasa CNMC por año de gas
        anios_gas = sorted({fila["anio_gas"] for cal in calendarios for fila in cal})
        r = 9
        _titulo(ws, r, "2. CUOTA GTS Y TASA CNMC POR AÑO DE GAS (1-oct a 30-sep)", 1, 6, "teal")
        for i, h in enumerate(["Año de gas", "Cuota GTS", "Tasa CNMC", "Datos de"]):
            _hdr(ws, f"{CL(1 + i)}{r + 1}", h)
        self.g0 = r + 2
        for j, ag in enumerate(anios_gas):
            f = self.g0 + j
            a = motor.regulados_anio(par, ag)
            de = [k for k, v in par["_anios"].items() if v is a]
            _put(ws, f"A{f}", ag, b=True, al="center", borde=True)
            _put(ws, f"B{f}", a["cuota_gts"], "0.0000%", fill="in", borde=True)
            _put(ws, f"C{f}", a["tasa_cnmc"], "0.0000%", fill="in", borde=True)
            _put(ws, f"D{f}", str(ag) if de and de[0] == ag else f"copia de {de[0] if de else '-'}",
                 size=9, borde=True)
        self.g1 = self.g0 + len(anios_gas) - 1
        # --- 3. peajes y cargos por año de gas, tarifa y modo
        r = self.g1 + 3
        _titulo(ws, r, "3. PEAJES Y CARGOS POR AÑO DE GAS, TARIFA Y MODO", 1, 11, "teal")
        _put(ws, f"A{r + 1}", "Por cliente: €/año. Por capacidad: €/(kWh/día)·año, se multiplica por "
                              "la Qd. Término variable: €/kWh.", it=True, color="7F7F7F", size=9)
        cab = ["Clave", "Año de gas", "Tarifa", "Modo", "Peaje salida TF", "Redes locales TF",
               "Otros (regas) TF", "TF peajes", "Cargo", "Término variable (€/kWh)", "Datos de"]
        for i, h in enumerate(cab):
            _hdr(ws, f"{CL(1 + i)}{r + 2}", h)
        ws.row_dimensions[r + 2].height = 32
        self.t0 = r + 3
        f = self.t0
        claves = sorted({(ag, s.tarifa, _modo(par, s, ag)) for ag in anios_gas
                         for s in e.suministros})
        for ag, tar, modo in claves:
            a = motor.regulados_anio(par, ag)
            c = a["tarifas"][tar]["capacidad" if modo == "Capacidad" else "cliente"]
            de = [k for k, v in par["_anios"].items() if v is a]
            _put(ws, f"A{f}", f'=B{f}&"|"&C{f}&"|"&D{f}', size=8, borde=True)
            _put(ws, f"B{f}", ag, al="center", borde=True)
            _put(ws, f"C{f}", tar, al="center", borde=True)
            _put(ws, f"D{f}", modo, borde=True, size=9)
            for i, k in enumerate(("salida_tf", "redes_locales_tf", "otros_regas")):
                _put(ws, f"{CL(5 + i)}{f}", c[k], P6, fill="in", borde=True)
            _put(ws, f"H{f}", f"=E{f}+F{f}+G{f}", P6, b=True, borde=True)
            _put(ws, f"I{f}", c["cargo"], P6, fill="in", borde=True)
            _put(ws, f"J{f}", c["redes_locales_tv"], P6, fill="in", borde=True)
            _put(ws, f"K{f}", str(ag) if de and de[0] == ag else f"copia de {de[0] if de else '-'}",
                 size=9, borde=True)
            f += 1
        self.t1 = f - 1
        # --- 4. MIBGAS previsto por mes
        r = self.t1 + 3
        m = e.mercado or {}
        sesion = (dt.date.fromisoformat(m["sesion_omip"]).strftime("%d/%m/%Y")
                  if m.get("sesion_omip") else "-")
        _titulo(ws, r, f"4. MIBGAS PREVISTO POR MES (€/MWh) · OMIP gas natural PVB-ES, sesión "
                       f"del {sesion}", 1, 8, "teal")
        for i, h in enumerate(["Clave", "Año", "Mes", "Fecha", "Trimestre", "MIBGAS (€/MWh)",
                               "Contrato OMIP", "En las ofertas del informe"]):
            _hdr(ws, f"{CL(1 + i)}{r + 1}", h)
        ws.row_dimensions[r + 1].height = 32
        contratos = {(x["anio"], x["mes"]): x.get("contrato") for x in m.get("meses") or []}
        manual = {tuple(int(v) for v in k.split("-")) for k in (e.curva_manual or {})}
        curva = e.curva()
        necesarios = {(fila["anio"], fila["mes"]) for cal in calendarios for fila in cal}
        meses = sorted(set(curva) | necesarios)
        informe = set(meses_informe)
        self.m0 = r + 2
        for j, (a, mes) in enumerate(meses):
            f = self.m0 + j
            _put(ws, f"A{f}", f'=B{f}&"|"&C{f}', size=8, borde=True)
            _put(ws, f"B{f}", a, al="center", borde=True)
            _put(ws, f"C{f}", mes, al="center", borde=True)
            _put(ws, f"D{f}", dt.date(a, mes, 1), "mmm-yy", al="center", borde=True)
            _put(ws, f"E{f}", f"=ROUNDUP(C{f}/3,0)", "0", al="center", borde=True)
            _put(ws, f"F{f}", curva.get((a, mes)), EUR2, fill="in", borde=True)
            _put(ws, f"G{f}", "a mano" if (a, mes) in manual else (contratos.get((a, mes)) or ""),
                 size=9, borde=True)
            _put(ws, f"H{f}", 1 if (a, mes) in informe else 0, "0", al="center", borde=True)
        self.m1 = self.m0 + len(meses) - 1
        for c, w in {"B": 12, "C": 10, "D": 12, "E": 14, "F": 14, "G": 14, "H": 14, "I": 11,
                     "J": 14, "K": 13}.items():
            ws.column_dimensions[c].width = w
        ws.freeze_panes = "B4"

    def gas(self, ag_ref: str, col: str) -> str:
        """Cuota GTS (B) o tasa CNMC (C) del año de gas."""
        return (f"INDEX({QP}${col}${self.g0}:${col}${self.g1},MATCH({ag_ref},"
                f"{QP}$A${self.g0}:$A${self.g1},0))")

    def peaje(self, clave_ref: str, col: str) -> str:
        """H: TF peajes, I: cargo, J: término variable."""
        return (f"INDEX({QP}${col}${self.t0}:${col}${self.t1},MATCH({clave_ref},"
                f"{QP}$A${self.t0}:$A${self.t1},0))")

    def mibgas(self, anio_ref: str, mes_ref: str) -> str:
        return (f"IFERROR(INDEX({QP}$F${self.m0}:$F${self.m1},MATCH({anio_ref}&\"|\"&{mes_ref},"
                f"{QP}$A${self.m0}:$A${self.m1},0)),0)")

    def rango(self, col: str) -> str:
        return f"{QP}${col}${self.m0}:${col}${self.m1}"


# ------------------------------------------------------------------- hoja de oferta
# columnas del cálculo de cada suministro (y del total de la cartera)
CAL = ["Desde", "Hasta", "Año", "Mes", "Días", "Días del mes", "Año contrato", "Año de gas",
       "En el periodo"]
CONCEPTOS = ["Energía", "Peaje variable", "Otros variables", "Término fijo", "Fee", "Cuota GTS",
             "Tasa CNMC", "Alquiler", "IEH"]
AUX = ["TF peajes (€/año)", "Cargo (€/año)", "TV regulado (€/kWh)", "Cuota GTS", "Tasa CNMC",
       "Energía / spread (€/MWh)", "Coef. MIBGAS", "Cobertura", "Precio cierre (€/MWh)"]
C_KWH, C_MIB = 10, 11                       # J, K
C_CON = 12                                  # L..T conceptos
C_TOT = C_CON + len(CONCEPTOS)              # U total
C_AUX = C_TOT + 1                           # V.. auxiliares


class HojaOferta:
    """Contrato actual (es_actual) o una oferta, con su calendario de tramos."""

    def __init__(self, wb, nombre_hoja, e, o, par: Parametros, info: Info, cal: list,
                 ini: dt.date, meses: int, es_actual=False, actual=None, titulo=None):
        self.ws = ws = wb.create_sheet(nombre_hoja)
        self.nombre, self.e, self.o, self.cal = nombre_hoja, e, o, cal
        self.par, self.info, self.es_actual, self.actual = par, info, es_actual, actual
        self.ini, self.meses = ini, meses
        ws.sheet_view.showGridLines = False
        _titulo(ws, 1, titulo or (("CONTRATO ACTUAL: " if es_actual else "OFERTA: ")
                                  + (_nombre_informe(o.comercializadora, o.modalidad_efectiva())
                                     if es_actual else nombre_oferta(o))), 1, 22)
        _put(ws, "A2", " · ".join(x for x in (o.comercializadora, o.producto,
                                               o.modalidad_efectiva(),
                                               f"{meses} meses" if not es_actual else
                                               "proyectado a las fechas de las ofertas") if x),
             b=True)
        _put(ws, "A3", "Energía = precio fijo del año, o coef. × MIBGAS del mes (con las coberturas) "
                       "+ spread del año; precios × unidad × multiplicador − descuento.",
             it=True, color="1F4E79")
        _put(ws, "A4", "Cada fila es un tramo (un mes natural, o la parte que cae en una ventana de "
                       "12 meses del contrato): consumo del mes × días del tramo / días del mes; "
                       "términos fijos, fee y alquiler × días / 365.", it=True, color="7F7F7F",
             size=9)
        # --- condiciones
        _titulo(ws, 6, "CONDICIONES", 1, 3, "teal")
        fin = motor.sumar_meses(ini, meses)
        cond = [("Inicio", ini, FECHA), ("Fin del año 1", motor.sumar_meses(ini, 12), FECHA),
                ("Fin del contrato", fin, FECHA), ("Meses del contrato", meses, "0")]
        if not es_actual:
            cond += [("Ronda", int(o.ronda or 1), "0"), ("Índice", o.indice if
                                                         o.modalidad_efectiva() == mo.INDEXADO
                                                         else "-", None)]
        self.c = {}
        for i, (k, v, fmt) in enumerate(cond):
            f = 7 + i
            _put(ws, f"A{f}", k, borde=True, size=9)
            ws.merge_cells(f"A{f}:B{f}")
            _put(ws, f"C{f}", v, fmt, fill="in", borde=True, size=9, al="center")
            self.c[k] = f"$C${f}"
        # debajo del resultado (arriba a la derecha, 14 filas desde la 7)
        fila = max(7 + len(cond) + 1, 7 + 14 + 1)
        # --- coberturas (indexadas)
        self.cob = None
        if not es_actual and o.modalidad_efectiva() == mo.INDEXADO:
            nv = max(1, motor.n_ventanas(meses))
            _titulo(ws, fila, "COBERTURAS", 1, 3, "teal")
            for i, h in enumerate(["Año contrato", "Parte cubierta", "Precio cierre (€/MWh)"]):
                _hdr(ws, f"{CL(1 + i)}{fila + 1}", h)
            for y in range(1, nv + 1):
                x, pc = o.cobertura(y)
                f = fila + 1 + y
                _put(ws, f"A{f}", y, al="center", borde=True)
                _put(ws, f"B{f}", x, "0%", fill="in", borde=True)
                _put(ws, f"C{f}", pc, EUR2, fill="in", borde=True)
            self.cob = (fila + 2, fila + 1 + nv)
            fila = fila + 3 + nv
        # --- precios por grupo y año de contrato
        self.resultado = {}
        _titulo(ws, 6, "RESULTADO", 5, 8, "minh")
        self.grupos = {}                                   # suministro → grupo (o None)
        precios = {}
        for s in e.suministros:
            if es_actual:
                pr = s.contrato_actual
                g = s.nombre if s.nombre in (o.precios_punto or {}) or s.tarifa not in (
                    o.precios or {}) else s.tarifa
            else:
                pr = o.precio_de(s)
                if s.nombre in o.puntos_excluidos or pr is None or not pr.definido():
                    self.grupos[s.nombre] = None
                    continue
                g = s.nombre if (o.precios_punto.get(s.nombre) is not None
                                 and o.precios_punto[s.nombre].tipo) else s.tarifa
            self.grupos[s.nombre] = g
            precios.setdefault(g, pr)
        ny = max(1, motor.n_ventanas(max(12, meses)))
        if es_actual:
            ny = max(ny, max(fila_["anio_contrato"] for fila_ in cal))
        _titulo(ws, fila, "PRECIOS POR GRUPO (TARIFA O SUMINISTRO) Y AÑO DE CONTRATO", 1, 22, "teal")
        cab = ["Clave", "Grupo", "Año contrato", "Modalidad", "Precio fijo", "Coef. MIBGAS",
               "Spread", "Unidad", "A €/MWh (×)", "Descuento", "Multiplicador",
               "Término variable", "TV ofertado", "Otros variables", "Término fijo",
               "TF ofertado (€/año)", "Fee (€/mes)", "GTS y CNMC aparte",
               "Energía / spread efectivo (€/MWh)", "Coef. efectivo", "TV ofertado (€/MWh)",
               "Otros (€/MWh)"]
        for i, h in enumerate(cab):
            _hdr(ws, f"{CL(1 + i)}{fila + 1}", h)
        ws.row_dimensions[fila + 1].height = 44
        f = fila + 2
        self.p0 = f
        for g, pr in sorted(precios.items()):
            for y in range(1, ny + 1):
                vals = [None, g, y, pr.tipo or "-",
                        pr._anio(pr.precio_fijo, pr.precio_fijo_anios, y) if pr.tipo == "Fijo" else None,
                        pr.coef_mibgas or 0,
                        pr._anio(pr.spread, pr.spread_anios, y) if pr.tipo == mo.INDEXADO else None,
                        pr.unidad or "€/MWh", pr.u, pr.descuento or 0, pr.m, pr.modo_tv,
                        pr.tv_ofertado or 0, pr.otros_var or 0, pr.tf_modo or "Regulado",
                        pr.tf_ofertado or 0, pr.fee_mes or 0, "Sí" if pr.gts_cnmc_aparte else "No"]
                for i, v in enumerate(vals):
                    if i == 0:
                        _put(ws, f"A{f}", f'=B{f}&"|"&C{f}', size=8, borde=True)
                    elif i in (1, 2, 3, 7, 11, 14, 17):
                        _put(ws, f"{CL(1 + i)}{f}", v, fill="in" if i in (3, 11, 14, 17) else None,
                             borde=True, size=9, al="center")
                    else:
                        _put(ws, f"{CL(1 + i)}{f}", v, P6 if i in (4, 6, 12, 13) else "#,##0.00##",
                             fill="in", borde=True)
                _put(ws, f"S{f}", f'=IF(D{f}="Fijo",(N(E{f})-J{f})*I{f}*K{f},'
                                  f'IF(D{f}="{mo.INDEXADO}",(N(G{f})-J{f})*I{f}*K{f},0))', P6,
                     b=True, borde=True)
                _put(ws, f"T{f}", f'=IF(D{f}="Fijo",0,N(F{f})*K{f})', P6, b=True, borde=True)
                _put(ws, f"U{f}", f"=M{f}*I{f}", P6, b=True, borde=True)
                _put(ws, f"V{f}", f"=N{f}*I{f}", P6, b=True, borde=True)
                f += 1
        self.p1 = max(self.p0, f - 1)
        fila = f + 1
        # --- total de la cartera (se escribe al final) y bloques de cada suministro
        self.fila_tot = fila
        tarifas = sorted({s.tarifa for s in e.suministros})
        n_t = len(cal)
        fila += n_t + 4
        if len(e.suministros) > 1:
            fila += len(tarifas) * (n_t + 4)
        self.bloques = {}
        for s in e.suministros:
            fila = self._bloque(fila, s)
        self._totales(tarifas)
        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 12
        for col in range(3, C_AUX + len(AUX) + 1):
            ws.column_dimensions[CL(col)].width = 11.5
        ws.column_dimensions["D"].width = 15                # modalidad de la tabla de precios
        ws.freeze_panes = "C6"

    # referencias a la tabla de precios
    def _precio(self, col: str, grupo: str, anio_ref: str) -> str:
        return (f"INDEX(${col}${self.p0}:${col}${self.p1},MATCH(\"{grupo}|\"&{anio_ref},"
                f"$A${self.p0}:$A${self.p1},0))")

    def _cal(self, f: int, t: dict):
        ws = self.ws
        _put(ws, f"A{f}", t["desde"], FECHA, borde=True, size=9)
        _put(ws, f"B{f}", t["hasta"], FECHA, borde=True, size=9)
        for i, k in enumerate(("anio", "mes", "dias", "dias_mes", "anio_contrato", "anio_gas",
                               "periodo")):
            _put(ws, f"{CL(3 + i)}{f}", t[k], "0", al="center", borde=True, size=9)

    def _bloque(self, fila, s):
        ws, info, par = self.ws, self.info, self.par
        g = self.grupos.get(s.nombre)
        ofertado = g is not None
        cab_t = f"SUMINISTRO {s.nombre} · {s.cups or '-'} · {s.tarifa}" + (
            "" if ofertado else " · NO OFERTADO: contrato actual en las mismas fechas")
        _titulo(ws, fila, cab_t, 1, C_AUX + len(AUX) - 1, "teal" if ofertado else "minh")
        cab = CAL + ["kWh", "MIBGAS (€/MWh)"] + CONCEPTOS + ["TOTAL €"] + (AUX if ofertado else [])
        for i, h in enumerate(cab):
            _hdr(ws, f"{CL(1 + i)}{fila + 1}", h)
        ws.row_dimensions[fila + 1].height = 32
        f0 = fila + 2
        modo = None
        for j, t in enumerate(self.cal):
            f = f0 + j
            self._cal(f, t)
            _put(ws, f"J{f}", f"={info.consumo(s.nombre, f'D{f}')}*E{f}/F{f}", KWH, borde=True)
            _put(ws, f"K{f}", f"={par.mibgas(f'C{f}', f'D{f}')}", EUR2, borde=True)
            if not ofertado:
                # contrato actual en las mismas fechas (hoja del contrato actual)
                a = self.actual
                for c in range(C_CON, C_TOT + 1):
                    col = CL(c)
                    rng = lambda x: f"{_q(a.nombre)}${x}${a.bloques[s.nombre][0]}:${x}${a.bloques[s.nombre][1]}"
                    _put(ws, f"{col}{f}", f"=SUMIFS({rng(col)},{rng('A')},\">=\"&$A{f},"
                                          f"{rng('B')},\"<=\"&$B{f})", EUR2, borde=True,
                         b=c == C_TOT)
                continue
            modo = _modo(self.e.parametros(), s, t["anio_gas"])
            qd = f"*{info.celda(s.nombre, 'F')}" if modo == "Capacidad" else ""
            clave = f'H{f}&"|{s.tarifa}|{modo}"'
            A = {n_: CL(C_AUX + i) for i, n_ in enumerate(
                ("tf", "car", "tv", "gts", "cnmc", "ef", "coef", "cob", "pc"))}
            _put(ws, f"{A['tf']}{f}", f"={par.peaje(clave, 'H')}{qd}", EUR2, borde=True, size=9)
            _put(ws, f"{A['car']}{f}", f"={par.peaje(clave, 'I')}{qd}", EUR2, borde=True, size=9)
            _put(ws, f"{A['tv']}{f}", f"={par.peaje(clave, 'J')}", P6, borde=True, size=9)
            _put(ws, f"{A['gts']}{f}", f"={par.gas(f'H{f}', 'B')}", "0.0000%", borde=True, size=9)
            _put(ws, f"{A['cnmc']}{f}", f"={par.gas(f'H{f}', 'C')}", "0.0000%", borde=True, size=9)
            _put(ws, f"{A['ef']}{f}", f"={self._precio('S', g, f'G{f}')}", P6, borde=True, size=9)
            _put(ws, f"{A['coef']}{f}", f"={self._precio('T', g, f'G{f}')}", P6, borde=True, size=9)
            if self.cob:
                c0, c1 = self.cob
                for k_, col_ in (("cob", "B"), ("pc", "C")):
                    _put(ws, f"{A[k_]}{f}", f"=IFERROR(INDEX(${col_}${c0}:${col_}${c1},"
                                            f"MATCH(G{f},$A${c0}:$A${c1},0)),0)",
                         "0%" if k_ == "cob" else EUR2, borde=True, size=9)
            else:
                _put(ws, f"{A['cob']}{f}", 0, "0%", borde=True, size=9)
                _put(ws, f"{A['pc']}{f}", 0, EUR2, borde=True, size=9)
            pr = lambda col: self._precio(col, g, f"G{f}")
            L = {n_: CL(C_CON + i) for i, n_ in enumerate(
                ("ene", "tvar", "otros", "tf", "fee", "gts", "cnmc", "alq", "ieh"))}
            formulas = {
                "ene": f"=({A['coef']}{f}*((1-{A['cob']}{f})*K{f}+{A['cob']}{f}*{A['pc']}{f})"
                       f"+{A['ef']}{f})*J{f}/1000",
                "tvar": f'=IF({pr("L")}="Incluido en precio",0,IF({pr("L")}="Ofertado",'
                        f'{pr("U")}*J{f}/1000,J{f}*{A["tv"]}{f}))',
                "otros": f"={pr('V')}*J{f}/1000",
                "tf": f'=IF({pr("O")}="Ofertado",{pr("P")}*E{f}/365,'
                      f'E{f}*({A["tf"]}{f}+{A["car"]}{f})/365)',
                "fee": f"={pr('Q')}*12*E{f}/365",
                "gts": f'=IF({pr("R")}="Sí",(E{f}*{A["tf"]}{f}/365+J{f}*{A["tv"]}{f})'
                       f'*{A["gts"]}{f},0)',
                "cnmc": f'=IF({pr("R")}="Sí",(E{f}*({A["tf"]}{f}+{A["car"]}{f})/365'
                        f'+J{f}*{A["tv"]}{f})*{A["cnmc"]}{f},0)',
                "alq": f"={info.celda(s.nombre, 'K')}*12*E{f}/365",
                "ieh": f"=J{f}*{info.celda(s.nombre, 'J')}"}
            for k_, v in formulas.items():
                _put(ws, f"{L[k_]}{f}", v, EUR2, borde=True)
            _put(ws, f"{CL(C_TOT)}{f}", f"=SUM({CL(C_CON)}{f}:{CL(C_TOT - 1)}{f})", EUR2, b=True,
                 borde=True)
        f1 = f0 + len(self.cal) - 1
        self.bloques[s.nombre] = (f0, f1)
        return f1 + 3

    def _totales(self, tarifas):
        ws, n = self.ws, len(self.cal)
        fila = self.fila_tot
        _titulo(ws, fila, "TOTAL DE LA CARTERA (€ por tramo)", 1, C_TOT + 1, "navy")
        cab = CAL + ["kWh", "MIBGAS (€/MWh)"] + CONCEPTOS + ["TOTAL €", "€/MWh"]
        for i, h in enumerate(cab):
            _hdr(ws, f"{CL(1 + i)}{fila + 1}", h)
        ws.row_dimensions[fila + 1].height = 32
        f0 = fila + 2
        bl = list(self.bloques.values())
        for j, t in enumerate(self.cal):
            f = f0 + j
            self._cal(f, t)
            _put(ws, f"J{f}", "=" + "+".join(f"J{b0 + j}" for b0, _ in bl), KWH, borde=True)
            _put(ws, f"K{f}", f"={self.par.mibgas(f'C{f}', f'D{f}')}", EUR2, borde=True)
            for c in range(C_CON, C_TOT + 1):
                col = CL(c)
                _put(ws, f"{col}{f}", "=" + "+".join(f"{col}{b0 + j}" for b0, _ in bl), EUR2,
                     borde=True, b=c == C_TOT)
            CT = CL(C_TOT)
            _put(ws, f"{CL(C_TOT + 1)}{f}", f'=IF(J{f}=0,"",{CT}{f}/J{f}*1000)', EUR2, borde=True)
        ft = f0 + n
        _put(ws, f"B{ft}", "TOTAL", b=True, fill="tot", borde=True)
        for c in [C_KWH] + list(range(C_CON, C_TOT + 1)):
            col = CL(c)
            _put(ws, f"{col}{ft}", f"=SUMIF($I${f0}:$I${ft - 1},1,{col}{f0}:{col}{ft - 1})",
                 KWH if c == C_KWH else EUR, b=True, fill="tot", borde=True)
        CT = CL(C_TOT)
        _put(ws, f"{CL(C_TOT + 1)}{ft}", f'=IF(J{ft}=0,"",{CT}{ft}/J{ft}*1000)', EUR2, b=True,
             fill="tot", borde=True)
        _put(ws, f"A{ft + 1}", "TOTAL: los tramos del periodo del contrato (columna «En el "
                               "periodo» = 1).", it=True, color="7F7F7F", size=8)
        self.tot = {"f0": f0, "ft": ft}
        # total por tarifa
        if len(self.e.suministros) > 1:
            fila = ft + 3
            for tar in tarifas:
                bl_t = [self.bloques[s.nombre][0] for s in self.e.suministros if s.tarifa == tar]
                _titulo(ws, fila, f"TOTAL TARIFA {tar} ({len(bl_t)} suministro"
                                  f"{'s' if len(bl_t) > 1 else ''})", 1, 13, "teal")
                for i, h in enumerate(CAL + ["kWh", "TOTAL €", "€/MWh"]):
                    _hdr(ws, f"{CL(1 + i)}{fila + 1}", h)
                g0 = fila + 2
                for j, t in enumerate(self.cal):
                    f = g0 + j
                    self._cal(f, t)
                    _put(ws, f"J{f}", "=" + "+".join(f"J{b0 + j}" for b0 in bl_t), KWH, borde=True)
                    _put(ws, f"K{f}", "=" + "+".join(f"{CL(C_TOT)}{b0 + j}" for b0 in bl_t),
                         EUR2, borde=True)
                    _put(ws, f"L{f}", f'=IF(J{f}=0,"",K{f}/J{f}*1000)', EUR2, borde=True)
                fila = g0 + n + 2
        # resultado
        J_, T_ = f"$J${f0}:$J${ft - 1}", f"${CT}${f0}:${CT}${ft - 1}"
        G = f"$G${f0}:$G${ft - 1}"
        filas = [("Meses del contrato", f"={self.c['Meses del contrato']}", "0"),
                 ("Coste total del contrato (€)", f"={CT}{ft}", EUR),
                 ("Consumo del contrato (MWh)", f"=J{ft}/1000", "#,##0.0"),
                 ("Coste medio anual (€/año)", f"={CT}{ft}*12/{self.c['Meses del contrato']}", EUR),
                 ("Coste unitario (€/MWh)", f'=IF(J{ft}=0,"",{CT}{ft}/J{ft}*1000)', EUR2),
                 ("Coste año 1 (€/año)", f"=SUMIF({G},1,{T_})", EUR),
                 ("Consumo año 1 (MWh)", f"=SUMIF({G},1,{J_})/1000", "#,##0.0"),
                 ("Coste unitario año 1 (€/MWh)",
                  f'=IF(SUMIF({G},1,{J_})=0,"",SUMIF({G},1,{T_})/SUMIF({G},1,{J_})*1000)', EUR2)]
        self._escribir_resultado(filas, 7)
        self.libre = 7 + len(filas)

    def _escribir_resultado(self, filas, f_ini):
        ws = self.ws
        for i, (k, v, fmt) in enumerate(filas):
            f = f_ini + i
            ws.merge_cells(start_row=f, start_column=5, end_row=f, end_column=7)
            _put(ws, f"E{f}", k, b=True, borde=True, size=9)
            _put(ws, f"H{f}", v, fmt, b=True, fill="min", borde=True, al="right")
            self.resultado[k] = f"{_q(self.nombre)}$H${f}"

    def total_entre(self, desde_ref: str, hasta_ref: str) -> str:
        """Coste de la cartera de esta hoja entre dos fechas (tramos dentro)."""
        f0, ft = self.tot["f0"], self.tot["ft"]
        q, CT = _q(self.nombre), CL(C_TOT)
        return (f"SUMIFS({q}${CT}${f0}:${CT}${ft - 1},{q}$A${f0}:$A${ft - 1},\">=\"&{desde_ref},"
                f"{q}$B${f0}:$B${ft - 1},\"<=\"&{hasta_ref})")

    def comparar_con_actual(self, actual: "HojaOferta"):
        """Contrato actual en las mismas fechas (año 1 y periodo total) y diferencias."""
        f = self.libre
        ini, fin1, fin = self.c["Inicio"], self.c["Fin del año 1"], self.c["Fin del contrato"]
        meses = self.c["Meses del contrato"]
        filas = [("Contrato actual en el primer año de la oferta (€/año)",
                  f"={actual.total_entre(ini, fin1)}", EUR),
                 ("Diferencia año 1 frente al actual (€/año)", "", EUR),
                 ("Variación año 1 frente al actual", "", PCT),
                 ("Contrato actual en los mismos meses (€/año)",
                  f"={actual.total_entre(ini, fin)}*12/{meses}", EUR),
                 ("Diferencia frente al actual (€/año)", "", EUR),
                 ("Variación frente al actual", "", PCT)]
        self._escribir_resultado(filas, f)
        loc = lambda k: "$H$" + self.resultado[k].split("$H$")[1]
        a1, act1 = loc("Coste año 1 (€/año)"), loc("Contrato actual en el primer año de la oferta (€/año)")
        ap, actp = loc("Coste medio anual (€/año)"), loc("Contrato actual en los mismos meses (€/año)")
        for k, v in (("Diferencia año 1 frente al actual (€/año)", f"={a1}-{act1}"),
                     ("Variación año 1 frente al actual", f'=IF(N({act1})=0,"",{a1}/{act1}-1)'),
                     ("Diferencia frente al actual (€/año)", f"={ap}-{actp}"),
                     ("Variación frente al actual", f'=IF(N({actp})=0,"",{ap}/{actp}-1)')):
            self.ws[loc(k).replace("$", "")] = v


# ------------------------------------------------------------------- Resumen
def _resumen(wb, e, res, hojas, actual_h, par: Parametros, ref, ronda=None, mejora=None):
    from analisis_gas.informes import filas_informe, nombre_actual, notas
    ws = wb.create_sheet(RES, 0)
    ws.sheet_view.showGridLines = False
    filas = filas_informe(res)
    n = max(1, max(sum(f["tipo"] == "Fijo" for f in filas),
                   sum(f["tipo"] != "Fijo" for f in filas)))
    MC = CL(3 + n)
    if LOGO.exists():
        img = XLImage(str(LOGO))
        img.height, img.width = 60, int(60 * 700 / 352)
        ws.add_image(img, "B1")
    ws.merge_cells(f"B5:{MC}5")
    _put(ws, "B5", "RESUMEN DEL ESTUDIO DE OFERTAS DE RENOVACIÓN · GAS NATURAL"
         + (f" · {ronda}ª RONDA" if ronda else ""), b=True, color="FFFFFF", fill="navy",
         size=12, al="center")
    ws.row_dimensions[5].height = 26
    ws.merge_cells(f"B7:{MC}7")
    _put(ws, "B7", (e.cliente or "").upper(), b=True, size=13, al="center")
    act_nombre = nombre_actual(e)
    R0 = actual_h.resultado
    fila = 9
    EURA, EURM = '#,##0 "€/año"', '#,##0.00 "€/MWh"'
    GRIS = dict(it=True, color="7F7F7F", size=8, al="center")
    for tipo, titulo in (("Fijo", "Estimación facturación ofertas a precio fijo (€/año)"),
                         ("Indexado", "Estimación facturación ofertas indexadas (€/año)")):
        de_tipo = [(f, hojas[f["clave"]]) for f in filas if f["tipo"] == tipo]
        if not de_tipo:
            continue
        t = fila
        ws.merge_cells(start_row=t, start_column=2, end_row=t + 1, end_column=2)
        _put(ws, f"B{t}", f"Contrato actual\n{act_nombre}", b=True, color="FFFFFF", fill="teal",
             al="center", wrap=True)
        ws.merge_cells(start_row=t, start_column=3, end_row=t, end_column=2 + n)
        _put(ws, f"C{t}", titulo, b=True, color="FFFFFF", fill="teal", size=11, al="center")
        ws.merge_cells(start_row=t, start_column=3 + n, end_row=t + 1, end_column=3 + n)
        _put(ws, f"{MC}{t}", "Mejor oferta", b=True, color="FFFFFF", fill="minh", size=11,
             al="center")
        ws.row_dimensions[t].height = 24
        ws.row_dimensions[t + 1].height = 48
        rv, rk, rp, re_, rn = t + 2, t + 3, t + 4, t + 5, t + 6
        ga, go, gp, ge, gn = t + 7, t + 8, t + 9, t + 10, t + 11
        _put(ws, f"B{rv}", f"={R0['Coste año 1 (€/año)']}", EURA, fill="act", al="center",
             borde=True)
        _put(ws, f"B{rk}", f"={R0['Coste unitario año 1 (€/MWh)']}", EURM, fill="act",
             al="center", borde=True)
        ws.merge_cells(f"B{rp}:B{re_}")
        _put(ws, f"B{rp}", "Variación sobre contrato actual", b=True, fill="lteal", al="center",
             wrap=True, borde=True)
        _put(ws, f"B{rn}", "Ranking de oferta", b=True, fill="lteal", al="center", borde=True)
        _put(ws, f"B{ga}", "Contrato actual en el mismo periodo que la oferta analizada (€/año)",
             it=True, color="7F7F7F", size=8, wrap=True)
        _put(ws, f"B{go}", "Oferta analizada en su periodo total (€/año)", it=True,
             color="7F7F7F", size=8, wrap=True)
        ws.merge_cells(f"B{gp}:B{ge}")
        _put(ws, f"B{gp}", "Diferencia en su periodo total", it=True, color="7F7F7F", size=8,
             wrap=True)
        _put(ws, f"B{gn}", "Ranking en su periodo total", it=True, color="7F7F7F", size=8,
             wrap=True)
        ws.row_dimensions[ga].height = 34
        ws.row_dimensions[go].height = 24
        rng = lambda r_: f"$C${r_}:${CL(2 + n)}${r_}"
        for i in range(n):
            col = CL(3 + i)
            if i < len(de_tipo):
                fo, h = de_tipo[i]
                R = h.resultado
                _put(ws, f"{col}{t + 1}", ip.cabecera_oferta(fo).replace("<br/>", "\n"), b=True,
                     fill="orange" if fo["duracion"] > 12 else "lteal", size=9, al="center",
                     wrap=True, borde=True)
                _put(ws, f"{col}{rv}", f"={R['Coste año 1 (€/año)']}", EURA, al="center", borde=True)
                _put(ws, f"{col}{rk}", f"={R['Coste unitario año 1 (€/MWh)']}", EURM, al="center",
                     borde=True)
                _put(ws, f"{col}{rp}", f"={R['Variación año 1 frente al actual']}", PCT,
                     al="center", borde=True)
                _put(ws, f"{col}{re_}", f"={R['Diferencia año 1 frente al actual (€/año)']}", EUR,
                     al="center", borde=True)
                # como el motor de gas: ranking por la diferencia en € del primer año
                _put(ws, f"{col}{rn}", f"=RANK({col}{re_},{rng(re_)},1)", "0", b=True,
                     al="center", borde=True)
                _put(ws, f"{col}{ga}", f"={R['Contrato actual en los mismos meses (€/año)']}", KWH,
                     **GRIS)
                _put(ws, f"{col}{go}", f"={R['Coste medio anual (€/año)']}", KWH, **GRIS)
                _put(ws, f"{col}{gp}", f"={R['Variación frente al actual']}", PCT, **GRIS)
                _put(ws, f"{col}{ge}", f"={R['Diferencia frente al actual (€/año)']}", EUR, **GRIS)
                _put(ws, f"{col}{gn}", f"=RANK({col}{gp},{rng(gp)},1)", "0", **GRIS)
            else:
                for r_ in (t + 1, rv, rk, rp, re_, rn):
                    _put(ws, f"{col}{r_}", "-", al="center", borde=True,
                         fill="lteal" if r_ == t + 1 else None)
                for r_ in (ga, go, gp, ge, gn):
                    _put(ws, f"{col}{r_}", "-", **GRIS)
        pos = f"MATCH(MIN({rng(re_)}),{rng(re_)},0)"           # menor diferencia del año 1
        for r_, fmt in ((rv, EURA), (rk, EURM), (rp, PCT), (re_, EUR)):
            _put(ws, f"{MC}{r_}", f"=INDEX({rng(r_)},{pos})", fmt, b=True, fill="min",
                 al="center", borde=True)
        for r_, fmt in ((ga, KWH), (go, KWH), (gp, PCT), (ge, EUR), (gn, "0")):
            _put(ws, f"{MC}{r_}", f"=INDEX({rng(r_)},{pos})", fmt, **GRIS)
        _put(ws, f"{MC}{rn}", f"=SUBSTITUTE(INDEX({rng(t + 1)},{pos}),CHAR(10),\" \")", b=True,
             fill="min", al="center", wrap=True, borde=True, size=8)
        ws.row_dimensions[rn].height = 30
        fila = gn + 3
        if mejora is not None:
            gm = gn + 1
            _put(ws, f"B{gm}", "Mejora frente a la ronda anterior (primer año)", it=True,
                 color="7F7F7F", size=8, wrap=True)
            ws.row_dimensions[gm].height = 30
            for i in range(n):
                col = CL(3 + i)
                m = mejora.get(de_tipo[i][0]["clave"]) if i < len(de_tipo) else None
                _put(ws, f"{col}{gm}", ip.texto_mejora(m), wrap=True, **GRIS)
            _put(ws, f"{MC}{gm}", f"=INDEX({rng(gm)},{pos})", wrap=True, **GRIS)
            fila = gm + 3
    # cuadro del MIBGAS estimado por trimestre (fórmulas sobre Parámetros utilizados)
    cuadro = rs.cuadro_mercado(e, [r["objeto"] for r in res["ofertas"]])
    anios = cuadro["anios"]
    if anios:
        ws.merge_cells(start_row=fila, start_column=2, end_row=fila, end_column=2 + len(anios))
        _put(ws, f"B{fila}", "Precio de MIBGAS estimado (€/MWh)", b=True, color="FFFFFF",
             fill="azul", al="center")
        _hdr(ws, f"B{fila + 1}", "Trimestre", fill="lteal", color="000000")
        for j, a in enumerate(anios):
            _hdr(ws, f"{CL(3 + j)}{fila + 1}", a, fill="lteal", color="000000")
        an, tr, pr_, us = (par.rango("B"), par.rango("E"), par.rango("F"), par.rango("H"))
        for q in range(1, 5):
            f = fila + 1 + q
            _put(ws, f"B{f}", f"Q{q}", b=True, al="center", borde=True)
            for j, a in enumerate(anios):
                _put(ws, f"{CL(3 + j)}{f}",
                     f'=IFERROR(AVERAGEIFS({pr_},{an},{a},{tr},{q},{us},1),"")', EUR2,
                     al="center", borde=True)
        f = fila + 6
        _put(ws, f"B{f}", "Media anual", b=True, color="FFFFFF", fill="teal", al="center",
             borde=True)
        for j, a in enumerate(anios):
            _put(ws, f"{CL(3 + j)}{f}", f'=IFERROR(AVERAGEIFS({pr_},{an},{a},{us},1),"")', EUR2,
                 b=True, color="FFFFFF", fill="teal", al="center", borde=True)
        m = e.mercado or {}
        sesion = (dt.date.fromisoformat(m["sesion_omip"]).strftime("%d/%m/%Y")
                  if m.get("sesion_omip") else "-")
        _put(ws, f"B{f + 1}", f"Cotización OMIP (gas natural PVB-ES) del {sesion}", it=True,
             color="7F7F7F", size=8)
        fila = f + 3
    # notas
    _put(ws, f"B{fila}", "Notas:", b=True)
    lista = notas(e, anios, [cuadro["medias"][a] for a in anios]) + [
        "El detalle de cada cálculo está en la hoja de cada oferta; los parámetros, en la hoja "
        f"«{PAR}»."]
    for i, nt in enumerate(lista):
        ws.merge_cells(f"B{fila + 1 + i}:{MC}{fila + 1 + i}")
        _put(ws, f"B{fila + 1 + i}", nt, it=True, size=9, wrap=True)
        ancho = 22 + 15.5 * n + 18                       # caracteres de las celdas unidas
        ws.row_dimensions[fila + 1 + i].height = 13 * (-(-len(nt) * 1.1 // ancho)) + 4
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 22
    for i in range(max(n, len(anios))):
        ws.column_dimensions[CL(3 + i)].width = 15.5
    ws.column_dimensions[MC].width = 18
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ------------------------------------------------------------------- Gráfica
def hoja_grafica(wb, e, grafica: list, hojas_obj: dict, actual_h, ref: str = ""):
    """Como la de electricidad: tabla del coste mensual enlazada a las hojas (SUMIFS por fechas)
    y gráfica de líneas nativa con la marca de agua detrás."""
    from openpyxl.chart import LineChart, Reference
    from openpyxl.chart.layout import Layout, ManualLayout
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
    from analisis_ofertas.informe_pdf import COL_SERIES, GRANATE

    cm = rs.coste_mensual(e, grafica, nombre_oferta)
    series = cm["series"]
    meses = [d for _, _, d in cm["meses"]]
    ofertas = [o for o in grafica if o.calculable()]
    ws = wb.create_sheet(GRAF)
    ws.sheet_view.showGridLines = False
    n_col = 1 + len(series)
    _titulo(ws, 1, f"EVOLUCIÓN DEL COSTE MENSUAL · {e.cliente or ''}"
                   + (f" · Ref. {ref}" if ref else ""), 1, max(n_col, 9))
    _put(ws, "A2", "Coste mensual sin IVA de todos los suministros (energía, peajes y cargos, "
                   "cuota GTS y tasa CNMC, alquiler e Impuesto sobre Hidrocarburos). Cada oferta "
                   "llega hasta donde dura; el contrato actual se proyecta con sus precios. La "
                   "tabla enlaza con la hoja de cada oferta.", color="7F7F7F", size=9)
    anchos_car = [12] + [18] * max(len(series), 13)
    for i, w in enumerate(anchos_car):
        ws.column_dimensions[CL(1 + i)].width = w
    anchos_px = [int(w * 7 + 5) for w in anchos_car]
    alto_cm, ancho_cm = 14.0, min(sum(anchos_px) * 2.54 / 96, 32.0)
    filas_graf = int(alto_cm / 2.54 * 96 / 20) + 2
    f_tab = 4 + filas_graf
    _hdr(ws, f"A{f_tab}", "Mes")
    for j, sr in enumerate(series):
        _hdr(ws, f"{CL(2 + j)}{f_tab}", sr["nombre"], fill="minh" if sr["actual"] else "azul")
    ws.row_dimensions[f_tab].height = 32
    for k, desde in enumerate(meses):
        f = f_tab + 1 + k
        hasta = motor.sumar_meses(e.fecha_inicio, k + 1)
        _put(ws, f"A{f}", desde, "mmm-yy", al="center", borde=True)
        for j, sr in enumerate(series):
            if sr["valores"][k] is None:
                continue                          # celda vacía: la línea se corta
            h = actual_h if sr["actual"] else hojas_obj.get(id(ofertas[j - 1]))
            if h is None:
                valor = sr["valores"][k]
            else:
                f0, ft = h.tot["f0"], h.tot["ft"]
                q, CT = _q(h.nombre), CL(C_TOT)
                valor = (f"=SUMIFS({q}${CT}${f0}:${CT}${ft - 1},{q}$A${f0}:$A${ft - 1},"
                         f"\">=\"&DATE({desde.year},{desde.month},{desde.day}),"
                         f"{q}$B${f0}:$B${ft - 1},\"<=\"&DATE({hasta.year},{hasta.month},"
                         f"{hasta.day})" + ("" if sr["actual"] else
                                            f",{q}$I${f0}:$I${ft - 1},1") + ")")
            _put(ws, f"{CL(2 + j)}{f}", valor, EUR, borde=True, b=sr["actual"])
    f_fin = f_tab + len(meses)
    _put(ws, f"A{f_fin + 1}", "TOTAL", b=True, fill="tot", borde=True)
    for j in range(len(series)):
        col = CL(2 + j)
        _put(ws, f"{col}{f_fin + 1}", f"=SUM({col}{f_tab + 1}:{col}{f_fin})", EUR, b=True,
             fill="tot", borde=True)
    g = LineChart()
    g.title = None
    g.y_axis.title = None
    g.y_axis.number_format = '#,##0 "€"'
    g.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="D9D9D9"))
    valores = [v for sr in series for v in sr["valores"] if v is not None] or [0]
    margen = (max(valores) - min(valores)) * 0.1 or 1
    g.y_axis.scaling.min = max(0, round((min(valores) - margen) / 1000) * 1000)
    g.x_axis.number_format = "mmm-yy"
    g.x_axis.title = None
    n = len(meses)
    g.x_axis.tickLblSkip = 1 if n <= 13 else 2 if n <= 25 else 3
    g.x_axis.tickMarkSkip = 1
    g.y_axis.delete = False
    g.x_axis.delete = False
    g.legend.position = "r"
    g.legend.overlay = False
    g.plot_area.layout = Layout(manualLayout=ManualLayout(layoutTarget="inner", xMode="edge",
                                                          yMode="edge", x=0.07, y=0.05,
                                                          w=0.70, h=0.82))
    g.legend.layout = Layout(manualLayout=ManualLayout(xMode="edge", yMode="edge", x=0.79,
                                                       y=0.1, w=0.2, h=0.8))
    g.height, g.width = alto_cm, ancho_cm
    g.add_data(Reference(ws, min_col=2, max_col=n_col, min_row=f_tab, max_row=f_fin),
               titles_from_data=True)
    g.set_categories(Reference(ws, min_col=1, min_row=f_tab + 1, max_row=f_fin))
    otras = iter(COL_SERIES * 3)
    for j, sr in enumerate(series):
        color = (GRANATE if sr["actual"] else next(otras)).lstrip("#")
        linea = g.series[j].graphicalProperties.line
        linea.solidFill = color
        linea.width = 22000
        if sr["actual"]:
            linea.prstDash = "dash"
        g.series[j].smooth = False
        g.series[j].marker.symbol = "none"
    g.graphical_properties = GraphicalProperties(noFill=True, ln=LineProperties(noFill=True))
    g.plot_area.graphicalProperties = GraphicalProperties(noFill=True)
    g.anchor = "A4"
    if MARCA_GRAFICA.exists():
        img = XLImage(str(MARCA_GRAFICA))
        g_w, g_h = ancho_cm / 2.54 * 96, alto_cm / 2.54 * 96
        esc = min(g_w * 0.7 * 0.75 / img.width, g_h * 0.82 * 0.75 / img.height)
        w, h = img.width * esc, img.height * esc
        altos_px = [(ws.row_dimensions[i].height or 15) * 4 / 3 for i in range(1, 200)]
        x0 = g_w * (0.07 + 0.70 / 2) - w / 2
        y0 = g_h * (0.05 + 0.82 / 2) - h / 2 + sum(altos_px[:3])
        c0, o0 = _px_a_celda(x0, anchos_px)
        c1, o1 = _px_a_celda(x0 + w, anchos_px)
        r0, p0 = _px_a_celda(y0, altos_px)
        r1, p1 = _px_a_celda(y0 + h, altos_px)
        ancla = TwoCellAnchor(editAs="oneCell")
        ancla._from = AnchorMarker(col=c0, colOff=o0, row=r0, rowOff=p0)
        ancla.to = AnchorMarker(col=c1, colOff=o1, row=r1, rowOff=p1)
        img.anchor = ancla
        ws.add_image(img)
    ws.add_chart(g)
    return ws


# ------------------------------------------------------------------- libro
def excel(e: mo.EstudioGas, res: dict, ref: str = "", tecnico: dict = None,
          grafica: list = None, ronda: int = None, mejora: dict = None) -> bytes:
    """Excel de cálculo con fórmulas vivas (mismo resultado que el motor). grafica: ofertas
    (OfertaGas) de la hoja «Gráfica» (None: todas las del informe; []: sin gráfica)."""
    tecnico = tecnico or {}
    mo.aplicar_actual(e)
    ofertas = [r["objeto"] for r in res["ofertas"]]
    if grafica is None:
        grafica = list(ofertas)
    grafica = [o for o in grafica if any(o is x for x in ofertas)]
    est = e.fecha_inicio
    # fechas de inicio: la del estudio y las propias de las ofertas
    inicio_de = {id(o): (o.fecha_inicio or est) for o in ofertas}
    meses_de = {id(o): max(1, min(motor.MAX_MESES, int(o.duracion_meses or 12))) for o in ofertas}
    inicios = sorted({est} | set(inicio_de.values()))
    # contrato actual de cada fecha de inicio: hasta la oferta más larga (y la gráfica)
    n_graf = max([12] + [meses_de[id(o)] for o in grafica])
    cal_actual = {}
    for S in inicios:
        de_s = [o for o in ofertas if inicio_de[id(o)] == S]
        fin = max([motor.sumar_meses(S, max(12, meses_de[id(o)])) for o in de_s]
                  + [motor.sumar_meses(S, 12)] + ([motor.sumar_meses(est, n_graf)] if S == est else []))
        meses_s = (fin.year - S.year) * 12 + fin.month - S.month + (1 if fin.day > S.day else 0)
        cortes = {motor.sumar_meses(S, meses_de[id(o)]) for o in de_s}
        if S == est:
            cortes |= {motor.sumar_meses(est, k) for k in range(n_graf + 1)}
        cal_actual[S] = calendario(S, meses_s, cortes)
    cal_oferta = {id(o): calendario(inicio_de[id(o)], meses_de[id(o)]) for o in ofertas}
    wb = Workbook()
    wb.remove(wb.active)
    info = Info(wb, e, tecnico, ref)
    par = Parametros(wb, e, list(cal_actual.values()) + list(cal_oferta.values()),
                     rs.meses_ofertas(e, ofertas))
    usados = {RES.lower(), INFO.lower(), PAR.lower(), GRAF.lower()}
    a = e.actual or mo.contrato_actual_nuevo()
    actuales = {}
    for S in inicios:
        nombre = "Contrato actual" if S == est else f"Contrato actual {S:%d-%m-%y}"
        meses_s = len({(t["anio"], t["mes"]) for t in cal_actual[S]})
        actuales[S] = HojaOferta(
            wb, _nombre_hoja(nombre, usados), e, a, par, info, cal_actual[S], S,
            max(12, meses_s), es_actual=True,
            titulo=None if S == est else f"CONTRATO ACTUAL DESDE EL {S:%d/%m/%Y} (fechas de "
                                         f"las ofertas que empiezan ese día)")
    hojas, hojas_obj = {}, {}
    for r in res["ofertas"]:
        o = r["objeto"]
        S = inicio_de[id(o)]
        h = HojaOferta(wb, _nombre_hoja(nombre_oferta(o).replace(" · ", " "), usados), e, o,
                       par, info, cal_oferta[id(o)], S, meses_de[id(o)], actual=actuales[S])
        h.comparar_con_actual(actuales[S])
        hojas[r["n"]] = hojas_obj[id(o)] = h
    _resumen(wb, e, res, hojas, actuales[est], par, ref, ronda, mejora)
    if grafica:
        hoja_grafica(wb, e, grafica, hojas_obj, actuales[est], ref)
    orden = [RES, GRAF, INFO, PAR] + [h.nombre for h in actuales.values()] + \
        [h.nombre for h in hojas.values()]
    wb._sheets = [wb[n_] for n_ in orden if n_ in wb.sheetnames]
    salida = io.BytesIO()
    wb.save(salida)
    return salida.getvalue()
