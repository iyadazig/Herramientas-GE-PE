# -*- coding: utf-8 -*-
"""
FÓRMULA DE UNA OFERTA DE GAS (y del contrato actual) en LaTeX, como la de electricidad
(analisis_ofertas.ayudas.formula_latex), igual que la calcula el motor de gas:
    Coste = Energía × Consumo + Término variable + Otros × Consumo + Término fijo + Fee
            + Cuota GTS + Tasa CNMC + Alquiler + Impuesto sobre Hidrocarburos
    Energía (€/MWh): fijo = (P_año − D) × u × m;
                     indexado = c × m × [(1 − Cob) × MIBGAS + Cob × P_cierre] + (S_año − D) × u × m
Sin Streamlit.
"""

from analisis_gas import modelo as mo
from analisis_ofertas.ayudas import _n, _t


def formula_latex(o: mo.OfertaGas):
    """(fórmula de la energía, fórmula del coste, leyenda) en LaTeX, con símbolos cortos para
    que quepan en el recuadro; la leyenda dice qué es cada uno."""
    c = o.comun()
    ley = []
    unidad = c["unidad"] or "€/MWh"
    desc = c["descuento"] or 0.0
    mult = c["multiplicador"] or 1.0
    menos_d = ("-" + _t("D")) if desc else ""
    por_m = (r"\times " + _t("m")) if abs(mult - 1) > 1e-9 else ""
    a_mwh = {"€/MWh": "", "€/kWh": r"\times 1000", "c€/kWh": r"\times 10"}.get(unidad, "")
    if o.modalidad_efectiva() == mo.FIJO:
        base = _t("P") + r"_{\text{año}}" + menos_d
        energia = (r"\left(" + base + r"\right)" if desc else base) + a_mwh + por_m
        ley.append(f"P año: precio fijo de cada año de contrato de su tarifa (tabla de precios, en "
                   f"{unidad}; un año vacío toma el del año anterior).")
    else:
        con_cob = not o.es_actual and any((x or (0, 0))[0] for x in o.coberturas or [])
        mercado = (r"\left[(1-" + _t("Cob") + r")\," + _t("MIBGAS") + "+" + _t("Cob")
                   + r"\," + _t("Pc") + r"\right]") if con_cob else _t("MIBGAS")
        base = _t("S") + r"_{\text{año}}" + menos_d
        energia = (_t("c") + por_m + r"\times " + mercado + "+"
                   + (r"\left(" + base + r"\right)" if desc else base) + a_mwh + por_m)
        ley.append("MIBGAS: precio previsto de cada mes (sección 3, OMIP gas natural PVB-ES). "
                   f"c: coeficiente; S año: spread de cada año de contrato ({unidad}); los de "
                   "su tarifa.")
        if con_cob:
            ley.append("Cob y Pc: parte del consumo cubierta y su precio cerrado en cada año de "
                       "contrato (pestaña Coberturas).")
    if desc:
        ley.append(f"D: descuento de {_n(desc, 4).replace('{,}', ',')} {unidad} sobre el precio.")
    if por_m:
        ley.append(f"m: multiplicador {_n(mult, 4).replace('{,}', ',')} sobre toda la energía "
                   "(mermas, 1,015…).")
    if a_mwh:
        ley.append(f"{'× 1000' if unidad == '€/kWh' else '× 10'}: paso de {unidad} a €/MWh.")
    variables = [_t("E")]
    modo_tv = c["tv_modo"]
    if modo_tv == "Regulado":
        variables.append(_t("TV"))
        ley.append("TV: término variable regulado (peaje y cargo) de su tarifa.")
    elif modo_tv == "Ofertado":
        variables.append(_t("TV"))
        ley.append("TV: término variable ofertado (tabla de precios).")
    else:
        ley.append("Término variable de los peajes: incluido en el precio de la energía.")
    variables.append(_t("O"))
    ley.append("E: precio de la energía. O: otros variables. Q: consumo (MWh).")
    terminos = [r"\left(" + "+".join(variables) + r"\right)\times " + _t("Q"), _t("TF")]
    if c["tf_modo"] == "Regulado":
        ley.append("TF: término fijo regulado, peajes y cargo de su tarifa, por cliente o por "
                   "capacidad (× Qd con telemedida y en la RL.7), por año de gas.")
    else:
        ley.append("TF: término fijo ofertado (tabla de precios, €/año).")
    terminos.append(_t("Fee"))
    if c["gts_cnmc_aparte"]:
        terminos.append(_t("GTS") + "+" + _t("CNMC"))
        ley.append("GTS y CNMC: cuota GTS y tasa CNMC, aparte, sobre los peajes regulados.")
    terminos += [_t("Alq"), _t("IEH")]
    # en dos renglones: la energía y el término fijo arriba; lo demás debajo, para que quepa
    arriba, abajo = terminos[:3], terminos[3:]
    ley.append("Fee: cuota fija de la oferta. Alq: alquiler del contador. IEH: Impuesto sobre "
               "Hidrocarburos.")
    coste = (r"\begin{aligned}" + _t("Coste") + "&=" + "+".join(arriba) + r"\\"
             + "&+" + "+".join(abajo) + r"\end{aligned}")
    return _t("E") + "=" + energia, coste, ley
