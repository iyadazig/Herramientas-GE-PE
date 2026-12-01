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
    """(fórmula de la energía, fórmula del coste, leyenda) en LaTeX."""
    c = o.comun()
    ley = []
    unidad = c["unidad"] or "€/MWh"
    desc = c["descuento"] or 0.0
    mult = c["multiplicador"] or 1.0
    menos_d = ("-" + _n(desc, 4)) if desc else ""
    por_m = (r"\times " + _n(mult, 4)) if abs(mult - 1) > 1e-9 else ""
    a_mwh = {"€/MWh": "", "€/kWh": r"\times 1000", "c€/kWh": r"\times 10"}.get(unidad, "")
    if o.modalidad_efectiva() == mo.FIJO:
        energia = (r"\left(" + _t("Precio fijo") + r"_{\text{año}}" + menos_d + r"\right)"
                   if desc else _t("Precio fijo") + r"_{\text{año}}") + a_mwh + por_m
        ley.append(f"Precio fijo: el de cada año de contrato de su tarifa (tabla de precios, en "
                   f"{unidad}; un año vacío toma el del año anterior).")
    else:
        con_cob = not o.es_actual and any((x or (0, 0))[0] for x in o.coberturas or [])
        mercado = (r"\left[(1-" + _t("Cob") + r")\times " + _t("MIBGAS") + "+" + _t("Cob")
                   + r"\times " + _t("P. cierre") + r"\right]") if con_cob else _t("MIBGAS")
        coef = _t("Coef.") + por_m + r"\times " + mercado
        spread = (r"\left(" + _t("Spread") + r"_{\text{año}}" + menos_d + r"\right)"
                  if desc else _t("Spread") + r"_{\text{año}}") + a_mwh + por_m
        energia = coef + "+" + spread
        ley.append("MIBGAS: precio previsto de cada mes (sección 3, OMIP gas natural PVB-ES); el "
                   f"coeficiente y el spread, los de su tarifa (spread en {unidad}).")
        if con_cob:
            ley.append("Cob y P. cierre: parte del consumo cubierta y su precio cerrado en cada "
                       "año de contrato (pestaña Coberturas).")
    if desc:
        ley.append(f"Descuento: {_n(desc, 4).replace('{,}', ',')} {unidad} sobre el precio.")
    if por_m:
        ley.append("Multiplicador: sobre toda la energía (mermas, 1,015…).")
    terminos = [_t("Energía") + r"\times " + _t("Consumo")]
    modo_tv = c["tv_modo"]
    if modo_tv == "Regulado":
        terminos.append(_t("Peaje variable regulado") + r"\times " + _t("Consumo"))
    elif modo_tv == "Ofertado":
        terminos.append(_t("TV ofertado") + r"\times " + _t("Consumo"))
    else:
        ley.append("Término variable de los peajes: incluido en el precio de la energía.")
    terminos.append(_t("Otros variables") + r"\times " + _t("Consumo"))
    terminos.append(_t("Término fijo regulado") if c["tf_modo"] == "Regulado"
                    else _t("TF ofertado"))
    if c["tf_modo"] == "Regulado":
        ley.append("Término fijo regulado: peajes y cargo de su tarifa, por cliente o por "
                   "capacidad (× Qd con telemedida y en la RL.7), por año de gas.")
    terminos.append(_t("Fee"))
    if c["gts_cnmc_aparte"]:
        terminos.append(_t("Cuota GTS") + "+" + _t("Tasa CNMC"))
        ley.append("Cuota GTS y tasa CNMC: aparte, sobre los peajes regulados.")
    terminos += [_t("Alquiler"), _t("IEH")]
    coste = _t("Coste") + "=" + "+".join(terminos)
    return _t("Energía (€/MWh)") + "=" + energia, coste, ley
