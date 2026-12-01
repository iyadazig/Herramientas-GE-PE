# -*- coding: utf-8 -*-
"""
BORRADOR DEL CORREO AL CLIENTE CON LOS RESULTADOS DEL ANÁLISIS DE GAS
=====================================================================
Mismo formato que el de electricidad (analisis_ofertas.correo), con plantillas y reglas, sin
servicios de IA:
    1. Contrato actual (coste estimado del primer año)
    2. Resultados (tabla por modalidad y duración: 12 meses / más de 12 meses; coste medio anual
       de cada oferta frente al contrato actual en sus mismos meses)
    3. Conclusiones y 4. Recomendación (reglas)
    Notas (MIBGAS estimado con OMIP y conceptos incluidos) y adjuntos.
Las ofertas se nombran como en el PDF: nombre corto de la comercializadora, modalidad y
duración. borrador() da el asunto, el texto plano (para editarlo en la app) y el HTML. Sin
Streamlit.
"""

from xml.sax.saxutils import escape

from analisis_gas import informes as inf
from analisis_gas import modelo as mo
from analisis_gas import resultados as rs
from analisis_ofertas.informes import eur, pct

AZUL = "#1F4E79"


def _categoria(f: dict) -> str:
    plazo = "12 meses" if f["duracion"] <= 12 else "más de 12 meses"
    return f"{'Precio fijo' if f['tipo'] == 'Fija' else 'Indexado'} – {plazo}"


def _nombre(f: dict) -> str:
    """«REPSOL · Fijo · 12 meses» (y la ronda si no es la primera)."""
    o = f["objeto"]
    return f"{inf.nombre_informe(o)} · {f['duracion']} meses" + (
        f" ({f['ronda']}.ª ronda)" if f["ronda"] > 1 else "")


def _modalidad(f: dict) -> str:
    o = f["objeto"]
    return ("Fijo" if f["tipo"] == "Fija" else "Indexado MIBGAS") + " · " + o.resumen_peajes()


def _corto(f: dict) -> str:
    return f"{inf.corto(f['comercializadora']) or f['oferta']} a {f['duracion']} meses" + (
        f" ({f['ronda']}.ª ronda)" if f["ronda"] > 1 else "")


def conclusiones(filas: list) -> list:
    """Frases con las reglas sobre los resultados (en el periodo de cada oferta)."""
    salida = []
    con_dato = [f for f in filas if f["diferencia_periodo_pct"] is not None]
    mejoran = sorted((f for f in con_dato if f["diferencia_periodo_pct"] < 0),
                     key=lambda f: f["diferencia_periodo_pct"])
    if mejoran:
        nombres = [f"{_corto(f)} ({pct(f['diferencia_periodo_pct'])})" for f in mejoran]
        salida.append(("Mejoran el contrato actual: " if len(mejoran) > 1 else
                       "La única oferta que mejora el contrato actual es ") + ", ".join(nombres)
                      + ".")
    elif con_dato:
        salida.append("Ninguna oferta mejora el coste estimado del contrato actual en su mismo "
                      "periodo.")
    for tipo in ("Fija", "Indexada"):
        f = _mejor(filas, tipo)
        if f:
            salida.append(f"La mejor oferta {'a precio fijo' if tipo == 'Fija' else 'indexada'} "
                          f"frente al contrato actual es {_corto(f)}: "
                          f"{eur(f['media_periodo'])} €/año ({pct(f['diferencia_periodo_pct'])}).")
    cortas = [f for f in con_dato if f["tipo"] == "Fija" and f["duracion"] <= 12]
    if cortas and all(f["diferencia_periodo_pct"] > 0 for f in cortas):
        lo = min(f["diferencia_periodo_pct"] for f in cortas)
        hi = max(f["diferencia_periodo_pct"] for f in cortas)
        salida.append(f"Las ofertas a precio fijo de 12 meses encarecen el suministro entre un "
                      f"{lo * 100:.0f} % y un {hi * 100:.0f} %.")
    return salida


def _mejor(filas: list, tipo: str):
    de_tipo = [f for f in filas if f["tipo"] == tipo and f["diferencia_periodo_pct"] is not None]
    return min(de_tipo, key=lambda f: f["diferencia_periodo_pct"]) if de_tipo else None


def recomendacion(filas: list) -> list:
    salida = []
    fijo, idx = _mejor(filas, "Fija"), _mejor(filas, "Indexada")
    if fijo and fijo["diferencia_periodo_pct"] < 0:
        salida.append(f"Si priorizáis la estabilidad presupuestaria, la alternativa más interesante "
                      f"es el precio fijo con {_corto(fijo)}.")
    elif fijo:
        salida.append("No cerrar un precio fijo mientras MIBGAS cotice en los niveles actuales: "
                      "ninguna oferta a precio fijo mejora el contrato actual.")
    if idx:
        if idx["diferencia_periodo_pct"] < 0:
            salida.append(f"En el indexado a MIBGAS, la oferta de {_corto(idx)} mejora el contrato "
                          f"actual ({pct(idx['diferencia_periodo_pct'])}).")
        else:
            salida.append("En el indexado a MIBGAS, el contrato actual sigue siendo hoy la mejor "
                          "opción.")
    candidatas = sorted((f for f in filas if f["diferencia_periodo_pct"] is not None),
                        key=lambda f: f["diferencia_periodo_pct"])[:3]
    if candidatas:
        salida.append("Solicitar una nueva ronda a " + ", ".join(_corto(f) for f in candidatas)
                      + " para que mejoren precios y detallen sus condiciones contractuales.")
    return salida


def borrador(e: mo.EstudioGas, res: dict, ref: str = "",
             adjuntos=("resumen de ofertas", "relación de suministros")) -> dict:
    """{"asunto", "texto", "html"}."""
    filas = rs.comparativa(res)
    act = res.get("actual") or {}
    asunto = f"{e.cliente} – Resultados del estudio de ofertas de gas natural" + (
        f" (Ref. {ref})" if ref else "")
    inicio = (f", con inicio de suministro el {e.fecha_inicio:%d/%m/%Y}"
              if getattr(e, "fecha_inicio", None) else "")
    t = ["Buenos días:", "",
         f"Os enviamos los resultados del estudio de las ofertas de suministro de gas natural "
         f"recibidas para {e.cliente}{inicio}.", ""]
    h = [f"<p>Buenos días:</p><p>Os enviamos los resultados del estudio de las ofertas de "
         f"suministro de gas natural recibidas para <b>{escape(e.cliente or '')}</b>"
         f"{escape(inicio)}.</p>"]

    def seccion(n, titulo):
        t.extend([f"{n}. {titulo.upper()}", ""])
        h.append(f'<h3 style="font-size:12pt;color:{AZUL};margin:22px 0 6px 0;border-bottom:2px '
                 f'solid {AZUL};padding-bottom:3px;">{n}. {escape(titulo)}</h3>')

    n = 1
    if act.get("total") is not None:
        a = e.actual
        quien = ", ".join(x for x in ((a.comercializadora if a else ""),
                                      (a.modalidad_efectiva().lower() if a else "")) if x)
        seccion(n, "Contrato actual" + (f" ({quien})" if quien else ""))
        frase = (f"El coste estimado del contrato actual para el primer año es de "
                 f"{eur(act['total'])} €/año"
                 + (f" ({act['eur_mwh']:.2f} €/MWh)".replace(".", ",") if act.get("eur_mwh")
                    else "")
                 + ". Es el valor de referencia frente al que se comparan las ofertas.")
        t.extend([frase, ""])
        h.append(f"<p>{escape(frase)}</p>")
        n += 1
    seccion(n, "Resultados")
    n += 1
    cab = ["Oferta", "Modalidad", "Coste medio anual (€/año)",
           "Contrato actual en el mismo periodo (€/año)", "Diferencia vs contrato actual"]
    celda = "border:1px solid #9bb7d4;padding:5px 10px;"
    h.append('<table cellpadding="0" cellspacing="0" style="border-collapse:collapse;'
             'font-size:10pt;">')
    h.append("<tr>" + "".join(f'<th style="{celda}background:{AZUL};color:#fff;">{c}</th>'
                              for c in cab) + "</tr>")
    destacadas = {f["n"] for f in (_mejor(filas, "Fija"), _mejor(filas, "Indexada")) if f}
    for cat in sorted({_categoria(f) for f in filas},
                      key=lambda c: (not c.startswith("Precio"), "más" in c)):
        t.append(cat + ":")
        h.append(f'<tr><td colspan="5" style="{celda}background:#DDEBF7;font-weight:bold;">'
                 f"{escape(cat)}</td></tr>")
        for f in [f for f in filas if _categoria(f) == cat]:
            d = f["diferencia_periodo"]
            dif = (f"{'+' if d > 0 else '−'}{eur(abs(d))} € ({pct(f['diferencia_periodo_pct'])})"
                   if d is not None else "—")
            nombre = _nombre(f)
            t.append(f"  • {nombre} – {_modalidad(f)}: {eur(f['media_periodo'])} €/año frente a "
                     f"{eur(f['actual_periodo'])} €/año del contrato actual ({dif}).")
            color = "#00703C" if (f["diferencia_periodo_pct"] or 0) < 0 else "#C00000"
            fondo = "background:#E2EFDA;font-weight:bold;" if f["n"] in destacadas else ""
            h.append("<tr>" + f'<td style="{celda}font-weight:bold;">{escape(nombre)}</td>'
                     f'<td style="{celda}text-align:center;">{escape(_modalidad(f))}</td>'
                     f'<td style="{celda}text-align:right;{fondo}">{eur(f["media_periodo"])}</td>'
                     f'<td style="{celda}text-align:right;background:#FFFBEA;">'
                     f"{eur(f['actual_periodo'])}</td>"
                     f'<td style="{celda}text-align:right;white-space:nowrap;color:{color};">'
                     f"{escape(dif)}</td></tr>")
        t.append("")
    h.append("</table>")
    nota = ("Costes sin IVA. En las ofertas de más de 12 meses se muestra el coste medio anual "
            "durante su duración, comparado con el coste estimado del contrato actual en esos "
            "mismos meses.")
    t.extend([nota, ""])
    h.append(f'<p style="font-size:9pt;color:#7f7f7f;">{escape(nota)}</p>')
    for titulo, frases in (("Conclusiones", conclusiones(filas)),
                           ("Recomendación", recomendacion(filas))):
        if not frases:
            continue
        seccion(n, titulo)
        n += 1
        t.extend([f"  • {x}" for x in frases] + [""])
        h.append("<ul>" + "".join(f"<li>{escape(x)}</li>" for x in frases) + "</ul>")
    cm = rs.cuadro_mercado(e)
    if any(f["tipo"] == "Indexada" for f in filas):
        otras = inf.notas(e, cm["anios"], [cm["medias"][a] for a in cm["anios"]])[:2]
    else:
        otras = inf.notas(e, [], [])[1:2]
    t.extend(otras + [""])
    h.extend(f'<p style="font-size:9pt;color:#7f7f7f;">{escape(x)}</p>' for x in otras)
    if adjuntos:
        frase = "Adjuntamos el " + " y la ".join(adjuntos) + "."
        t.extend([frase, ""])
        h.append(f"<p>{escape(frase)}</p>")
    t.extend(["Quedamos a vuestra disposición para cualquier aclaración.", "", "Un saludo,"])
    h.append("<p>Quedamos a vuestra disposición para cualquier aclaración.</p><p>Un saludo,</p>")
    html = ('<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>'
            + escape(asunto) + '</title></head><body style="font-family:Calibri,Arial,sans-serif;'
            'font-size:11pt;color:#1f1f1f;line-height:1.45;"><div style="max-width:860px;">'
            + f'<p style="color:#7f7f7f;font-size:9.5pt;"><b>Asunto:</b> {escape(asunto)}</p>'
            + "".join(h) + "</div></body></html>")
    return {"asunto": asunto, "texto": "\n".join(t), "html": html}
