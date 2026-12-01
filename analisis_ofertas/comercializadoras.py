# -*- coding: utf-8 -*-
"""Comercializadoras que se pueden elegir en las ofertas del análisis (lista de GE&PE).
Para añadir una, escribirla aquí: el desplegable sale ordenado alfabéticamente."""

import unicodedata

LISTA = """
ACCIONA GREEN ENERGY DEVELOPMENTS SL
ARACAN
AXPO IBERIA S.L.
BASER COMERCIALIZADORA DE REFERENCIA, S.A.
BON PREU, SAU
CEPSA GAS Y ELECTRICIDAD, S.A.U.
CHC ENERGIA
CIDE HCENERGÍA S.A.U.
COMERCIALIZADORA ELECTRICA DE CÁDIZ, S.A.U.
COMERCIALIZADORA REGULADA GAS & POWER, S.A.
CURENERGÍA COMERCIALIZADOR DE ÚLTIMO RECURSO, S.A.U.
DISA ENERGY S.L.U.
EDP CLIENTES SAU
ELECTRICIDAD ELEIA S.L.
ENDESA ENERGÍA, S.A.U.
ENERGÍA CEUTA XXI COMERCIALIZADORA DE REFERENCIA, S.A.
ENERGÍA XXI COMERCIALIZADORA DE REFERENCIA, S.L.U.
ENEX SOCIAL ENERGY, S.L.
ENI PLENITUDE IBERIA, S.L.
FACTOR ENERGÍA, S.A.
FERROVIAL
FENIE ENERGÍA, S.A.
FORTIA ENERGIA, S.L.
GAS NATURAL COMERCIALIZADORA, S.A. (NATURGY)
GESTERNOVA, S.A.
GREENING SMART ENERGY, S.L.
HOLALUZ-CLIDOM, S.A.
IBERDROLA CLIENTES, S.A.U.
LOGOS ENERGIA
LIQUID NATURAL GAZ SL. (HAM)
METHANE LOGISTICS, S.L.
TOTAL ENERGIES
NATURGY IBERIA, S.A.
NATURGY CLIENTES, S.A.U
NATURGY CLIENTES EMPRESAS, S.A.U.
NEXUS ENERGÍA
OCTOPUS ENERGY ESPAÑA, S.L.U.
LUZIA ENERGÍA, S.L.
REPSOL COMERCIALIZADORA DE ELECTRICIDAD Y GAS, S.L.U.
RÉGSITI COMERCIALIZADORA REGULADA, S.L.U.
SOM ENERGIA, SCCL
TERAMELCOR, S.L.
ALDRO ENERGÍA Y SOLUCIONES, S.L.U.
AUDAX ENERGÍA, S.A.
AUDAX RENOVABLES, S.A.
INTELIGENCIA PARA EL AHORRO ENERGÉTICO S.L.
AURA ENERGÍA, S.L.
SUCA, S.C.A.
CATENERGÍA, S.L.U.
ENÉRGYA VM GESTIÓN DE ENERGÍA, S.L.U.
GALP ENERGÍA ESPAÑA, S.A.U.
FOENER ENERGÍA, S.L.
HIDROCARBUROS ALHAURIN S.L.
ENERGYASSET COMERCIALIZADORA DE ENERGÍA S.L.
UNIELECTRICA ENERGIA, S.A.
GANA ENERGÍA
COX ENERGÍA COMERCIALIZADORA ESPAÑA, S.L.U.
"""


def _orden(nombre: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", nombre)
                   if not unicodedata.combining(c)).upper()


COMERCIALIZADORAS = sorted({n.strip() for n in LISTA.splitlines() if n.strip()}, key=_orden)


def opciones(actual: str = "") -> list:
    """Opciones del desplegable: vacío, la lista y, si la oferta tiene otra (guardada antes),
    también esa."""
    extra = [actual] if actual and actual not in COMERCIALIZADORAS else []
    return [""] + extra + COMERCIALIZADORAS


# Nombre corto de cada comercializadora para los informes (cabeceras del PDF y del Excel, que
# tienen poco sitio). Pendiente de que GE&PE lo revise: para cambiar uno, cambiarlo aquí.
CORTOS = {
    "ACCIONA GREEN ENERGY DEVELOPMENTS SL": "ACCIONA",
    "ALDRO ENERGÍA Y SOLUCIONES, S.L.U.": "ALDRO",
    "ARACAN": "ARACAN",
    "AUDAX ENERGÍA, S.A.": "AUDAX",
    "AUDAX RENOVABLES, S.A.": "AUDAX",
    "AURA ENERGÍA, S.L.": "AURA",
    "AXPO IBERIA S.L.": "AXPO",
    "BASER COMERCIALIZADORA DE REFERENCIA, S.A.": "BASER",
    "BON PREU, SAU": "BON PREU",
    "CATENERGÍA, S.L.U.": "CATENERGÍA",
    "CEPSA GAS Y ELECTRICIDAD, S.A.U.": "CEPSA",
    "CHC ENERGIA": "CHC",
    "CIDE HCENERGÍA S.A.U.": "CIDE",
    "COMERCIALIZADORA ELECTRICA DE CÁDIZ, S.A.U.": "ELÉCTRICA DE CÁDIZ",
    "COMERCIALIZADORA REGULADA GAS & POWER, S.A.": "GAS & POWER",
    "COX ENERGÍA COMERCIALIZADORA ESPAÑA, S.L.U.": "COX",
    "CURENERGÍA COMERCIALIZADOR DE ÚLTIMO RECURSO, S.A.U.": "CURENERGÍA",
    "DISA ENERGY S.L.U.": "DISA",
    "EDP CLIENTES SAU": "EDP",
    "ELECTRICIDAD ELEIA S.L.": "ELEIA",
    "ENDESA ENERGÍA, S.A.U.": "ENDESA",
    "ENERGYASSET COMERCIALIZADORA DE ENERGÍA S.L.": "ENERGYASSET",
    "ENERGÍA CEUTA XXI COMERCIALIZADORA DE REFERENCIA, S.A.": "ENERGÍA CEUTA XXI",
    "ENERGÍA XXI COMERCIALIZADORA DE REFERENCIA, S.L.U.": "ENERGÍA XXI",
    "ENEX SOCIAL ENERGY, S.L.": "ENEX",
    "ENI PLENITUDE IBERIA, S.L.": "PLENITUDE",
    "ENÉRGYA VM GESTIÓN DE ENERGÍA, S.L.U.": "ENÉRGYA VM",
    "FACTOR ENERGÍA, S.A.": "FACTOR ENERGÍA",
    "FENIE ENERGÍA, S.A.": "FENIE",
    "FERROVIAL": "FERROVIAL",
    "FOENER ENERGÍA, S.L.": "FOENER",
    "FORTIA ENERGIA, S.L.": "FORTIA",
    "GALP ENERGÍA ESPAÑA, S.A.U.": "GALP",
    "GANA ENERGÍA": "GANA ENERGÍA",
    "GAS NATURAL COMERCIALIZADORA, S.A. (NATURGY)": "NATURGY",
    "GESTERNOVA, S.A.": "GESTERNOVA",
    "GREENING SMART ENERGY, S.L.": "GREENING",
    "HIDROCARBUROS ALHAURIN S.L.": "H. ALHAURÍN",
    "HOLALUZ-CLIDOM, S.A.": "HOLALUZ",
    "IBERDROLA CLIENTES, S.A.U.": "IBERDROLA",
    "INTELIGENCIA PARA EL AHORRO ENERGÉTICO S.L.": "IAE",
    "LIQUID NATURAL GAZ SL. (HAM)": "HAM",
    "LOGOS ENERGIA": "LOGOS",
    "LUZIA ENERGÍA, S.L.": "LUZIA",
    "METHANE LOGISTICS, S.L.": "METHANE LOGISTICS",
    "NATURGY CLIENTES EMPRESAS, S.A.U.": "NATURGY",
    "NATURGY CLIENTES, S.A.U": "NATURGY",
    "NATURGY IBERIA, S.A.": "NATURGY",
    "NEXUS ENERGÍA": "NEXUS",
    "OCTOPUS ENERGY ESPAÑA, S.L.U.": "OCTOPUS",
    "REPSOL COMERCIALIZADORA DE ELECTRICIDAD Y GAS, S.L.U.": "REPSOL",
    "RÉGSITI COMERCIALIZADORA REGULADA, S.L.U.": "RÉGSITI",
    "SOM ENERGIA, SCCL": "SOM ENERGIA",
    "SUCA, S.C.A.": "SUCA",
    "TERAMELCOR, S.L.": "TERAMELCOR",
    "TOTAL ENERGIES": "TOTAL",
    "UNIELECTRICA ENERGIA, S.A.": "UNIELÉCTRICA",
}


def corto(nombre: str) -> str:
    """Nombre corto de la comercializadora para los informes. Una que no esté en la lista (p.
    ej. escrita a mano en un análisis antiguo): entera si es corta (hasta 18 letras) y, si no,
    su primera palabra sin comas, en mayúsculas."""
    nombre = (nombre or "").strip()
    if nombre in CORTOS:
        return CORTOS[nombre]
    clave = _orden(nombre)
    for largo, c in CORTOS.items():
        if _orden(largo) == clave:
            return c
    if len(nombre) <= 18:
        return nombre
    base = nombre.split(" ")[0].replace(",", "").upper() if nombre else ""
    return "TOTAL" if base == "TOTALENERGIES" else base


# Modalidad abreviada en el nombre de las ofertas de los informes.
MODALIDAD_CORTA = {"Fijo": "Fijo", "Indexado Pass-Pool": "index. PP",
                   "Indexado Pass-Through": "index. PT", "Indexado MIBGAS": "index. MIBGAS"}


def nombre_informe(comercializadora: str, modalidad: str, meses=None, ronda=1,
                   nombre: str = "") -> str:
    """Nombre de una oferta en el PDF, el Excel y la gráfica (electricidad y gas): nombre corto
    de la comercializadora · modalidad (Fijo, index. PP, index. PT, index. MIBGAS) · duración
    («ENDESA · index. PP · 24M»). Sin meses (contrato actual), sin duración. Desde la 2.ª
    ronda, «· R2». Sin comercializadora, el nombre escrito en la oferta."""
    partes = [corto(comercializadora) or (nombre or "").strip() or "Oferta",
              MODALIDAD_CORTA.get(modalidad, modalidad or "")]
    if meses:
        partes.append(f"{int(meses)}M")
    texto = " · ".join(p for p in partes if p)
    return texto + (f" · R{int(ronda)}" if ronda and int(ronda) > 1 else "")
