"""
Módulo de normalización de textos, unidades de medida y valores numéricos
para evitar falsas diferencias por tildes, mayúsculas, espacios o abreviaturas.
"""

from __future__ import annotations

import re
import unicodedata
from typing import Any

# Equivalencias comunes de unidades en expedientes técnicos (S10 / Llamkasun Perú)
MAPA_UNIDADES: dict[str, str] = {
    "M2": "m2",
    "M²": "m2",
    "METRO CUADRADO": "m2",
    "METROS CUADRADOS": "m2",
    "M3": "m3",
    "M³": "m3",
    "METRO CUBICO": "m3",
    "METROS CUBICOS": "m3",
    "M": "m",
    "ML": "m",
    "METRO": "m",
    "METROS": "m",
    "METRO LINEAL": "m",
    "KG": "kg",
    "KILOGRAMO": "kg",
    "KILOGRAMOS": "kg",
    "UND": "und",
    "UNID": "und",
    "UNIDAD": "und",
    "UNIDADES": "und",
    "PZA": "pza",
    "PIEZA": "pza",
    "GLB": "glb",
    "GLOBAL": "glb",
    "EST": "est",
    "HH": "hh",
    "H-H": "hh",
    "HORA HOMBRE": "hh",
    "HM": "hm",
    "H-M": "hm",
    "HORA MAQUINA": "hm",
    "HE": "he",
    "DIA": "dia",
    "DIAS": "dia",
    "MES": "mes",
    "BOL": "bol",
    "BOLSA": "bol",
    "BOLSAS": "bol",
    "GLN": "gln",
    "GAL": "gln",
    "GALON": "gln",
    "LT": "lt",
    "LITRO": "lt",
    "P2": "p2",
    "PIE2": "p2",
    "PIE CUADRADO": "p2",
    "PIES CUADRADOS": "p2",
    "JGO": "jgo",
    "JUEGO": "jgo",
    "PTO": "pto",
    "PUNTO": "pto",
    "CJA": "cja",
    "CAJA": "cja",
    "VAR": "var",
    "VARILLA": "var",
    "PLN": "pln",
    "PLANCHA": "pln",
    "RLL": "rll",
    "ROLLO": "rll",
    "PAR": "par",
    "%MO": "%mo",
    "% MO": "%mo",
    "% M.O.": "%mo",
    "%MT": "%mt",
    "%EQ": "%eq",
}


def quitar_tildes(texto: str) -> str:
    """Elimina marcas diacríticas manteniendo la Ñ/ñ si se desea o convirtiendo a ASCII."""
    nfkd = unicodedata.normalize("NFKD", texto)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def normalizar_texto(
    valor: Any,
    ignorar_tildes: bool = True,
    ignorar_mayusculas: bool = True,
    ignorar_espacios: bool = True,
) -> str:
    """Normaliza cadenas de texto para comparación robusta."""
    if valor is None:
        return ""
    texto = str(valor).strip()
    if not texto:
        return ""
    # Unificar comillas tipográficas y signos comunes
    texto = (
        texto.replace("“", '"')
        .replace("”", '"')
        .replace("’", "'")
        .replace("‘", "'")
        .replace("º", "°")
        .replace("N°", "N°")
    )
    if ignorar_tildes:
        texto = quitar_tildes(texto)
    if ignorar_mayusculas:
        texto = texto.upper()
    if ignorar_espacios:
        texto = re.sub(r"\s+", " ", texto).strip()
    return texto


def normalizar_codigo(valor: Any) -> str:
    """Normaliza códigos de partida (ej. '01.01.02 ' -> '01.01.02')."""
    if valor is None:
        return ""
    texto = str(valor).strip()
    texto = re.sub(r"\s+", "", texto)
    return texto.upper()


def normalizar_unidad(valor: Any) -> str:
    """Normaliza unidades de medida aplicando equivalencias estándar."""
    if valor is None:
        return ""
    limpio = quitar_tildes(str(valor)).strip().upper()
    limpio = re.sub(r"\s+", " ", limpio)
    if not limpio:
        return ""
    # Quitar "/DIA" si alguien pasó unidad de rendimiento aquí por error
    limpio_sin_punto = limpio.rstrip(".")
    if limpio_sin_punto in MAPA_UNIDADES:
        return MAPA_UNIDADES[limpio_sin_punto]
    if limpio in MAPA_UNIDADES:
        return MAPA_UNIDADES[limpio]
    return limpio_sin_punto.lower()


def normalizar_tipo_recurso(valor: Any) -> str:
    """Unifica las categorías de recursos a las 4 de la Base Oficial PI."""
    t = normalizar_texto(valor)
    if not t:
        return "Otros"
    if "MANO" in t or t in {"MO", "M.O.", "M.O"}:
        return "Mano de Obra"
    if "MATERIAL" in t or t in {"MAT", "MAT."}:
        return "Material"
    if "EQUIPO" in t or "HERRAMIENTA" in t or "MAQUINARIA" in t or t in {"EQ", "EQ."}:
        return "Equipo"
    if "SUBCONTRATO" in t or "SERVICIO" in t or t in {"SC", "S.C."}:
        return "Subcontrato"
    return "Otros"


def parse_numero(valor: Any) -> float | None:
    """Convierte valores numéricos o cadenas con formato peruano/S10 a float."""
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float)):
        if valor != valor:  # NaN
            return None
        return float(valor)
    texto = str(valor).strip()
    if not texto or texto in {"-", "--", "N/A", "S/N"}:
        return None
    texto = texto.replace("S/", "").replace("s/", "").replace("%", "").strip()
    # Manejo de separadores de miles y decimales
    if "," in texto and "." in texto:
        if texto.rfind(",") > texto.rfind("."):
            texto = texto.replace(".", "").replace(",", ".")
        else:
            texto = texto.replace(",", "")
    elif "," in texto:
        partes = texto.split(",")
        if len(partes[-1]) == 3 and len(partes[0]) >= 1:
            texto = texto.replace(",", "")
        else:
            texto = texto.replace(",", ".")
    match = re.search(r"-?\d+(?:\.\d+)?", texto)
    if not match:
        return None
    try:
        return float(match.group(0))
    except ValueError:
        return None

