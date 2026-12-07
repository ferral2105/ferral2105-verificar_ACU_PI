"""
Configuración centralizada del Sistema de Revisión de Costos Unitarios
de Proyectos de Inversión (PI) — Programa Llamkasun Perú.

Reglas y criterios conforme a SKILL.md.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
OUTPUTS_DIR = BASE_DIR / "outputs"
TEMPLATES_DIR = BASE_DIR / "templates"
ASSETS_DIR = BASE_DIR / "assets"

BASE_OFICIAL_PATH = DATA_DIR / "BASE_ACU_ESTRUCTURADA.xlsx"

NOMBRE_SISTEMA = "REVISIÓN DE LOS COSTOS UNITARIOS DE PROYECTOS DE INVERSIÓN"
NOMBRE_REPORTE_SALIDA = "REPORTE_VERIFICACION_ACU.xlsx"
RUTA_REPORTE_DEFAULT = OUTPUTS_DIR / NOMBRE_REPORTE_SALIDA


@dataclass(frozen=True)
class ToleranciasPI:
    cantidad: float = 0.0001
    cuadrilla: float = 0.0001
    rendimiento: float = 0.0001
    monetaria: float = 0.01


TOLERANCIAS_DEFAULT = ToleranciasPI()

# Umbrales de emparejamiento
UMBRAL_SIMILITUD_PARTIDA_ALTA = 0.88
UMBRAL_SIMILITUD_PARTIDA_MIN = 0.80
UMBRAL_SIMILITUD_CODIGO_NOMBRE = 0.65
UMBRAL_SIMILITUD_RECURSO = 0.86

# Estados de clasificación PI (unificados para todos los módulos)
ESTADO_CONFORME = "CONFORME"
ESTADO_DIFERENCIA = "DIFERENCIA"
ESTADO_RECURSO_FALTANTE = "RECURSO FALTANTE"
ESTADO_RECURSO_ADICIONAL = "RECURSO ADICIONAL"
ESTADO_PARTIDA_NO_IDENTIFICADA = "PARTIDA NO IDENTIFICADA"
ESTADO_PENDIENTE_REVISION = "PENDIENTE DE REVISIÓN"

# Estado agregado de partida en hoja RESUMEN (conforme a REPORTE_VERIFICACION_ACU(5).xlsx)
ESTADO_OBSERVADA = "OBSERVADA"

# Severidades conforme a SKILL.md
SEVERIDAD_CRITICA = "CRÍTICA"
SEVERIDAD_ALTA = "ALTA"
SEVERIDAD_MEDIA = "MEDIA"
SEVERIDAD_BAJA = "BAJA"

# Textos estandarizados de observaciones conforme a SKILL.md
OBS_TEXTOS = {
    "NOMBRE_PARTIDA": "La denominación de la partida difiere de la Base Oficial.",
    "UNIDAD_PARTIDA": "La unidad de medida difiere de la Base Oficial.",
    "RENDIMIENTO": "El rendimiento de la partida difiere de la Base Oficial.",
    "RENDIMIENTO_FALTANTE": "No se especificó rendimiento en el ACU del proyecto.",
    "UNIDAD_RECURSO": "La unidad de medida del recurso difiere respecto a la Base Oficial.",
    "CANTIDAD_RECURSO": "La cantidad del recurso difiere respecto a la Base Oficial.",
    "CUADRILLA_RECURSO": "La cuadrilla difiere respecto a la Base Oficial.",
    "RECURSO_FALTANTE": "El recurso existe en la Base Oficial y no fue considerado en el proyecto.",
    "RECURSO_ADICIONAL": "El proyecto incorpora un recurso no contemplado en la Base Oficial.",
    "RECURSO_DUPLICADO": "El recurso figura duplicado dentro del mismo ACU presentado.",
    "PARTIDA_NO_ENCONTRADA": "La partida no existe en la Base Oficial.",
    "PARTIDA_AMBIGUA": "Existen múltiples coincidencias posibles en la Base Oficial; requiere revisión del especialista.",
}
