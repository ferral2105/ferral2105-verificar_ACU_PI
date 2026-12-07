"""
Motor orquestador de revisión de Costos Unitarios de Proyectos de Inversión (PI).
Conecta la carga de la Base Oficial, la lectura del expediente técnico,
la comparación técnica conforme a SKILL.md y la generación de REPORTE_VERIFICACION_ACU.xlsx.
"""

from __future__ import annotations

import time
from datetime import datetime
from pathlib import Path
from typing import Any, BinaryIO

from comparador_acu import comparar_expediente_pi
from base_loader import cargar_base_oficial
from config import (
    ESTADO_CONFORME,
    ESTADO_OBSERVADA,
    ESTADO_PARTIDA_NO_IDENTIFICADA,
    ESTADO_PENDIENTE_REVISION,
    RUTA_REPORTE_DEFAULT,
    SEVERIDAD_ALTA,
    SEVERIDAD_BAJA,
    SEVERIDAD_CRITICA,
    SEVERIDAD_MEDIA,
    TOLERANCIAS_DEFAULT,
    ToleranciasPI,
)
from lector_excel import leer_expediente_pi
from generador_reporte import generar_reporte_pi_excel


def ejecutar_revision_pi(
    archivo_expediente: str | Path | bytes | BinaryIO,
    nombre_archivo: str | None = None,
    nombre_proyecto_manual: str = "",
    cui_manual: str = "",
    organismo_manual: str = "",
    ruta_base: str | Path | None = None,
    tolerancias: ToleranciasPI = TOLERANCIAS_DEFAULT,
    ruta_salida_reporte: str | Path | None = None,
    guardar_en_outputs: bool = True,
) -> dict[str, Any]:
    """Ejecuta la revisión completa de un expediente técnico PI en memoria."""
    inicio = time.perf_counter()

    base_oficial = cargar_base_oficial(ruta_base=ruta_base)

    nom_arch = nombre_archivo or (
        Path(archivo_expediente).name
        if isinstance(archivo_expediente, (str, Path))
        else getattr(archivo_expediente, "name", "EXPEDIENTE_PI.xlsx")
    )

    lectura = leer_expediente_pi(archivo_expediente, nombre_archivo=nom_arch)

    nombre_proyecto = (nombre_proyecto_manual or "").strip() or lectura.get("nombre_proyecto", "")
    cui = (cui_manual or "").strip() or lectura.get("cui", "")
    organismo = (organismo_manual or "").strip() or lectura.get("organismo_proponente", "")

    if not lectura["lectura_exitosa"]:
        duracion = round(time.perf_counter() - inicio, 3)
        return {
            "lectura_exitosa": False,
            "tipo_archivo": lectura.get("tipo_archivo", "NO_RECONOCIDO"),
            "resumen": {
                "nombre_proyecto": nombre_proyecto,
                "cui": cui,
                "organismo_proponente": organismo,
                "archivo_revisado": nom_arch,
                "fecha_revision": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
                "tiempo_procesamiento_seg": duracion,
                "version_base": base_oficial["config"].get("VERSION_BASE", "2.1"),
                "formato_detectado": lectura["formato_detectado"],
                "total_partidas_revisadas": 0,
            },
            "resultados_partidas": [],
            "diferencias": [],
            "bloques_visuales": [],
            "comparacion_visual_plana": [],
            "advertencias": lectura["advertencias"],
            "diagnostico_hojas": lectura["diagnostico_hojas"],
            "reporte_bytes": None,
        }

    comp = comparar_expediente_pi(
        partidas_exp=lectura["partidas"],
        base_oficial=base_oficial,
        tolerancias=tolerancias,
    )

    resultados_partidas = comp["resultados_partidas"]
    diferencias = comp["diferencias"]
    bloques_visuales = comp["bloques_visuales"]

    total_partidas = len(resultados_partidas)
    conformes = sum(1 for p in resultados_partidas if p["ESTADO"] == ESTADO_CONFORME)
    observadas = sum(1 for p in resultados_partidas if p["ESTADO"] == ESTADO_OBSERVADA)
    no_encontradas = sum(
        1 for p in resultados_partidas if p["ESTADO"] == ESTADO_PARTIDA_NO_IDENTIFICADA
    )
    pendientes = sum(1 for p in resultados_partidas if p["ESTADO"] == ESTADO_PENDIENTE_REVISION)

    obs_crit = sum(1 for d in diferencias if d["GRAVEDAD"] == SEVERIDAD_CRITICA)
    obs_alta = sum(1 for d in diferencias if d["GRAVEDAD"] == SEVERIDAD_ALTA)
    obs_media = sum(1 for d in diferencias if d["GRAVEDAD"] == SEVERIDAD_MEDIA)
    obs_baja = sum(1 for d in diferencias if d["GRAVEDAD"] == SEVERIDAD_BAJA)

    # Vista tabular plana para mostrar fácilmente en Streamlit
    comparacion_visual_plana: list[dict[str, Any]] = []
    for b in bloques_visuales:
        for fr in b["filas"]:
            comparacion_visual_plana.append(
                {
                    "Código": b["codigo_exp"],
                    "Partida Proyecto": b["nombre_exp"],
                    "Partida Base": b["nombre_base"],
                    "Recurso Proyecto": fr["rec_exp_nombre"],
                    "Und. Proy.": fr["rec_exp_unidad"],
                    "Cant. Proy.": fr["rec_exp_cantidad"],
                    "Recurso Base": fr["rec_base_nombre"],
                    "Und. Base": fr["rec_base_unidad"],
                    "Cant. Base": fr["rec_base_cantidad"],
                    "Estado": fr["estado"],
                    "Observación": fr["observacion"],
                }
            )

    duracion = round(time.perf_counter() - inicio, 3)
    m_rec = comp["metricas_recursos"]

    resumen = {
        "nombre_proyecto": nombre_proyecto,
        "cui": cui,
        "organismo_proponente": organismo,
        "archivo_revisado": nom_arch,
        "fecha_revision": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        "tiempo_procesamiento_seg": duracion,
        "version_base": base_oficial["config"].get("VERSION_BASE", "2.1"),
        "formato_detectado": lectura["formato_detectado"],
        "total_partidas_base": base_oficial["total_partidas"],
        "total_recursos_base": base_oficial["total_recursos"],
        "total_partidas_revisadas": total_partidas,
        "partidas_conformes": conformes,
        "partidas_observadas": observadas,
        "partidas_no_encontradas": no_encontradas,
        "partidas_pendientes": pendientes,
        "total_recursos_comparados": m_rec["total_recursos_comparados"],
        "recursos_observados": m_rec["recursos_observados"],
        "recursos_faltantes": m_rec["recursos_faltantes"],
        "recursos_adicionales": m_rec["recursos_adicionales"],
        "total_diferencias": len(diferencias),
        "obs_critica": obs_crit,
        "obs_alta": obs_alta,
        "obs_media": obs_media,
        "obs_baja": obs_baja,
    }

    resultado: dict[str, Any] = {
        "lectura_exitosa": True,
        "tipo_archivo": lectura["tipo_archivo"],
        "resumen": resumen,
        "resultados_partidas": resultados_partidas,
        "diferencias": diferencias,
        "bloques_visuales": bloques_visuales,
        "comparacion_visual_plana": comparacion_visual_plana,
        "advertencias": lectura["advertencias"],
        "diagnostico_hojas": lectura["diagnostico_hojas"],
    }

    ruta_destino = (
        Path(ruta_salida_reporte)
        if ruta_salida_reporte is not None
        else (RUTA_REPORTE_DEFAULT if guardar_en_outputs else None)
    )
    resultado["reporte_bytes"] = generar_reporte_pi_excel(
        resultado, ruta_salida=ruta_destino
    )
    resultado["ruta_reporte"] = str(ruta_destino) if ruta_destino else None
    return resultado
