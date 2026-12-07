"""
Cargador de la Base Oficial de ACU para Proyectos de Inversión (PI):
BASE_ACU_ESTRUCTURADA.xlsx (solo lectura, nunca se modifica).
"""

from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from typing import Any

import openpyxl

from config import BASE_OFICIAL_PATH
from normalizer import (
    normalizar_codigo,
    normalizar_texto,
    normalizar_tipo_recurso,
    normalizar_unidad,
    parse_numero,
)


def _leer_hoja_dicts(ws: Any) -> list[dict[str, Any]]:
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    headers = [str(h).strip() if h is not None else "" for h in rows[0]]
    resultado: list[dict[str, Any]] = []
    for row in rows[1:]:
        if not any(cell is not None and str(cell).strip() != "" for cell in row):
            continue
        item = {headers[i]: (row[i] if i < len(row) else None) for i in range(len(headers)) if headers[i]}
        resultado.append(item)
    return resultado


def _to_bool_si(valor: Any, default: bool = True) -> bool:
    if valor is None:
        return default
    return str(valor).strip().upper() in {"SI", "SÍ", "YES", "TRUE", "1"}


def cargar_base_oficial(ruta_base: str | Path | None = None) -> dict[str, Any]:
    """
    Lee BASE_ACU_ESTRUCTURADA.xlsx en modo solo lectura y construye índices
    en memoria para búsqueda rápida por ID, código, nombre normalizado y equivalencias.
    """
    ruta = Path(ruta_base) if ruta_base else BASE_OFICIAL_PATH
    if not ruta.exists():
        raise FileNotFoundError(f"No se encontró la Base Oficial PI en: {ruta}")

    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    try:
        hojas_requeridas = {"PARTIDAS", "RECURSOS", "DETALLE_ACU", "CONFIGURACION"}
        faltantes = hojas_requeridas - set(wb.sheetnames)
        if faltantes:
            raise ValueError(f"La Base Oficial no contiene las hojas requeridas: {sorted(faltantes)}")

        # 1. CONFIGURACION
        config_raw = _leer_hoja_dicts(wb["CONFIGURACION"])
        config: dict[str, Any] = {}
        for fila in config_raw:
            param = str(fila.get("PARAMETRO", "")).strip()
            val = fila.get("VALOR")
            if not param:
                continue
            if param.startswith(("IGNORAR_", "COMPARAR_")):
                config[param] = _to_bool_si(val, default=True)
            else:
                config[param] = val

        ign_tildes = config.get("IGNORAR_TILDES", True)
        ign_mayus = config.get("IGNORAR_MAYUSCULAS", True)
        ign_espacios = config.get("IGNORAR_ESPACIOS", True)

        # 2. PARTIDAS
        partidas_raw = _leer_hoja_dicts(wb["PARTIDAS"])
        partidas_por_id: dict[str, dict[str, Any]] = {}
        partidas_por_codigo: dict[str, list[dict[str, Any]]] = defaultdict(list)
        partidas_por_nombre_norm: dict[str, list[dict[str, Any]]] = defaultdict(list)

        for p in partidas_raw:
            if str(p.get("ACTIVO", "SI")).strip().upper() != "SI":
                continue
            id_p = str(p.get("ID_PARTIDA", "")).strip()
            if not id_p:
                continue
            codigo = normalizar_codigo(p.get("CODIGO"))
            nombre = str(p.get("NOMBRE_PARTIDA", "")).strip()
            nombre_norm = normalizar_texto(
                p.get("NOMBRE_NORMALIZADO") or nombre,
                ignorar_tildes=ign_tildes,
                ignorar_mayusculas=ign_mayus,
                ignorar_espacios=ign_espacios,
            )
            unidad = str(p.get("UNIDAD", "")).strip()
            unidad_norm = normalizar_unidad(unidad)
            rendimiento = parse_numero(p.get("RENDIMIENTO"))

            reg = {
                "ID_PARTIDA": id_p,
                "CODIGO": codigo,
                "NOMBRE_PARTIDA": nombre,
                "NOMBRE_NORMALIZADO": nombre_norm,
                "UNIDAD": unidad,
                "UNIDAD_NORM": unidad_norm,
                "RENDIMIENTO": rendimiento,
                "UNIDAD_RENDIMIENTO": str(p.get("UNIDAD_RENDIMIENTO") or "").strip(),
                "PARTICIPANTES": parse_numero(p.get("PARTICIPANTES")),
                "EQUIPO_MAQUINARIA": p.get("EQUIPO_MAQUINARIA"),
            }
            partidas_por_id[id_p] = reg
            if codigo:
                partidas_por_codigo[codigo].append(reg)
            if nombre_norm:
                partidas_por_nombre_norm[nombre_norm].append(reg)

        # 3. RECURSOS
        recursos_raw = _leer_hoja_dicts(wb["RECURSOS"])
        recursos_por_id: dict[str, dict[str, Any]] = {}
        for r in recursos_raw:
            if str(r.get("ACTIVO", "SI")).strip().upper() != "SI":
                continue
            id_r = str(r.get("ID_RECURSO", "")).strip()
            if not id_r:
                continue
            nombre_r = str(r.get("NOMBRE_RECURSO", "")).strip()
            nombre_r_norm = normalizar_texto(
                r.get("NOMBRE_NORMALIZADO") or nombre_r,
                ignorar_tildes=ign_tildes,
                ignorar_mayusculas=ign_mayus,
                ignorar_espacios=ign_espacios,
            )
            recursos_por_id[id_r] = {
                "ID_RECURSO": id_r,
                "TIPO": normalizar_tipo_recurso(r.get("TIPO")),
                "NOMBRE_RECURSO": nombre_r,
                "NOMBRE_NORMALIZADO": nombre_r_norm,
                "FAMILIA": r.get("FAMILIA"),
            }

        # 4. DETALLE_ACU
        detalle_raw = _leer_hoja_dicts(wb["DETALLE_ACU"])
        detalle_por_partida: dict[str, list[dict[str, Any]]] = defaultdict(list)
        total_relaciones = 0
        for d in detalle_raw:
            id_p = str(d.get("ID_PARTIDA", "")).strip()
            if not id_p or id_p not in partidas_por_id:
                continue
            id_r = str(d.get("ID_RECURSO", "")).strip()
            nom_r = str(d.get("NOMBRE_RECURSO", "")).strip()
            nom_r_norm = (
                recursos_por_id[id_r]["NOMBRE_NORMALIZADO"]
                if id_r in recursos_por_id
                else normalizar_texto(
                    nom_r,
                    ignorar_tildes=ign_tildes,
                    ignorar_mayusculas=ign_mayus,
                    ignorar_espacios=ign_espacios,
                )
            )
            unidad_r = str(d.get("UNIDAD") or "").strip()
            reg_d = {
                "ID_PARTIDA": id_p,
                "ORDEN": int(parse_numero(d.get("ORDEN")) or 0),
                "ID_RECURSO": id_r,
                "TIPO": normalizar_tipo_recurso(d.get("TIPO")),
                "NOMBRE_RECURSO": nom_r,
                "NOMBRE_NORMALIZADO": nom_r_norm,
                "UNIDAD": unidad_r,
                "UNIDAD_NORM": normalizar_unidad(unidad_r),
                "CUADRILLA": parse_numero(d.get("CUADRILLA")),
                "CANTIDAD": parse_numero(d.get("CANTIDAD")),
                "OBSERVACION": d.get("OBSERVACION"),
            }
            detalle_por_partida[id_p].append(reg_d)
            total_relaciones += 1

        for id_p in detalle_por_partida:
            detalle_por_partida[id_p].sort(key=lambda x: x["ORDEN"])

        # 5. EQUIVALENCIAS (opcional)
        equivalencias: dict[str, str] = {}
        if "EQUIVALENCIAS" in wb.sheetnames:
            for eq in _leer_hoja_dicts(wb["EQUIVALENCIAS"]):
                np_key = normalizar_texto(
                    eq.get("NOMBRE_PROYECTO"),
                    ignorar_tildes=ign_tildes,
                    ignorar_mayusculas=ign_mayus,
                    ignorar_espacios=ign_espacios,
                )
                no_val = normalizar_texto(
                    eq.get("NOMBRE_OFICIAL"),
                    ignorar_tildes=ign_tildes,
                    ignorar_mayusculas=ign_mayus,
                    ignorar_espacios=ign_espacios,
                )
                if np_key and no_val:
                    equivalencias[np_key] = no_val

        return {
            "ruta_base": str(ruta),
            "config": config,
            "total_partidas": len(partidas_por_id),
            "total_recursos": len(recursos_por_id),
            "total_relaciones": total_relaciones,
            "partidas_por_id": partidas_por_id,
            "partidas_por_codigo": dict(partidas_por_codigo),
            "partidas_por_nombre_norm": dict(partidas_por_nombre_norm),
            "recursos_por_id": recursos_por_id,
            "detalle_por_partida": dict(detalle_por_partida),
            "equivalencias": equivalencias,
        }
    finally:
        wb.close()

