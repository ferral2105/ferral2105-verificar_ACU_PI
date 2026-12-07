"""
Lector robusto de expedientes técnicos de Proyectos de Inversión (PI) en Excel (.xlsx y .xls).
Extrae metadatos del proyecto (Nombre, CUI), partidas, rendimientos, bloques de recursos
(Mano de Obra, Materiales, Equipos y Herramientas, Subcontratos, Otros), precios unitarios,
parciales y costo unitario, sin modificar los archivos originales.
"""

from __future__ import annotations

import io
import re
from pathlib import Path
from typing import Any, BinaryIO

import openpyxl

from normalizer import (
    normalizar_codigo,
    normalizar_texto,
    normalizar_tipo_recurso,
    normalizar_unidad,
    parse_numero,
)

# Patrón flexible para códigos de partida: 01.01, 01.01.01, 02.03.04.01, OE.1.1.2, etc.
RE_CODIGO_PARTIDA = re.compile(r"^(?:[A-Z]{1,4}\.)?\d{1,3}(?:\.\d{1,3}){1,5}$")
RE_CUI = re.compile(r"\b(\d{6,8})\b")

# Palabras clave que indican fin de bloque o fila de resumen (no son recursos)
PALABRAS_SUBTOTAL = {
    "SUBTOTAL",
    "SUB TOTAL",
    "SUB-TOTAL",
    "TOTAL",
    "COSTO UNITARIO",
    "COSTO DIRECTO",
    "TOTAL MANO DE OBRA",
    "TOTAL MATERIALES",
    "TOTAL EQUIPOS",
    "TOTAL SUBCONTRATOS",
}


def _cargar_hojas_excel(
    archivo: str | Path | bytes | BinaryIO, nombre_archivo: str
) -> list[tuple[str, list[list[Any]]]]:
    """Lee todas las hojas de un .xlsx o .xls en memoria como listas de filas."""
    ext = Path(nombre_archivo).suffix.lower()
    if isinstance(archivo, (str, Path)):
        raw_bytes = Path(archivo).read_bytes()
    elif isinstance(archivo, bytes):
        raw_bytes = archivo
    else:
        raw_bytes = archivo.read()

    hojas: list[tuple[str, list[list[Any]]]] = []
    if ext == ".xls":
        try:
            import xlrd
        except ImportError as exc:
            raise ImportError(
                "Se requiere la librería 'xlrd' para leer archivos .xls."
            ) from exc
        wb = xlrd.open_workbook(file_contents=raw_bytes)
        for sheet_name in wb.sheet_names():
            ws = wb.sheet_by_name(sheet_name)
            filas = [
                [ws.cell_value(r, c) for c in range(ws.ncols)]
                for r in range(ws.nrows)
            ]
            hojas.append((sheet_name, filas))
        return hojas

    # .xlsx / .xlsm
    wb = openpyxl.load_workbook(
        io.BytesIO(raw_bytes), read_only=True, data_only=True
    )
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            filas = [list(row) for row in ws.iter_rows(values_only=True)]
            hojas.append((sheet_name, filas))
    finally:
        wb.close()
    return hojas


def _celdas_no_vacias(fila: list[Any]) -> list[tuple[int, str, Any]]:
    """Retorna lista de (col_idx, texto_str, valor_original) para celdas con contenido."""
    res: list[tuple[int, str, Any]] = []
    for idx, val in enumerate(fila):
        if val is None:
            continue
        s = str(val).strip()
        if s != "":
            res.append((idx, s, val))
    return res


def _extraer_metadatos_proyecto(
    hojas: list[tuple[str, list[list[Any]]]]
) -> tuple[str, str, str]:
    """Busca nombre del proyecto, CUI y organismo proponente en las primeras 35 filas."""
    nombre_proyecto = ""
    cui = ""
    organismo_proponente = ""

    for _, filas in hojas:
        for fila in filas[:35]:
            celdas = _celdas_no_vacias(fila)
            if not celdas:
                continue
            linea_completa = " | ".join(t for _, t, _ in celdas)
            linea_norm = normalizar_texto(linea_completa)

            # Buscar CUI
            if not cui and ("CUI" in linea_norm or "CODIGO UNICO" in linea_norm):
                m = RE_CUI.search(linea_completa)
                if m:
                    cui = m.group(1)

            # Buscar Organismo Proponente
            if not organismo_proponente:
                for pos, (_, txt, _) in enumerate(celdas):
                    t_norm = normalizar_texto(txt)
                    if "ORGANISMO PROPONENTE" in t_norm or "PROPONENTE" in t_norm:
                        if ":" in txt and len(txt.split(":", 1)[1].strip()) > 2:
                            organismo_proponente = txt.split(":", 1)[1].strip().rstrip("*")
                            break
                        if pos + 1 < len(celdas):
                            cand_org = celdas[pos + 1][1].strip().rstrip("*")
                            if len(cand_org) > 2:
                                organismo_proponente = cand_org
                                break

            # Buscar Nombre del Proyecto
            if not nombre_proyecto:
                for pos, (_, txt, _) in enumerate(celdas):
                    t_norm = normalizar_texto(txt)
                    if any(
                        etiq in t_norm
                        for etiq in (
                            "NOMBRE DEL PROYECTO",
                            "PROYECTO DE INVERSION",
                            "PROYECTO:",
                            "PROYECTO",
                            "OBRA:",
                            "OBRA",
                        )
                    ):
                        if ":" in txt:
                            despues = txt.split(":", 1)[1].strip().rstrip("*")
                            if len(despues) > 6:
                                nombre_proyecto = despues
                                break
                        if pos + 1 < len(celdas):
                            cand = celdas[pos + 1][1].strip().rstrip("*")
                            if len(cand) > 6 and "CUI" not in normalizar_texto(cand):
                                nombre_proyecto = cand
                                break
        if nombre_proyecto and cui and organismo_proponente:
            break

    return nombre_proyecto, cui, organismo_proponente


def _detectar_mapa_columnas(fila: list[Any]) -> dict[str, int] | None:
    """
    Detecta si una fila es encabezado de tabla de recursos ACU y mapea columnas.
    Excluye filas de datos que contengan valores numéricos.
    """
    # Una fila de encabezado de tabla no contiene números puros (cantidades/precios)
    for val in fila:
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            return None

    mapa: dict[str, int] = {}
    for idx, val in enumerate(fila):
        if val is None:
            continue
        t = normalizar_texto(val)
        if not t or len(t) > 35:
            continue
        if t in {"CODIGO", "COD", "COD.", "ID", "CODIGO INSUMO", "CODIGO RECURSO"}:
            mapa.setdefault("codigo", idx)
        elif t in {
            "DESCRIPCION",
            "DESCRIPCION RECURSO",
            "DESCRIPCION INSUMO",
            "RECURSO",
            "INSUMO",
            "ESPECIFICACION",
            "DESCRIPCION DEL RECURSO",
            "DESCRIPCION DEL INSUMO",
            "RECURSO / INSUMO",
            "INSUMO / RECURSO",
        }:
            mapa.setdefault("descripcion", idx)
        elif t in {"UND", "UND.", "UNID", "UNID.", "UNIDAD", "U.M.", "UM", "UNIDAD DE MEDIDA"}:
            mapa.setdefault("unidad", idx)
        elif "CUADRILLA" in t or t in {"CUAD", "CUAD."}:
            mapa.setdefault("cuadrilla", idx)
        elif t in {"CANTIDAD", "APORTE", "APORTE UNITARIO", "CANT", "CANT."} or t.startswith("CANTIDAD"):
            mapa.setdefault("cantidad", idx)
        elif t in {"PRECIO", "PRECIO S/", "PRECIO S/.", "PRECIO UNITARIO", "P.U.", "PU", "P.U"} or t.startswith("PRECIO"):
            mapa.setdefault("precio", idx)
        elif t in {"PARCIAL", "PARCIAL S/", "PARCIAL S/.", "IMPORTE"} or t.startswith("PARCIAL"):
            mapa.setdefault("parcial", idx)

    if "descripcion" in mapa and ("cantidad" in mapa or "unidad" in mapa):
        return mapa
    return None


def _es_formato_tabla_plana(filas: list[list[Any]]) -> tuple[int, dict[str, int]] | None:
    """Detecta si la hoja es una tabla plana estructurada (cada fila tiene partida y recurso)."""
    for r_idx, fila in enumerate(filas[:20]):
        mapa: dict[str, int] = {}
        for c_idx, val in enumerate(fila):
            t = normalizar_texto(val)
            if not t:
                continue
            if "CODIGO_PARTIDA" in t or "COD_PARTIDA" in t:
                mapa["cod_partida"] = c_idx
            elif t in {"PARTIDA", "NOMBRE_PARTIDA", "DESCRIPCION_PARTIDA"}:
                mapa["nom_partida"] = c_idx
            elif "UNIDAD_PARTIDA" in t:
                mapa["uni_partida"] = c_idx
            elif "RENDIMIENTO" in t:
                mapa["rendimiento"] = c_idx
            elif "TIPO_RECURSO" in t or t == "TIPO":
                mapa["tipo"] = c_idx
            elif "CODIGO_RECURSO" in t or "COD_RECURSO" in t:
                mapa["cod_recurso"] = c_idx
            elif t in {"RECURSO", "NOMBRE_RECURSO", "DESCRIPCION_RECURSO"}:
                mapa["recurso"] = c_idx
            elif "UNIDAD_RECURSO" in t or t == "UNIDAD":
                mapa["uni_recurso"] = c_idx
            elif "CUADRILLA" in t:
                mapa["cuadrilla"] = c_idx
            elif "CANTIDAD" in t:
                mapa["cantidad"] = c_idx
            elif "PRECIO" in t:
                mapa["precio"] = c_idx
            elif "PARCIAL" in t:
                mapa["parcial"] = c_idx
        if "nom_partida" in mapa and "recurso" in mapa and "cantidad" in mapa:
            return r_idx, mapa
    return None


def _parsear_tabla_plana(
    filas: list[list[Any]], header_idx: int, mapa: dict[str, int], hoja_nombre: str
) -> list[dict[str, Any]]:
    partidas_dict: dict[str, dict[str, Any]] = {}
    orden_keys: list[str] = []

    for r_idx in range(header_idx + 1, len(filas)):
        fila = filas[r_idx]
        if not any(c is not None and str(c).strip() != "" for c in fila):
            continue

        def get_val(k: str) -> Any:
            idx = mapa.get(k)
            return fila[idx] if idx is not None and idx < len(fila) else None

        cod_p = normalizar_codigo(get_val("cod_partida"))
        nom_p = str(get_val("nom_partida") or "").strip()
        if not nom_p:
            continue
        uni_p = str(get_val("uni_partida") or "").strip()
        rend_p = parse_numero(get_val("rendimiento"))
        key = f"{cod_p}|{normalizar_texto(nom_p)}|{normalizar_unidad(uni_p)}"

        if key not in partidas_dict:
            orden_keys.append(key)
            partidas_dict[key] = {
                "codigo": cod_p,
                "nombre": nom_p,
                "nombre_normalizado": normalizar_texto(nom_p),
                "unidad": uni_p,
                "unidad_norm": normalizar_unidad(uni_p),
                "rendimiento": rend_p,
                "unidad_rendimiento": "",
                "costo_unitario_presentado": None,
                "hoja": hoja_nombre,
                "fila_inicio": r_idx + 1,
                "recursos": [],
            }

        nom_r = str(get_val("recurso") or "").strip()
        if not nom_r:
            continue
        uni_r = str(get_val("uni_recurso") or "").strip()
        partidas_dict[key]["recursos"].append(
            {
                "orden": len(partidas_dict[key]["recursos"]) + 1,
                "tipo": normalizar_tipo_recurso(get_val("tipo")),
                "codigo": normalizar_codigo(get_val("cod_recurso")),
                "nombre": nom_r,
                "nombre_normalizado": normalizar_texto(nom_r),
                "unidad": uni_r,
                "unidad_norm": normalizar_unidad(uni_r),
                "cuadrilla": parse_numero(get_val("cuadrilla")),
                "cantidad": parse_numero(get_val("cantidad")),
                "precio_unitario": parse_numero(get_val("precio")),
                "parcial_presentado": parse_numero(get_val("parcial")),
                "fila": r_idx + 1,
            }
        )

    return [partidas_dict[k] for k in orden_keys]


def _parsear_hoja_acu_bloques(
    filas: list[list[Any]], hoja_nombre: str
) -> list[dict[str, Any]]:
    """
    Parser para formatos S10 / Llamkasun Perú / bloques ACU por partida.
    """
    partidas: list[dict[str, Any]] = []
    partida_actual: dict[str, Any] | None = None
    tipo_actual = "Otros"
    mapa_cols: dict[str, int] | None = None

    for r_idx, fila in enumerate(filas):
        celdas = _celdas_no_vacias(fila)
        if not celdas:
            continue

        # 1. ¿Es encabezado de tabla de columnas?
        nuevo_mapa = _detectar_mapa_columnas(fila)
        if nuevo_mapa is not None:
            mapa_cols = nuevo_mapa
            continue

        # 2. Detectar inicio de una nueva partida
        primera_celda = celdas[0][1]
        primera_norm = normalizar_texto(primera_celda)
        codigo_detectado = ""
        nombre_detectado = ""
        unidad_inline = ""

        # Caso A: "Partida" en col A y código/nombre en siguientes celdas
        if primera_norm.startswith("PARTIDA") and len(celdas) >= 2:
            segunda = celdas[1][1]
            cod_cand = normalizar_codigo(segunda.split(" ")[0])
            if RE_CODIGO_PARTIDA.match(cod_cand):
                codigo_detectado = cod_cand
                resto = segunda[len(cod_cand):].strip(" -:")
                if not resto and len(celdas) >= 3:
                    nombre_detectado = celdas[2][1]
                else:
                    nombre_detectado = resto
        # Caso B: Código directo en primera celda (ej. "01.01", "01.01.02")
        elif RE_CODIGO_PARTIDA.match(normalizar_codigo(primera_celda)):
            codigo_detectado = normalizar_codigo(primera_celda)
            if len(celdas) >= 2:
                nombre_detectado = celdas[1][1]
                # Verificar si la última celda corta parece unidad
                if len(celdas) >= 3 and len(celdas[-1][1]) <= 10:
                    cand_u = celdas[-1][1]
                    if parse_numero(cand_u) is None:
                        unidad_inline = cand_u
        # Caso C: "01.01 NOMBRE DE PARTIDA" todo en una sola celda
        else:
            partes = primera_celda.split(None, 1)
            if len(partes) == 2 and RE_CODIGO_PARTIDA.match(normalizar_codigo(partes[0])):
                codigo_detectado = normalizar_codigo(partes[0])
                nombre_detectado = partes[1].strip(" -:")

        # Evitar confundir código de insumo S10 (10 dígitos como 0201010001) con partida
        if codigo_detectado and nombre_detectado and len(nombre_detectado) >= 3:
            if partida_actual is not None:
                partidas.append(partida_actual)
            partida_actual = {
                "codigo": codigo_detectado,
                "nombre": nombre_detectado.strip(),
                "nombre_normalizado": normalizar_texto(nombre_detectado),
                "unidad": unidad_inline,
                "unidad_norm": normalizar_unidad(unidad_inline),
                "rendimiento": None,
                "unidad_rendimiento": "",
                "costo_unitario_presentado": None,
                "hoja": hoja_nombre,
                "fila_inicio": r_idx + 1,
                "recursos": [],
            }
            tipo_actual = "Otros"
            continue

        if partida_actual is None:
            continue

        # 3. Buscar metadatos de la partida (Rendimiento, Unidad, Costo Unitario)
        linea_texto = " | ".join(t for _, t, _ in celdas)
        linea_norm = normalizar_texto(linea_texto)

        if "RENDIMIENTO" in linea_norm:
            for pos, (_, txt, val) in enumerate(celdas):
                if "RENDIMIENTO" in normalizar_texto(txt):
                    # Buscar número en la misma celda o en las siguientes
                    num = parse_numero(txt.split(":", 1)[-1]) if ":" in txt else None
                    if num is None and pos + 1 < len(celdas):
                        num = parse_numero(celdas[pos + 1][2])
                    if num is not None:
                        partida_actual["rendimiento"] = num
                    # Buscar unidad de rendimiento (ej. m2/DIA, m3/DIA)
                    m_ur = re.search(r"([a-zA-Z0-9²³%]+/DIA)", linea_texto, re.IGNORECASE)
                    if m_ur:
                        partida_actual["unidad_rendimiento"] = m_ur.group(1)
                        if not partida_actual["unidad"]:
                            u_base = m_ur.group(1).split("/")[0]
                            partida_actual["unidad"] = u_base
                            partida_actual["unidad_norm"] = normalizar_unidad(u_base)
        elif re.match(r"^[a-zA-Z0-9²³%]+/DIA$", primera_celda, re.IGNORECASE):
            # Formato F 14 (acu pi.xlsx): Col A = "mes/DIA", Col B = 1.0000
            partida_actual["unidad_rendimiento"] = primera_celda.strip()
            u_base = primera_celda.split("/")[0].strip()
            if not partida_actual["unidad"]:
                partida_actual["unidad"] = u_base
                partida_actual["unidad_norm"] = normalizar_unidad(u_base)
            if len(celdas) >= 2:
                num_r = parse_numero(celdas[1][2])
                if num_r is not None:
                    partida_actual["rendimiento"] = num_r

        if "COSTO UNITARIO" in linea_norm:
            # Ejemplo S10: "Costo unitario directo por : m2   45.67"
            m_cu = re.search(r"POR\s*:?\s*([a-zA-Z0-9²³%]+)", linea_texto, re.IGNORECASE)
            if m_cu and not partida_actual["unidad"]:
                partida_actual["unidad"] = m_cu.group(1)
                partida_actual["unidad_norm"] = normalizar_unidad(m_cu.group(1))
            # El último valor numérico suele ser el Costo Unitario
            for _, _, val in reversed(celdas):
                num_cu = parse_numero(val)
                if num_cu is not None:
                    partida_actual["costo_unitario_presentado"] = num_cu
                    break
            continue

        if not partida_actual["unidad"]:
            for pos, (_, txt, _) in enumerate(celdas):
                if normalizar_texto(txt) in {"UNIDAD", "UNIDAD:", "UND", "UND:"} and pos + 1 < len(celdas):
                    u_cand = celdas[pos + 1][1]
                    if len(u_cand) <= 12 and parse_numero(u_cand) is None:
                        partida_actual["unidad"] = u_cand
                        partida_actual["unidad_norm"] = normalizar_unidad(u_cand)

        # 4. Detectar cambio de bloque de tipo de recurso
        if len(celdas) <= 3 and any(
            k in linea_norm
            for k in (
                "MANO DE OBRA",
                "MATERIALES",
                "EQUIPOS",
                "HERRAMIENTAS",
                "SUBCONTRATOS",
            )
        ):
            if not any(p in linea_norm for p in PALABRAS_SUBTOTAL):
                tipo_actual = normalizar_tipo_recurso(linea_texto)
                continue

        # 5. Ignorar filas de subtotales / totales (coincidencia exacta o inicio de etiqueta, nunca subcadena de un recurso como "ESTACIÓN TOTAL")
        if len(celdas) <= 2 and any(
            primera_norm == p or primera_norm.startswith(f"{p} ") or primera_norm.startswith(f"{p}:")
            for p in PALABRAS_SUBTOTAL
        ):
            continue

        # 6. Extraer fila de recurso según mapa de columnas (o heurística)
        if mapa_cols is not None:
            idx_desc = mapa_cols.get("descripcion")
            desc_val = fila[idx_desc] if idx_desc is not None and idx_desc < len(fila) else None
            nom_r = str(desc_val or "").strip()
            if not nom_r or len(nom_r) < 2:
                continue
            # Evitar encabezados repetidos
            if normalizar_texto(nom_r) in {"DESCRIPCION", "RECURSO", "INSUMO"}:
                continue

            def col_v(k: str) -> Any:
                idx = mapa_cols.get(k)
                return fila[idx] if idx is not None and idx < len(fila) else None

            uni_r = str(col_v("unidad") or "").strip()
            cant_r = parse_numero(col_v("cantidad"))
            cuad_r = parse_numero(col_v("cuadrilla"))
            prec_r = parse_numero(col_v("precio"))
            parc_r = parse_numero(col_v("parcial"))
            cod_r = normalizar_codigo(col_v("codigo"))

            if cant_r is None and prec_r is None and parc_r is None and not uni_r:
                continue

            partida_actual["recursos"].append(
                {
                    "orden": len(partida_actual["recursos"]) + 1,
                    "tipo": tipo_actual,
                    "codigo": cod_r,
                    "nombre": nom_r,
                    "nombre_normalizado": normalizar_texto(nom_r),
                    "unidad": uni_r,
                    "unidad_norm": normalizar_unidad(uni_r),
                    "cuadrilla": cuad_r,
                    "cantidad": cant_r,
                    "precio_unitario": prec_r,
                    "parcial_presentado": parc_r,
                    "fila": r_idx + 1,
                }
            )

    if partida_actual is not None:
        partidas.append(partida_actual)

    return partidas


def leer_expediente_pi(
    archivo: str | Path | bytes | BinaryIO,
    nombre_archivo: str | None = None,
) -> dict[str, Any]:
    """
    Lee el expediente técnico Excel (.xlsx o .xls) y retorna las partidas,
    metadatos del proyecto y diagnóstico detallado por hoja.
    """
    nom = nombre_archivo or (
        Path(archivo).name if isinstance(archivo, (str, Path)) else "EXPEDIENTE_PI.xlsx"
    )
    hojas = _cargar_hojas_excel(archivo, nom)

    nombres_hojas = [h for h, _ in hojas]
    if {"RESUMEN", "COMPARACION_VISUAL", "DIFERENCIAS"}.issubset(set(nombres_hojas)):
        return {
            "lectura_exitosa": False,
            "tipo_archivo": "REPORTE_VERIFICACION",
            "nombre_archivo": nom,
            "nombre_proyecto": "",
            "cui": "",
            "organismo_proponente": "",
            "formato_detectado": "REPORTE_VERIFICACION",
            "hojas_leidas": nombres_hojas,
            "partidas": [],
            "advertencias": [
                "El archivo cargado corresponde a un reporte de verificación generado previamente y no a un expediente técnico original."
            ],
            "diagnostico_hojas": [],
            "vista_previa": [],
        }

    nombre_proyecto, cui, organismo_proponente = _extraer_metadatos_proyecto(hojas)

    todas_partidas: list[dict[str, Any]] = []
    diagnostico_hojas: list[dict[str, Any]] = []
    advertencias: list[str] = []
    formato_detectado = "NO_RECONOCIDO"

    for hoja_nombre, filas in hojas:
        filas_no_vacias = sum(1 for f in filas if _celdas_no_vacias(f))
        tabla_plana = _es_formato_tabla_plana(filas)
        if tabla_plana is not None:
            h_idx, mapa = tabla_plana
            partidas_hoja = _parsear_tabla_plana(filas, h_idx, mapa, hoja_nombre)
            if partidas_hoja:
                formato_detectado = "TABLA_ESTRUCTURADA"
        else:
            partidas_hoja = _parsear_hoja_acu_bloques(filas, hoja_nombre)
            if partidas_hoja and formato_detectado == "NO_RECONOCIDO":
                formato_detectado = "BLOQUES_ACU"

        todas_partidas.extend(partidas_hoja)
        diagnostico_hojas.append(
            {
                "hoja": hoja_nombre,
                "filas_totales": len(filas),
                "filas_con_datos": filas_no_vacias,
                "partidas_detectadas": len(partidas_hoja),
                "recursos_detectados": sum(len(p["recursos"]) for p in partidas_hoja),
            }
        )

    if not todas_partidas:
        advertencias.append(
            "No se identificaron partidas de Análisis de Costos Unitarios en las hojas del archivo."
        )

    vista_previa = [
        {
            "Código": p["codigo"] or "-",
            "Partida": p["nombre"],
            "Unidad": p["unidad"] or "-",
            "Rendimiento": p["rendimiento"],
            "Recursos": len(p["recursos"]),
            "Costo Unit. Exp.": p["costo_unitario_presentado"],
            "Hoja": p["hoja"],
        }
        for p in todas_partidas[:15]
    ]

    return {
        "lectura_exitosa": len(todas_partidas) > 0,
        "tipo_archivo": "EXPEDIENTE_PI",
        "nombre_archivo": nom,
        "nombre_proyecto": nombre_proyecto,
        "cui": cui,
        "organismo_proponente": organismo_proponente,
        "formato_detectado": formato_detectado,
        "hojas_leidas": nombres_hojas,
        "partidas": todas_partidas,
        "advertencias": advertencias,
        "diagnostico_hojas": diagnostico_hojas,
        "vista_previa": vista_previa,
    }
