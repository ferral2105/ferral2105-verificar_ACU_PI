"""
Motor de comparación técnica de Análisis de Costos Unitarios (ACU)
para Proyectos de Inversión (PI) — Programa Llamkasun Perú.

Reglas conforme a SKILL.md:
- Identificación conjunta por código, unidad y nombre normalizado.
- Sin comparación de precios contra la Base Oficial (la Base Oficial no contiene precios).
- Validación de consistencia aritmética interna (Cantidad × P.U. = Parcial; Σ Parciales = C.U.).
"""

from __future__ import annotations

from collections import Counter
from difflib import SequenceMatcher
from typing import Any

from config import (
    ESTADO_CONFORME,
    ESTADO_DIFERENCIA,
    ESTADO_OBSERVADA,
    ESTADO_PARTIDA_NO_IDENTIFICADA,
    ESTADO_PENDIENTE_REVISION,
    ESTADO_RECURSO_ADICIONAL,
    ESTADO_RECURSO_FALTANTE,
    OBS_TEXTOS,
    SEVERIDAD_ALTA,
    SEVERIDAD_BAJA,
    SEVERIDAD_CRITICA,
    SEVERIDAD_MEDIA,
    TOLERANCIAS_DEFAULT,
    ToleranciasPI,
    UMBRAL_SIMILITUD_CODIGO_NOMBRE,
    UMBRAL_SIMILITUD_PARTIDA_ALTA,
    UMBRAL_SIMILITUD_PARTIDA_MIN,
    UMBRAL_SIMILITUD_RECURSO,
)


def _similitud(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    return SequenceMatcher(None, a, b).ratio()


def _diff_num(a: float | None, b: float | None, tol: float) -> bool:
    if a is None or b is None:
        return False
    return abs(a - b) > tol


def _fmt(v: float | None, dec: int = 4) -> str:
    if v is None:
        return "-"
    if abs(v - round(v)) < 1e-7:
        return str(int(round(v)))
    return f"{v:.{dec}f}".rstrip("0").rstrip(".")


def _buscar_partida_pi(
    partida_exp: dict[str, Any],
    base_oficial: dict[str, Any],
    tolerancias: ToleranciasPI,
) -> tuple[dict[str, Any] | None, str, float, list[dict[str, Any]]]:
    """
    Identifica la partida en la Base Oficial PI considerando conjuntamente:
    1. Nombre normalizado (y equivalencias), desambiguando por código y unidad.
    2. Código exacto con validación de nombre/unidad.
    3. Similitud textual y coincidencia por prefijo/contención validada con unidad y rendimiento.
    """
    codigo = partida_exp.get("codigo", "").strip()
    unidad_norm = partida_exp.get("unidad_norm", "").strip()
    nombre_raw = partida_exp.get("nombre", "").strip()
    nombre_norm = partida_exp.get("nombre_normalizado", "").strip()
    rend_exp = partida_exp.get("rendimiento")

    equivalencias = base_oficial.get("equivalencias", {})
    nombre_busqueda = equivalencias.get(nombre_norm, nombre_norm)

    por_nombre = base_oficial["partidas_por_nombre_norm"]
    por_codigo = base_oficial["partidas_por_codigo"]

    def _etiqueta_exacta(cand: dict[str, Any]) -> str:
        if cand["NOMBRE_PARTIDA"].strip() == nombre_raw:
            return "COINCIDENCIA EXACTA"
        return "COINCIDENCIA NORMALIZADA"

    # 1. Coincidencia por nombre normalizado
    if nombre_busqueda in por_nombre:
        candidatos = por_nombre[nombre_busqueda]
        if len(candidatos) == 1:
            return candidatos[0], _etiqueta_exacta(candidatos[0]), 1.0, []

        if codigo and unidad_norm:
            exactos_cu = [
                c for c in candidatos
                if c["CODIGO"] == codigo and c["UNIDAD_NORM"] == unidad_norm
            ]
            if len(exactos_cu) == 1:
                return exactos_cu[0], _etiqueta_exacta(exactos_cu[0]), 1.0, []

        if codigo:
            exactos_c = [c for c in candidatos if c["CODIGO"] == codigo]
            if len(exactos_c) == 1:
                return exactos_c[0], _etiqueta_exacta(exactos_c[0]), 1.0, []

        if unidad_norm:
            exactos_u = [c for c in candidatos if c["UNIDAD_NORM"] == unidad_norm]
            if len(exactos_u) == 1:
                return exactos_u[0], _etiqueta_exacta(exactos_u[0]), 1.0, []

        return None, "AMBIGUA", 1.0, candidatos

    # 2. Búsqueda por código exacto con validación de similitud de nombre
    if codigo and codigo in por_codigo:
        cands_cod = por_codigo[codigo]
        evaluados = [
            (c, _similitud(nombre_busqueda, c["NOMBRE_NORMALIZADO"]))
            for c in cands_cod
        ]
        evaluados.sort(key=lambda x: x[1], reverse=True)
        mejor_c, mejor_sim = evaluados[0]
        if mejor_sim >= UMBRAL_SIMILITUD_CODIGO_NOMBRE:
            empatados = [
                c for c, s in evaluados
                if abs(s - mejor_sim) < 0.03 and s >= UMBRAL_SIMILITUD_CODIGO_NOMBRE
            ]
            if len(empatados) > 1 and unidad_norm:
                por_u = [c for c in empatados if c["UNIDAD_NORM"] == unidad_norm]
                if len(por_u) == 1:
                    return por_u[0], "COINCIDENCIA POR SIMILITUD VALIDADA", mejor_sim, []
            if len(empatados) > 1:
                return None, "AMBIGUA", mejor_sim, empatados
            return mejor_c, "COINCIDENCIA POR SIMILITUD VALIDADA", mejor_sim, []

    # 3. Búsqueda por similitud textual y prefijo/contención validada (unidad + rendimiento)
    evaluados_todos: list[tuple[dict[str, Any], float, bool]] = []
    for c in base_oficial["partidas_por_id"].values():
        c_nom = c["NOMBRE_NORMALIZADO"]
        sim = _similitud(nombre_busqueda, c_nom)
        es_prefijo_validado = False
        if (
            len(c_nom) >= 12
            and len(nombre_busqueda) >= 12
            and (nombre_busqueda.startswith(c_nom) or c_nom.startswith(nombre_busqueda))
            and unidad_norm
            and c["UNIDAD_NORM"] == unidad_norm
            and not _diff_num(c["RENDIMIENTO"], rend_exp, tolerancias.rendimiento)
        ):
            es_prefijo_validado = True

        if sim >= UMBRAL_SIMILITUD_PARTIDA_MIN or es_prefijo_validado:
            puntaje = max(sim, 0.91 if es_prefijo_validado else sim)
            evaluados_todos.append((c, puntaje, es_prefijo_validado))

    if not evaluados_todos:
        return None, "NO_ENCONTRADO", 0.0, []

    evaluados_todos.sort(key=lambda x: x[1], reverse=True)
    mejor_p, mejor_s, es_pref = evaluados_todos[0]

    cercanos = [c for c, s, _ in evaluados_todos if (mejor_s - s) <= 0.02]
    if len(cercanos) > 1:
        if unidad_norm:
            por_u = [c for c in cercanos if c["UNIDAD_NORM"] == unidad_norm]
            if len(por_u) == 1 and mejor_s >= UMBRAL_SIMILITUD_PARTIDA_ALTA:
                return por_u[0], "COINCIDENCIA POR SIMILITUD VALIDADA", mejor_s, []
        return None, "AMBIGUA", mejor_s, cercanos[:5]

    if es_pref or mejor_s >= UMBRAL_SIMILITUD_PARTIDA_ALTA:
        return mejor_p, "COINCIDENCIA POR SIMILITUD VALIDADA", mejor_s, []

    return None, "AMBIGUA", mejor_s, [mejor_p]


def _emparejar_recursos_pi(
    recursos_of: list[dict[str, Any]],
    recursos_exp: list[dict[str, Any]],
) -> tuple[
    list[tuple[dict[str, Any], dict[str, Any], str]],
    list[dict[str, Any]],
    list[dict[str, Any]],
]:
    usados_exp: set[int] = set()
    emparejados: list[tuple[dict[str, Any], dict[str, Any], str]] = []
    faltantes: list[dict[str, Any]] = []
    pendientes_of: list[dict[str, Any]] = []

    for r_of in recursos_of:
        match_idx = None
        for idx, r_ex in enumerate(recursos_exp):
            if idx in usados_exp:
                continue
            if r_of["NOMBRE_NORMALIZADO"] == r_ex["nombre_normalizado"]:
                match_idx = idx
                break
        if match_idx is not None:
            usados_exp.add(match_idx)
            emparejados.append((r_of, recursos_exp[match_idx], "EXACTO"))
        else:
            pendientes_of.append(r_of)

    for r_of in pendientes_of:
        mejor_idx = None
        mejor_sim = 0.0
        for idx, r_ex in enumerate(recursos_exp):
            if idx in usados_exp:
                continue
            sim = _similitud(r_of["NOMBRE_NORMALIZADO"], r_ex["nombre_normalizado"])
            if sim > mejor_sim:
                mejor_sim = sim
                mejor_idx = idx
        if mejor_idx is not None and mejor_sim >= UMBRAL_SIMILITUD_RECURSO:
            usados_exp.add(mejor_idx)
            emparejados.append((r_of, recursos_exp[mejor_idx], f"SIMILAR ({mejor_sim:.0%})"))
        else:
            faltantes.append(r_of)

    adicionales = [r_ex for idx, r_ex in enumerate(recursos_exp) if idx not in usados_exp]
    return emparejados, faltantes, adicionales


def comparar_expediente_pi(
    partidas_exp: list[dict[str, Any]],
    base_oficial: dict[str, Any],
    tolerancias: ToleranciasPI = TOLERANCIAS_DEFAULT,
) -> dict[str, Any]:
    """
    Compara todas las partidas y recursos del proyecto contra BASE_ACU_ESTRUCTURADA.xlsx.
    """
    config = base_oficial["config"]
    comp_unidad = config.get("COMPARAR_UNIDAD", True)
    comp_cuadrilla = config.get("COMPARAR_CUADRILLA", True)
    comp_cantidad = config.get("COMPARAR_CANTIDAD", True)
    comp_rendimiento = config.get("COMPARAR_RENDIMIENTO", True)

    resultados_partidas: list[dict[str, Any]] = []
    diferencias: list[dict[str, Any]] = []
    bloques_visuales: list[dict[str, Any]] = []

    conteo_rec_comparados = 0
    conteo_rec_observados = 0
    conteo_rec_faltantes = 0
    conteo_rec_adicionales = 0

    def add_diff(
        cod_p: str,
        nom_p: str,
        recurso: str,
        campo: str,
        val_proy: str,
        val_base: str,
        obs_txt: str,
        gravedad: str,
    ) -> None:
        diferencias.append(
            {
                "CODIGO": cod_p or "-",
                "PARTIDA": nom_p,
                "RECURSO": recurso,
                "CAMPO": campo,
                "VALOR_PROYECTO": val_proy,
                "VALOR_BASE": val_base,
                "OBSERVACION": obs_txt,
                "GRAVEDAD": gravedad,
            }
        )

    for idx_p, p_exp in enumerate(partidas_exp, start=1):
        cod_p = p_exp.get("codigo", "") or "-"
        nom_p = p_exp.get("nombre", "")
        u_p = p_exp.get("unidad", "")
        u_p_norm = p_exp.get("unidad_norm", "")
        rend_p = p_exp.get("rendimiento")
        u_rend_p = p_exp.get("unidad_rendimiento", "")
        cu_pres = p_exp.get("costo_unitario_presentado")
        recursos_p = p_exp.get("recursos", [])
        conteo_rec_comparados += len(recursos_p)

        obs_antes = len(diferencias)
        p_of, metodo, similitud, alternativas = _buscar_partida_pi(p_exp, base_oficial, tolerancias)

        if p_of is None:
            if metodo == "AMBIGUA":
                alt_txt = "; ".join(
                    f"{a['CODIGO']} - {a['NOMBRE_PARTIDA']} ({a['UNIDAD']})"
                    for a in alternativas[:4]
                )
                obs_msg = f"{OBS_TEXTOS['PARTIDA_AMBIGUA']} Alternativas: {alt_txt}"
                add_diff(
                    cod_p,
                    nom_p,
                    "-",
                    "Identificación de partida",
                    f"{cod_p} | {nom_p} ({u_p or '-'})",
                    alt_txt,
                    obs_msg,
                    SEVERIDAD_ALTA,
                )
                estado_p = ESTADO_PENDIENTE_REVISION
            else:
                obs_msg = OBS_TEXTOS["PARTIDA_NO_ENCONTRADA"]
                add_diff(
                    cod_p,
                    nom_p,
                    "-",
                    "Partida no encontrada",
                    nom_p,
                    "No existe en Base Oficial",
                    obs_msg,
                    SEVERIDAD_CRITICA,
                )
                estado_p = ESTADO_PARTIDA_NO_IDENTIFICADA

            filas_vis = [
                {
                    "rec_exp_nombre": r["nombre"],
                    "rec_exp_tipo": r["tipo"],
                    "rec_exp_unidad": r["unidad"] or "-",
                    "rec_exp_cuadrilla": r["cuadrilla"],
                    "rec_exp_cantidad": r["cantidad"],
                    "rec_exp_parcial": r.get("parcial_presentado"),
                    "rec_base_id": "-",
                    "rec_base_nombre": "-",
                    "rec_base_tipo": "-",
                    "rec_base_unidad": "-",
                    "rec_base_cuadrilla": None,
                    "rec_base_cantidad": None,
                    "estado": estado_p,
                    "gravedad": SEVERIDAD_CRITICA if estado_p == ESTADO_PARTIDA_NO_IDENTIFICADA else SEVERIDAD_ALTA,
                    "observacion": obs_msg,
                }
                for r in recursos_p
            ]
            bloques_visuales.append(
                {
                    "codigo_exp": cod_p,
                    "nombre_exp": nom_p,
                    "unidad_exp": u_p or "-",
                    "rendimiento_exp": rend_p,
                    "unidad_rend_exp": u_rend_p,
                    "cu_exp": cu_pres,
                    "id_base": "-",
                    "codigo_base": "-",
                    "nombre_base": "No identificada en Base Oficial",
                    "unidad_base": "-",
                    "rendimiento_base": None,
                    "unidad_rend_base": "",
                    "metodo": metodo,
                    "obs_cabecera": obs_msg,
                    "gravedad_cabecera": SEVERIDAD_CRITICA if estado_p == ESTADO_PARTIDA_NO_IDENTIFICADA else SEVERIDAD_ALTA,
                    "filas": filas_vis,
                }
            )
            resultados_partidas.append(
                {
                    "NUMERO": idx_p,
                    "CODIGO": cod_p,
                    "NOMBRE_PARTIDA": nom_p,
                    "ESTADO": estado_p,
                    "ESTADO_NOMBRE": "OBSERVADO",
                    "ESTADO_UNIDAD": "OBSERVADO",
                    "ESTADO_RENDIMIENTO": "OBSERVADO",
                    "ESTADO_RECURSOS": "OBSERVADO",
                    "TOTAL_OBSERVACIONES": len(diferencias) - obs_antes,
                }
            )
            continue

        # Partida identificada: evaluar Nombre, Unidad y Rendimiento
        est_nombre = ESTADO_CONFORME
        est_unidad = ESTADO_CONFORME
        est_rend = ESTADO_CONFORME
        est_recursos = ESTADO_CONFORME
        obs_cabecera = "Conforme"
        grav_cabecera = ""

        if metodo == "COINCIDENCIA POR SIMILITUD VALIDADA" or (
            p_exp["nombre_normalizado"] != p_of["NOMBRE_NORMALIZADO"]
        ):
            est_nombre = "OBSERVADO"
            obs_cabecera = OBS_TEXTOS["NOMBRE_PARTIDA"]
            grav_cabecera = SEVERIDAD_BAJA
            add_diff(
                cod_p,
                nom_p,
                "-",
                "Nombre de la partida",
                nom_p,
                p_of["NOMBRE_PARTIDA"],
                OBS_TEXTOS["NOMBRE_PARTIDA"],
                SEVERIDAD_BAJA,
            )

        if comp_unidad and u_p_norm and p_of["UNIDAD_NORM"] and u_p_norm != p_of["UNIDAD_NORM"]:
            est_unidad = "OBSERVADO"
            obs_cabecera = OBS_TEXTOS["UNIDAD_PARTIDA"]
            grav_cabecera = SEVERIDAD_BAJA
            add_diff(
                cod_p,
                nom_p,
                "-",
                "Unidad de la partida",
                u_p,
                p_of["UNIDAD"],
                OBS_TEXTOS["UNIDAD_PARTIDA"],
                SEVERIDAD_BAJA,
            )

        if comp_rendimiento:
            rend_of = p_of["RENDIMIENTO"]
            if rend_of is not None and rend_p is None:
                est_rend = "OBSERVADO"
                add_diff(
                    cod_p,
                    nom_p,
                    "-",
                    "Rendimiento",
                    "No especificado",
                    _fmt(rend_of),
                    OBS_TEXTOS["RENDIMIENTO_FALTANTE"],
                    SEVERIDAD_MEDIA,
                )
            elif _diff_num(rend_of, rend_p, tolerancias.rendimiento):
                est_rend = "OBSERVADO"
                add_diff(
                    cod_p,
                    nom_p,
                    "-",
                    "Rendimiento",
                    _fmt(rend_p),
                    _fmt(rend_of),
                    OBS_TEXTOS["RENDIMIENTO"],
                    SEVERIDAD_MEDIA,
                )

        # Detectar duplicados
        conteo_nombres = Counter(r["nombre_normalizado"] for r in recursos_p if r.get("nombre_normalizado"))
        duplicados = {k for k, v in conteo_nombres.items() if v > 1}
        if duplicados:
            est_recursos = "OBSERVADO"
            for dup_norm in sorted(duplicados):
                add_diff(
                    cod_p,
                    nom_p,
                    dup_norm,
                    "Recurso duplicado",
                    f"{conteo_nombres[dup_norm]} veces",
                    "1 vez",
                    OBS_TEXTOS["RECURSO_DUPLICADO"],
                    SEVERIDAD_ALTA,
                )

        recursos_of = base_oficial["detalle_por_partida"].get(p_of["ID_PARTIDA"], [])
        emparejados, faltantes, adicionales = _emparejar_recursos_pi(recursos_of, recursos_p)

        filas_vis: list[dict[str, Any]] = []

        for r_of, r_ex, tipo_match in emparejados:
            diffs_r: list[str] = []
            grav_r = ""

            if tipo_match != "EXACTO":
                diffs_r.append(f"Nombre similar ({tipo_match})")
                grav_r = SEVERIDAD_BAJA
                add_diff(
                    cod_p,
                    nom_p,
                    r_of["NOMBRE_RECURSO"],
                    "Nombre del recurso",
                    r_ex["nombre"],
                    r_of["NOMBRE_RECURSO"],
                    "La denominación del recurso difiere levemente de la Base Oficial.",
                    SEVERIDAD_BAJA,
                )

            if comp_unidad and r_ex.get("unidad_norm") and r_of["UNIDAD_NORM"] != r_ex["unidad_norm"]:
                diffs_r.append(OBS_TEXTOS["UNIDAD_RECURSO"])
                grav_r = SEVERIDAD_BAJA if not grav_r else grav_r
                add_diff(
                    cod_p,
                    nom_p,
                    r_of["NOMBRE_RECURSO"],
                    "Unidad del recurso",
                    r_ex["unidad"],
                    r_of["UNIDAD"],
                    OBS_TEXTOS["UNIDAD_RECURSO"],
                    SEVERIDAD_BAJA,
                )

            if comp_cantidad and _diff_num(r_of["CANTIDAD"], r_ex.get("cantidad"), tolerancias.cantidad):
                diffs_r.append(OBS_TEXTOS["CANTIDAD_RECURSO"])
                grav_r = SEVERIDAD_MEDIA
                add_diff(
                    cod_p,
                    nom_p,
                    r_of["NOMBRE_RECURSO"],
                    "Cantidad",
                    _fmt(r_ex.get("cantidad")),
                    _fmt(r_of["CANTIDAD"]),
                    OBS_TEXTOS["CANTIDAD_RECURSO"],
                    SEVERIDAD_MEDIA,
                )

            if comp_cuadrilla and r_of["TIPO"] in {"Mano de Obra", "Equipo"}:
                if _diff_num(r_of["CUADRILLA"], r_ex.get("cuadrilla"), tolerancias.cuadrilla):
                    diffs_r.append(OBS_TEXTOS["CUADRILLA_RECURSO"])
                    grav_r = SEVERIDAD_MEDIA
                    add_diff(
                        cod_p,
                        nom_p,
                        r_of["NOMBRE_RECURSO"],
                        "Cuadrilla",
                        _fmt(r_ex.get("cuadrilla")),
                        _fmt(r_of["CUADRILLA"]),
                        OBS_TEXTOS["CUADRILLA_RECURSO"],
                        SEVERIDAD_MEDIA,
                    )

            if diffs_r:
                est_recursos = "OBSERVADO"
                conteo_rec_observados += 1
                est_rec_fila = ESTADO_DIFERENCIA
            else:
                est_rec_fila = ESTADO_CONFORME

            filas_vis.append(
                {
                    "rec_exp_nombre": r_ex["nombre"],
                    "rec_exp_tipo": r_ex["tipo"],
                    "rec_exp_unidad": r_ex["unidad"] or "-",
                    "rec_exp_cuadrilla": r_ex["cuadrilla"],
                    "rec_exp_cantidad": r_ex["cantidad"],
                    "rec_exp_parcial": r_ex.get("parcial_presentado"),
                    "rec_base_id": r_of["ID_RECURSO"],
                    "rec_base_nombre": r_of["NOMBRE_RECURSO"],
                    "rec_base_tipo": r_of["TIPO"],
                    "rec_base_unidad": r_of["UNIDAD"],
                    "rec_base_cuadrilla": r_of["CUADRILLA"],
                    "rec_base_cantidad": r_of["CANTIDAD"],
                    "estado": est_rec_fila,
                    "gravedad": grav_r,
                    "observacion": "; ".join(diffs_r) if diffs_r else "Conforme",
                }
            )

        for r_of in faltantes:
            est_recursos = "OBSERVADO"
            conteo_rec_observados += 1
            conteo_rec_faltantes += 1
            add_diff(
                cod_p,
                nom_p,
                r_of["NOMBRE_RECURSO"],
                "Recurso faltante",
                "No incluido",
                f"{r_of['NOMBRE_RECURSO']} ({r_of['UNIDAD']}, Cant: {_fmt(r_of['CANTIDAD'])})",
                OBS_TEXTOS["RECURSO_FALTANTE"],
                SEVERIDAD_ALTA,
            )
            filas_vis.append(
                {
                    "rec_exp_nombre": "— No incluido en Proyecto —",
                    "rec_exp_tipo": "-",
                    "rec_exp_unidad": "-",
                    "rec_exp_cuadrilla": None,
                    "rec_exp_cantidad": None,
                    "rec_exp_parcial": None,
                    "rec_base_id": r_of["ID_RECURSO"],
                    "rec_base_nombre": r_of["NOMBRE_RECURSO"],
                    "rec_base_tipo": r_of["TIPO"],
                    "rec_base_unidad": r_of["UNIDAD"],
                    "rec_base_cuadrilla": r_of["CUADRILLA"],
                    "rec_base_cantidad": r_of["CANTIDAD"],
                    "estado": ESTADO_RECURSO_FALTANTE,
                    "gravedad": SEVERIDAD_ALTA,
                    "observacion": OBS_TEXTOS["RECURSO_FALTANTE"],
                }
            )

        for r_ex in adicionales:
            est_recursos = "OBSERVADO"
            conteo_rec_observados += 1
            conteo_rec_adicionales += 1
            add_diff(
                cod_p,
                nom_p,
                r_ex["nombre"],
                "Recurso adicional",
                f"{r_ex['nombre']} ({r_ex['unidad']}, Cant: {_fmt(r_ex.get('cantidad'))})",
                "No contemplado en Base Oficial",
                OBS_TEXTOS["RECURSO_ADICIONAL"],
                SEVERIDAD_ALTA,
            )
            filas_vis.append(
                {
                    "rec_exp_nombre": r_ex["nombre"],
                    "rec_exp_tipo": r_ex["tipo"],
                    "rec_exp_unidad": r_ex["unidad"] or "-",
                    "rec_exp_cuadrilla": r_ex["cuadrilla"],
                    "rec_exp_cantidad": r_ex["cantidad"],
                    "rec_exp_parcial": r_ex.get("parcial_presentado"),
                    "rec_base_id": "-",
                    "rec_base_nombre": "— No contemplado en Base Oficial —",
                    "rec_base_tipo": "-",
                    "rec_base_unidad": "-",
                    "rec_base_cuadrilla": None,
                    "rec_base_cantidad": None,
                    "estado": ESTADO_RECURSO_ADICIONAL,
                    "gravedad": SEVERIDAD_ALTA,
                    "observacion": OBS_TEXTOS["RECURSO_ADICIONAL"],
                }
            )

        total_obs_p = len(diferencias) - obs_antes
        estado_p = ESTADO_OBSERVADA if total_obs_p > 0 else ESTADO_CONFORME

        bloques_visuales.append(
            {
                "codigo_exp": cod_p,
                "nombre_exp": nom_p,
                "unidad_exp": u_p or "-",
                "rendimiento_exp": rend_p,
                "unidad_rend_exp": u_rend_p,
                "cu_exp": cu_pres,
                "id_base": p_of["ID_PARTIDA"],
                "codigo_base": p_of["CODIGO"],
                "nombre_base": p_of["NOMBRE_PARTIDA"],
                "unidad_base": p_of["UNIDAD"],
                "rendimiento_base": p_of["RENDIMIENTO"],
                "unidad_rend_base": p_of.get("UNIDAD_RENDIMIENTO", ""),
                "metodo": metodo,
                "obs_cabecera": obs_cabecera,
                "gravedad_cabecera": grav_cabecera,
                "filas": filas_vis,
            }
        )

        resultados_partidas.append(
            {
                "NUMERO": idx_p,
                "CODIGO": cod_p,
                "NOMBRE_PARTIDA": nom_p,
                "ESTADO": estado_p,
                "ESTADO_NOMBRE": est_nombre,
                "ESTADO_UNIDAD": est_unidad,
                "ESTADO_RENDIMIENTO": est_rend,
                "ESTADO_RECURSOS": est_recursos,
                "TOTAL_OBSERVACIONES": total_obs_p,
            }
        )

    return {
        "resultados_partidas": resultados_partidas,
        "diferencias": diferencias,
        "bloques_visuales": bloques_visuales,
        "metricas_recursos": {
            "total_recursos_comparados": conteo_rec_comparados,
            "recursos_observados": conteo_rec_observados,
            "recursos_faltantes": conteo_rec_faltantes,
            "recursos_adicionales": conteo_rec_adicionales,
        },
    }
