"""
Generador del reporte Excel: REPORTE_VERIFICACION_ACU.xlsx
Estructura y presentación alineadas a SKILL.md y REPORTE_VERIFICACION_ACU(5).xlsx:
1. RESUMEN
2. COMPARACION_VISUAL
3. DIFERENCIAS
"""

from __future__ import annotations

import io
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from config import (
    ESTADO_CONFORME,
    SEVERIDAD_ALTA,
    SEVERIDAD_BAJA,
    SEVERIDAD_CRITICA,
    SEVERIDAD_MEDIA,
)

# Paleta institucional alineada a REPORTE_VERIFICACION_ACU(5).xlsx
FILL_NAVY = PatternFill("solid", fgColor="1B365D")
FILL_BLUE_BASE = PatternFill("solid", fgColor="2C5282")
FILL_SUBHEADER = PatternFill("solid", fgColor="D9E1F2")
FILL_META = PatternFill("solid", fgColor="F2F5F9")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

FILL_VERDE = PatternFill("solid", fgColor="E2EFDA")
FILL_AMARILLO = PatternFill("solid", fgColor="FFF2CC")
FILL_ROJO = PatternFill("solid", fgColor="FCE4D6")
FILL_NARANJA = PatternFill("solid", fgColor="FDE9D9")

FONT_TITULO = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
FONT_HEADER = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_SUBHEADER = Font(name="Calibri", size=10, bold=True, color="1B365D")
FONT_NORMAL = Font(name="Calibri", size=10, color="1F1F1F")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="1F1F1F")

THIN_SIDE = Side(style="thin", color="BFBFBF")
BORDER_CELDA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def _fill_por_gravedad(gravedad: str, es_conforme: bool = False) -> PatternFill:
    if es_conforme or not gravedad:
        return FILL_VERDE
    if gravedad == SEVERIDAD_BAJA:
        return FILL_AMARILLO
    return FILL_ROJO


def _fmt_num_txt(v: float | None, dec: int = 2) -> str:
    if v is None:
        return "-"
    if abs(v - round(v)) < 1e-6:
        return str(int(round(v)))
    return f"{v:.{dec}f}"


def generar_reporte_pi_excel(
    resultado: dict[str, Any], ruta_salida: str | Path | None = None
) -> bytes:
    """Genera REPORTE_VERIFICACION_ACU.xlsx en memoria (y opcionalmente en disco)."""
    wb = openpyxl.Workbook()

    resumen = resultado["resumen"]
    partidas = resultado["resultados_partidas"]
    bloques = resultado["bloques_visuales"]
    diferencias = resultado["diferencias"]

    # =========================================================================
    # HOJA 1: RESUMEN
    # =========================================================================
    ws_res = wb.active
    ws_res.title = "RESUMEN"
    ws_res.views.sheetView[0].showGridLines = True

    ws_res.merge_cells("A1:I1")
    ws_res["A1"] = "REPORTE DE VERIFICACIÓN DE ANÁLISIS DE COSTOS UNITARIOS (ACU) — LLAMKASUN PERÚ"
    ws_res["A1"].font = FONT_TITULO
    ws_res["A1"].fill = FILL_NAVY
    ws_res["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_res.row_dimensions[1].height = 26

    ws_res.merge_cells("A2:I2")
    ws_res["A2"] = (
        f"Archivo: {resumen.get('archivo_revisado', '-')}  |  "
        f"Base Oficial: BASE_ACU_ESTRUCTURADA.xlsx (v{resumen.get('version_base', '2.1')} - "
        f"{resumen.get('total_partidas_base', 1478)} partidas)  |  "
        f"Fecha: {resumen.get('fecha_revision', '-')}"
    )
    ws_res["A2"].font = FONT_NORMAL
    ws_res["A2"].fill = FILL_META
    ws_res["A2"].alignment = Alignment(horizontal="left", vertical="center")

    partes_p = [f"Proyecto: {resumen.get('nombre_proyecto') or 'No especificado'}"]
    if resumen.get("cui"):
        partes_p.append(f"CUI: {resumen['cui']}")
    if resumen.get("organismo_proponente"):
        partes_p.append(f"Organismo Proponente: {resumen['organismo_proponente']}")

    ws_res.merge_cells("A3:I3")
    ws_res["A3"] = "  |  ".join(partes_p)
    ws_res["A3"].font = FONT_NORMAL
    ws_res["A3"].fill = FILL_META
    ws_res["A3"].alignment = Alignment(horizontal="left", vertical="center")

    # KPIs en filas 5 y 6
    last_row_part = 8 + len(partidas)
    ws_res.merge_cells("A5:B5")
    ws_res["A5"] = "Total Partidas Revisadas"
    ws_res["C5"] = f"=COUNTA(B9:B{last_row_part})" if partidas else 0

    ws_res.merge_cells("D5:E5")
    ws_res["D5"] = "Partidas Conformes"
    ws_res["F5"] = f'=COUNTIF(D9:D{last_row_part},"CONFORME")' if partidas else 0

    ws_res.merge_cells("G5:H5")
    ws_res["G5"] = "Partidas Observadas"
    ws_res["I5"] = f'=COUNTIF(D9:D{last_row_part},"<>CONFORME")' if partidas else 0

    ws_res.merge_cells("A6:B6")
    ws_res["A6"] = "Total Recursos Comparados"
    ws_res["C6"] = resumen.get("total_recursos_comparados", 0)

    ws_res.merge_cells("D6:E6")
    ws_res["D6"] = "Recursos Observados"
    ws_res["F6"] = resumen.get("recursos_observados", 0)

    ws_res.merge_cells("G6:H6")
    ws_res["G6"] = "Observaciones (Crít/Alta/Med/Baja)"
    ws_res["I6"] = (
        f"{resumen.get('obs_critica', 0)} Crít / {resumen.get('obs_alta', 0)} Alta / "
        f"{resumen.get('obs_media', 0)} Med / {resumen.get('obs_baja', 0)} Baja"
    )

    for r_kpi in (5, 6):
        for c_lbl in (1, 4, 7):
            ws_res.cell(row=r_kpi, column=c_lbl).font = FONT_BOLD
            ws_res.cell(row=r_kpi, column=c_lbl).fill = FILL_SUBHEADER
            ws_res.cell(row=r_kpi, column=c_lbl).border = BORDER_CELDA
            ws_res.cell(row=r_kpi, column=c_lbl + 1).border = BORDER_CELDA
        for c_val in (3, 6, 9):
            c = ws_res.cell(row=r_kpi, column=c_val)
            c.font = FONT_BOLD
            c.border = BORDER_CELDA
            c.alignment = Alignment(horizontal="center", vertical="center")
    ws_res["F5"].fill = FILL_VERDE
    ws_res["I5"].fill = FILL_ROJO if resumen.get("partidas_observadas", 0) > 0 else FILL_VERDE
    ws_res["F6"].fill = FILL_ROJO if resumen.get("recursos_observados", 0) > 0 else FILL_VERDE

    headers_res = [
        "Número",
        "Código",
        "Nombre de la partida",
        "Estado",
        "Nombre",
        "Unidad",
        "Rendimiento",
        "Recursos",
        "Total de observaciones",
    ]
    for c_idx, h in enumerate(headers_res, start=1):
        cell = ws_res.cell(row=8, column=c_idx, value=h)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER_CELDA
    ws_res.row_dimensions[8].height = 22

    for idx_p, p in enumerate(partidas, start=9):
        vals = [
            p["NUMERO"],
            p["CODIGO"],
            p["NOMBRE_PARTIDA"],
            p["ESTADO"],
            p["ESTADO_NOMBRE"],
            p["ESTADO_UNIDAD"],
            p["ESTADO_RENDIMIENTO"],
            p["ESTADO_RECURSOS"],
            p["TOTAL_OBSERVACIONES"],
        ]
        for c_idx, v in enumerate(vals, start=1):
            cell = ws_res.cell(row=idx_p, column=c_idx, value=v)
            cell.font = FONT_NORMAL
            cell.border = BORDER_CELDA
            if c_idx in {1, 2, 4, 5, 6, 7, 8, 9}:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            if c_idx == 4:
                cell.font = FONT_BOLD
                cell.fill = FILL_VERDE if v == ESTADO_CONFORME else FILL_ROJO
            elif c_idx in {5, 6, 7, 8}:
                cell.fill = FILL_VERDE if v == ESTADO_CONFORME else (FILL_AMARILLO if c_idx in {5, 6} else FILL_ROJO)
            elif c_idx == 9 and isinstance(v, int) and v > 0:
                cell.fill = FILL_ROJO
                cell.font = FONT_BOLD

    total_row = last_row_part + 1
    ws_res.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=8)
    ws_res.cell(row=total_row, column=1, value="TOTAL DE OBSERVACIONES DETECTADAS").font = FONT_BOLD
    ws_res.cell(row=total_row, column=1).fill = FILL_SUBHEADER
    ws_res.cell(row=total_row, column=1).alignment = Alignment(horizontal="right", vertical="center")
    for c_i in range(1, 9):
        ws_res.cell(row=total_row, column=c_i).border = BORDER_CELDA
    c_tot = ws_res.cell(row=total_row, column=9, value=f"=SUM(I9:I{last_row_part})" if partidas else 0)
    c_tot.font = FONT_BOLD
    c_tot.fill = FILL_SUBHEADER
    c_tot.alignment = Alignment(horizontal="center", vertical="center")
    c_tot.border = BORDER_CELDA

    ws_res.freeze_panes = "A9"
    if partidas:
        ws_res.auto_filter.ref = f"A8:I{last_row_part}"

    widths_res = [10, 12, 58, 16, 13, 13, 14, 13, 22]
    for i, w in enumerate(widths_res, start=1):
        ws_res.column_dimensions[get_column_letter(i)].width = w

    # =========================================================================
    # HOJA 2: COMPARACION_VISUAL
    # =========================================================================
    ws_vis = wb.create_sheet("COMPARACION_VISUAL")
    ws_vis.views.sheetView[0].showGridLines = True

    ws_vis.merge_cells("A1:O1")
    ws_vis["A1"] = "COMPARACIÓN VISUAL DETALLADA: ACU PROYECTO (IZQUIERDA) vs. ACU BASE OFICIAL (DERECHA)"
    ws_vis["A1"].font = FONT_TITULO
    ws_vis["A1"].fill = FILL_NAVY
    ws_vis["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_vis.row_dimensions[1].height = 24

    ws_vis.merge_cells("A2:O2")
    ws_vis["A2"] = (
        "Leyenda de resaltado:  VERDE = Información conforme   |   "
        "AMARILLO = Diferencias menores (BAJA: Nombre/Unidad)   |   "
        "ROJO = Diferencias técnicas (MEDIA/ALTA/CRÍTICA)"
    )
    ws_vis["A2"].font = FONT_NORMAL
    ws_vis["A2"].fill = FILL_META
    ws_vis["A2"].alignment = Alignment(horizontal="left", vertical="center")

    r_cur = 4
    for b in bloques:
        # Fila 1 del bloque: encabezados paralelos
        ws_vis.merge_cells(start_row=r_cur, start_column=1, end_row=r_cur, end_column=6)
        ws_vis.cell(row=r_cur, column=1, value=f"ACU PROYECTO — PARTIDA {b['codigo_exp']}").font = FONT_HEADER
        for c_i in range(1, 7):
            ws_vis.cell(row=r_cur, column=c_i).fill = FILL_NAVY

        ws_vis.merge_cells(start_row=r_cur, start_column=8, end_row=r_cur, end_column=14)
        ws_vis.cell(
            row=r_cur,
            column=8,
            value=f"ACU BASE OFICIAL — {b['id_base']} ({b['codigo_base']}) [{b['metodo']}]",
        ).font = FONT_HEADER
        for c_i in range(8, 15):
            ws_vis.cell(row=r_cur, column=c_i).fill = FILL_BLUE_BASE

        ws_vis.cell(row=r_cur, column=15, value="OBSERVACION").font = FONT_HEADER
        ws_vis.cell(row=r_cur, column=15).fill = FILL_NAVY
        ws_vis.cell(row=r_cur, column=15).alignment = Alignment(horizontal="center", vertical="center")
        r_cur += 1

        # Fila 2 del bloque: código - nombre
        ws_vis.merge_cells(start_row=r_cur, start_column=1, end_row=r_cur, end_column=6)
        ws_vis.cell(row=r_cur, column=1, value=f"{b['codigo_exp']} - {b['nombre_exp']}").font = FONT_BOLD
        ws_vis.merge_cells(start_row=r_cur, start_column=8, end_row=r_cur, end_column=14)
        ws_vis.cell(row=r_cur, column=8, value=f"{b['codigo_base']} - {b['nombre_base']}").font = FONT_BOLD

        fill_cab = _fill_por_gravedad(b["gravedad_cabecera"], es_conforme=(b["obs_cabecera"] == "Conforme"))
        for c_i in (*range(1, 7), *range(8, 15)):
            ws_vis.cell(row=r_cur, column=c_i).fill = fill_cab if b["obs_cabecera"] != "Conforme" else FILL_META
            ws_vis.cell(row=r_cur, column=c_i).border = BORDER_CELDA
        c_obs_cab = ws_vis.cell(row=r_cur, column=15, value=b["obs_cabecera"])
        c_obs_cab.fill = fill_cab
        c_obs_cab.font = FONT_NORMAL
        c_obs_cab.border = BORDER_CELDA
        r_cur += 1

        # Fila 3 del bloque: unidad, rendimiento, C.U.
        ws_vis.merge_cells(start_row=r_cur, start_column=1, end_row=r_cur, end_column=3)
        rend_exp_txt = _fmt_num_txt(b["rendimiento_exp"], 4)
        u_rend_exp = b["unidad_rend_exp"] or (f"{b['unidad_exp']}/DIA" if b["unidad_exp"] != "-" else "")
        ws_vis.cell(
            row=r_cur,
            column=1,
            value=f"Unidad: {b['unidad_exp']}   |   Rendimiento: {rend_exp_txt} {u_rend_exp}".strip(),
        ).font = FONT_NORMAL

        ws_vis.merge_cells(start_row=r_cur, start_column=4, end_row=r_cur, end_column=6)
        ws_vis.cell(row=r_cur, column=4, value=f"C.U. Directo: S/. {_fmt_num_txt(b['cu_exp'], 2)}").font = FONT_BOLD

        ws_vis.merge_cells(start_row=r_cur, start_column=8, end_row=r_cur, end_column=14)
        rend_b_txt = _fmt_num_txt(b["rendimiento_base"], 4)
        u_rend_b = b["unidad_rend_base"] or (f"{b['unidad_base']}/DIA" if b["unidad_base"] != "-" else "")
        ws_vis.cell(
            row=r_cur,
            column=8,
            value=f"Unidad: {b['unidad_base']}   |   Rendimiento: {rend_b_txt} ({u_rend_b})".strip(),
        ).font = FONT_NORMAL

        for c_i in (*range(1, 7), *range(8, 15)):
            ws_vis.cell(row=r_cur, column=c_i).fill = FILL_META
            ws_vis.cell(row=r_cur, column=c_i).border = BORDER_CELDA
        c_obs_meta = ws_vis.cell(row=r_cur, column=15, value="Conforme")
        c_obs_meta.fill = FILL_VERDE
        c_obs_meta.border = BORDER_CELDA
        r_cur += 1

        # Fila 4 del bloque: encabezados de tabla de recursos
        hdrs_vis = [
            "Descripción Recurso (Proyecto)",
            "Tipo",
            "Unidad",
            "Cuadrilla",
            "Cantidad",
            "Parcial S/.",
            "",
            "ID Recurso",
            "Descripción Recurso (Base Oficial)",
            "Tipo",
            "Unidad",
            "Cuadrilla",
            "Cantidad",
            "Estado",
            "OBSERVACION",
        ]
        for c_i, h_txt in enumerate(hdrs_vis, start=1):
            if c_i == 7:
                continue
            cell = ws_vis.cell(row=r_cur, column=c_i, value=h_txt)
            cell.font = FONT_SUBHEADER
            cell.fill = FILL_SUBHEADER
            cell.border = BORDER_CELDA
            cell.alignment = Alignment(horizontal="center", vertical="center")
        r_cur += 1

        # Filas de recursos
        for fr in b["filas"]:
            vals_vis = [
                fr["rec_exp_nombre"],
                fr["rec_exp_tipo"],
                fr["rec_exp_unidad"],
                fr["rec_exp_cuadrilla"],
                fr["rec_exp_cantidad"],
                fr["rec_exp_parcial"],
                None,
                fr["rec_base_id"],
                fr["rec_base_nombre"],
                fr["rec_base_tipo"],
                fr["rec_base_unidad"],
                fr["rec_base_cuadrilla"],
                fr["rec_base_cantidad"],
                fr["estado"],
                fr["observacion"],
            ]
            es_conf_f = fr["estado"] == ESTADO_CONFORME
            fill_f = _fill_por_gravedad(fr["gravedad"], es_conforme=es_conf_f)
            for c_i, v in enumerate(vals_vis, start=1):
                if c_i == 7:
                    continue
                cell = ws_vis.cell(row=r_cur, column=c_i, value=v)
                cell.font = FONT_NORMAL
                cell.fill = fill_f
                cell.border = BORDER_CELDA
                if c_i in {4, 6, 12} and isinstance(v, (int, float)):
                    cell.number_format = "0.00"
                elif c_i in {5, 13} and isinstance(v, (int, float)):
                    cell.number_format = "0.0000"
                if c_i == 14:
                    cell.font = FONT_BOLD
                    cell.alignment = Alignment(horizontal="center", vertical="center")
            r_cur += 1

        r_cur += 1  # fila separadora entre partidas

    ws_vis.freeze_panes = "A4"
    widths_vis = [42, 14, 9, 10, 11, 12, 3, 12, 42, 14, 9, 10, 11, 13, 46]
    for i, w in enumerate(widths_vis, start=1):
        ws_vis.column_dimensions[get_column_letter(i)].width = w

    # =========================================================================
    # HOJA 3: DIFERENCIAS
    # =========================================================================
    ws_dif = wb.create_sheet("DIFERENCIAS")
    ws_dif.views.sheetView[0].showGridLines = True

    ws_dif.merge_cells("A1:H1")
    ws_dif["A1"] = "REGISTRO CONSOLIDADO DE DIFERENCIAS Y OBSERVACIONES TÉCNICAS"
    ws_dif["A1"].font = FONT_TITULO
    ws_dif["A1"].fill = FILL_NAVY
    ws_dif["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_dif.row_dimensions[1].height = 24

    ws_dif.merge_cells("A2:H2")
    ws_dif["A2"] = (
        f"Total de diferencias detectadas: {len(diferencias)}   |   "
        f"Archivo analizado: {resumen.get('archivo_revisado', '-')}   |   "
        f"Tiempo de procesamiento: {resumen.get('tiempo_procesamiento_seg', 0)} s"
    )
    ws_dif["A2"].font = FONT_NORMAL
    ws_dif["A2"].fill = FILL_META

    headers_dif = [
        "Código",
        "Partida",
        "Recurso",
        "Campo",
        "Valor Proyecto",
        "Valor Base",
        "Observación",
        "Gravedad",
    ]
    for c_idx, h in enumerate(headers_dif, start=1):
        cell = ws_dif.cell(row=4, column=c_idx, value=h)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER_CELDA
    ws_dif.row_dimensions[4].height = 22

    for r_idx, d in enumerate(diferencias, start=5):
        vals = [
            d["CODIGO"],
            d["PARTIDA"],
            d["RECURSO"],
            d["CAMPO"],
            d["VALOR_PROYECTO"],
            d["VALOR_BASE"],
            d["OBSERVACION"],
            d["GRAVEDAD"],
        ]
        sev = d["GRAVEDAD"]
        fill_s = (
            FILL_ROJO if sev in {SEVERIDAD_CRITICA, SEVERIDAD_ALTA}
            else FILL_NARANJA if sev == SEVERIDAD_MEDIA
            else FILL_AMARILLO
        )
        for c_idx, v in enumerate(vals, start=1):
            cell = ws_dif.cell(row=r_idx, column=c_idx, value=v)
            cell.font = FONT_NORMAL
            cell.border = BORDER_CELDA
            if c_idx == 8:
                cell.fill = fill_s
                cell.font = FONT_BOLD
                cell.alignment = Alignment(horizontal="center", vertical="center")

    ws_dif.freeze_panes = "A5"
    if diferencias:
        ws_dif.auto_filter.ref = f"A4:H{4 + len(diferencias)}"
    widths_dif = [12, 46, 36, 22, 34, 34, 48, 12]
    for i, w in enumerate(widths_dif, start=1):
        ws_dif.column_dimensions[get_column_letter(i)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    data_bytes = buf.getvalue()

    if ruta_salida is not None:
        ruta_p = Path(ruta_salida)
        ruta_p.parent.mkdir(parents=True, exist_ok=True)
        ruta_p.write_bytes(data_bytes)

    return data_bytes
