"""
Aplicación web Streamlit institucional:
REVISIÓN DE LOS COSTOS UNITARIOS DE PROYECTOS DE INVERSIÓN
Programa Llamkasun Perú — Ministerio de Trabajo y Promoción del Empleo.
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import streamlit as st

from base_loader import cargar_base_oficial
from config import (
    NOMBRE_REPORTE_SALIDA,
    NOMBRE_SISTEMA,
    TOLERANCIAS_DEFAULT,
    ToleranciasPI,
)
from lector_excel import leer_expediente_pi
from motor_revision import ejecutar_revision_pi

RUTA_LOGO_MTPE = Path("assets/logo_mtpe.png")
RUTA_LOGO_LLAMKASUN = Path("assets/logo_llamkasun.png")

st.set_page_config(
    page_title=f"{NOMBRE_SISTEMA} | Llamkasun Perú",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded",
)


@st.cache_resource(show_spinner="Cargando Base Oficial de ACU PI...")
def obtener_info_base() -> dict:
    base = cargar_base_oficial()
    return {
        "version": base["config"].get("VERSION_BASE", "2.1"),
        "fecha_generacion": base["config"].get("FECHA_GENERACION", "-"),
        "total_partidas": base["total_partidas"],
        "total_recursos": base["total_recursos"],
        "total_relaciones": base["total_relaciones"],
        "config": base["config"],
    }


@st.dialog("Acerca del Sistema")
def _mostrar_acerca_del_sistema() -> None:
    st.subheader("VERIFICADOR DE COSTOS UNITARIOS DE PROYECTOS DE INVERSIÓN")
    st.caption("Programa Llamkasun Perú · Versión 1.0.0")
    st.divider()

    st.markdown(
        "**Elaborado por:**  \n"
        "Unidad Funcional de Gestión de Intervenciones  \n"
        "Ministerio de Trabajo y Promoción del Empleo"
    )
    st.markdown(
        "**DESARROLLO Y SOPORTE DEL SISTEMA**  \n"
        "Ing. Fernando Ramos Alvarado"
    )
    st.markdown(
        "**Soporte y actualizaciones**  \n"
        "Para reportar errores, realizar consultas o solicitar actualizaciones:  \n"
        "[framos@llamkasunperu.gob.pe](mailto:framos@llamkasunperu.gob.pe)"
    )
    st.caption("© Programa Llamkasun Perú · Todos los derechos reservados.")

    if st.button("Aceptar", type="primary", width="stretch"):
        st.rerun()


def _render_encabezado_institucional() -> None:
    col_izq, col_espacio, col_der = st.columns([2, 1.5, 2], vertical_alignment="center")
    with col_izq:
        if RUTA_LOGO_MTPE.exists():
            st.image(str(RUTA_LOGO_MTPE), width="stretch")
    with col_der:
        if RUTA_LOGO_LLAMKASUN.exists():
            st.image(str(RUTA_LOGO_LLAMKASUN), width="stretch")

    col_tit, col_btn_acerca = st.columns([4.5, 1.3], vertical_alignment="center")
    with col_tit:
        st.title(NOMBRE_SISTEMA)
        st.subheader("PROGRAMA LLAMKASUN PERÚ")
        st.write("**Ministerio de Trabajo y Promoción del Empleo.**")
        st.write(
            "Plataforma de verificación automatizada de los Análisis de Costos Unitarios (ACU) "
            "de los Proyectos de Inversión, mediante su comparación con la Base Oficial del Programa."
        )
    with col_btn_acerca:
        if st.button("ℹ️ ACERCA DEL SISTEMA", width="stretch"):
            _mostrar_acerca_del_sistema()

    st.divider()


def _limpiar_estado_sesion() -> None:
    for clave in ("clave_archivo_pi", "lectura_pi", "resultado_pi"):
        st.session_state.pop(clave, None)


def main() -> None:
    _render_encabezado_institucional()

    try:
        info_base = obtener_info_base()
    except Exception as exc:
        st.error(f"No se pudo cargar la Base Oficial PI: {exc}")
        st.stop()

    with st.sidebar:
        st.header("Base Oficial PI")
        st.success(f"Versión {info_base['version']} cargada")
        st.markdown(
            f"""
            - **Partidas oficiales:** {info_base['total_partidas']:,}
            - **Recursos catalogados:** {info_base['total_recursos']:,}
            - **Relaciones ACU:** {info_base['total_relaciones']:,}
            """
        )

        st.divider()
        st.subheader("Tolerancias Activas")
        tol_cant = st.number_input(
            "Cantidad / Aporte",
            min_value=0.0,
            value=float(TOLERANCIAS_DEFAULT.cantidad),
            step=0.0001,
            format="%.4f",
        )
        tol_cuad = st.number_input(
            "Cuadrilla",
            min_value=0.0,
            value=float(TOLERANCIAS_DEFAULT.cuadrilla),
            step=0.0001,
            format="%.4f",
        )
        tol_rend = st.number_input(
            "Rendimiento",
            min_value=0.0,
            value=float(TOLERANCIAS_DEFAULT.rendimiento),
            step=0.0001,
            format="%.4f",
        )

        st.divider()
        st.info(
            "Cargue únicamente el archivo Excel del ACU del Proyecto de Inversión. "
            "La comparación se ejecuta automáticamente contra `BASE_ACU_ESTRUCTURADA.xlsx`."
        )
        if st.button("ℹ️ ACERCA DEL SISTEMA", key="btn_acerca_sidebar", width="stretch"):
            _mostrar_acerca_del_sistema()

    # =========================================================================
    # 1. CARGA DEL EXPEDIENTE TÉCNICO
    # =========================================================================
    st.subheader("1. Cargar Excel de ACU del Proyecto de Inversión")
    archivo_subido = st.file_uploader(
        "Seleccione el archivo Excel (.xlsx o .xls) con los Análisis de Costos Unitarios del Proyecto de Inversión",
        type=["xlsx", "xls"],
        help="Los archivos se procesan exclusivamente en memoria y no conservan datos de sesiones anteriores.",
    )

    if archivo_subido is None:
        _limpiar_estado_sesion()
        st.info("Cargue un archivo `.xlsx` o `.xls` para iniciar la revisión.")
        return

    contenido = archivo_subido.getvalue()
    clave_actual = f"{archivo_subido.name}:{len(contenido)}:{hash(contenido)}"

    if st.session_state.get("clave_archivo_pi") != clave_actual:
        _limpiar_estado_sesion()
        with st.spinner("Leyendo estructura del archivo Excel..."):
            try:
                lectura = leer_expediente_pi(contenido, nombre_archivo=archivo_subido.name)
                st.session_state["clave_archivo_pi"] = clave_actual
                st.session_state["lectura_pi"] = lectura
            except Exception as exc:
                st.error(f"No se pudo leer el archivo Excel: {exc}")
                return
    else:
        lectura = st.session_state.get("lectura_pi")

    st.write(
        f"**Archivo cargado:** `{archivo_subido.name}` ({archivo_subido.size / 1024:.1f} KB) | "
        f"**Formato:** `{lectura.get('formato_detectado', '-')}`"
    )

    if not lectura.get("lectura_exitosa", False):
        for adv in lectura.get("advertencias", []):
            st.error(adv)
        with st.expander("🔍 Diagnóstico de hojas examinadas", expanded=True):
            st.dataframe(
                pd.DataFrame(lectura.get("diagnostico_hojas", [])),
                width="stretch",
                hide_index=True,
            )
        return

    # =========================================================================
    # 2. METADATOS DEL PROYECTO Y EJECUCIÓN
    # =========================================================================
    st.divider()
    st.subheader("2. Datos del Proyecto y Ejecución de Revisión")

    col_m1, col_m2, col_m3 = st.columns([2.2, 0.8, 1.5])
    with col_m1:
        nombre_proyecto_input = st.text_input(
            "Nombre del Proyecto",
            value=lectura.get("nombre_proyecto", ""),
            placeholder="Ingrese si no figura en el Excel",
            key=f"nom_proy_{clave_actual}",
        )
    with col_m2:
        cui_input = st.text_input(
            "CUI",
            value=lectura.get("cui", ""),
            placeholder="Ej. 2541234",
            key=f"cui_{clave_actual}",
        )
    with col_m3:
        organismo_input = st.text_input(
            "Organismo Proponente",
            value=lectura.get("organismo_proponente", ""),
            placeholder="Ingrese si no figura en el Excel",
            key=f"org_proy_{clave_actual}",
        )

    partidas_det = lectura["partidas"]
    total_rec_det = sum(len(p.get("recursos", [])) for p in partidas_det)
    c_p1, c_p2, c_p3, c_btn = st.columns([1, 1, 1.2, 1.4])
    c_p1.metric("Partidas Detectadas", len(partidas_det))
    c_p2.metric("Recursos Extraídos", total_rec_det)
    c_p3.metric("Hojas Leídas", len(lectura.get("hojas_leidas", [])))

    with c_btn:
        st.write("")
        ejecutar_btn = st.button("🔍 EJECUTAR REVISIÓN", type="primary", width="stretch")

    with st.expander("👁️ Vista previa de partidas detectadas", expanded=False):
        st.dataframe(
            pd.DataFrame(lectura.get("vista_previa", [])),
            width="stretch",
            hide_index=True,
        )

    if ejecutar_btn:
        tol_usuario = ToleranciasPI(
            cantidad=tol_cant,
            cuadrilla=tol_cuad,
            rendimiento=tol_rend,
        )
        with st.spinner("Comparando partidas y recursos contra Base Oficial PI..."):
            try:
                resultado = ejecutar_revision_pi(
                    archivo_expediente=contenido,
                    nombre_archivo=archivo_subido.name,
                    nombre_proyecto_manual=nombre_proyecto_input,
                    cui_manual=cui_input,
                    organismo_manual=organismo_input,
                    tolerancias=tol_usuario,
                )
                st.session_state["resultado_pi"] = resultado
            except Exception as exc:
                st.error(f"Error durante la comparación: {exc}")
                return

    # =========================================================================
    # 3. RESUMEN DE RESULTADOS Y DESCARGA
    # =========================================================================
    resultado = st.session_state.get("resultado_pi")
    if resultado is not None and resultado.get("lectura_exitosa"):
        res = resultado["resumen"]
        st.divider()
        st.subheader("3. Resumen de Resultados")

        k1, k2, k3, k4, k5, k6 = st.columns(6)
        k1.metric("Partidas Revisadas", res["total_partidas_revisadas"])
        k2.metric("Conformes", res["partidas_conformes"])
        k3.metric("Observadas", res["partidas_observadas"])
        k4.metric("No Encontradas", res["partidas_no_encontradas"])
        k5.metric("Pendientes", res["partidas_pendientes"])
        k6.metric("Diferencias", res["total_diferencias"])

        r1, r2, r3, r4 = st.columns(4)
        r1.metric("Recursos Comparados", res["total_recursos_comparados"])
        r2.metric("Recursos Observados", res["recursos_observados"])
        r3.metric("Recursos Faltantes", res["recursos_faltantes"])
        r4.metric("Recursos Adicionales", res["recursos_adicionales"])

        st.download_button(
            label=f"📥 Descargar {NOMBRE_REPORTE_SALIDA}",
            data=resultado["reporte_bytes"],
            file_name=NOMBRE_REPORTE_SALIDA,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

        tab_res, tab_vis, tab_dif, tab_tec = st.tabs(
            [
                "📊 RESUMEN (Partidas)",
                "🔎 COMPARACION_VISUAL",
                "⚠️ DIFERENCIAS",
                "⚙️ FICHA TÉCNICA",
            ]
        )

        with tab_res:
            df_p = pd.DataFrame(resultado["resultados_partidas"])
            estados = ["Todos"] + sorted(df_p["ESTADO"].unique().tolist())
            f_est = st.selectbox("Filtrar por estado:", estados, key="filtro_estado_pi")
            df_show = df_p if f_est == "Todos" else df_p[df_p["ESTADO"] == f_est]
            st.dataframe(df_show, width="stretch", hide_index=True)

        with tab_vis:
            df_v = pd.DataFrame(resultado["comparacion_visual_plana"])
            if df_v.empty:
                st.info("No hay registros comparativos disponibles.")
            else:
                solo_obs = st.checkbox("Mostrar solo filas con observaciones", key="solo_obs_vis")
                df_vf = df_v[df_v["Estado"] != "CONFORME"] if solo_obs else df_v
                st.dataframe(df_vf, width="stretch", hide_index=True)

        with tab_dif:
            df_d = pd.DataFrame(resultado["diferencias"])
            if df_d.empty:
                st.success("No se detectaron diferencias técnicas.")
            else:
                st.dataframe(df_d, width="stretch", hide_index=True)

        with tab_tec:
            st.json(res)


if __name__ == "__main__":
    main()
