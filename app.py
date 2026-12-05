"""
PRISMA SpA Constructora — Plataforma BIM 5D: Control de Presupuesto, Recursos, IFC y Curva S.

Integra:
- Excel de presupuestos / metrados / Navisworks (Anexo N° 4 + APU multi-hoja, Presto, planillas).
- Modelos BIM en formato IFC (.ifc vía ifcopenshell) vinculados mediante el parámetro
  compartido de Revit ("Código de Partida" / "Ítem EDT").
- Visor 3D interactivo (Plotly Mesh3d) con inspección de partida, cantidades, recursos APU y costos.
- Gestión de abastecimiento, análisis Pareto 80/20, Curva S (PV/EV), escenarios y auditoría BIM-5D.
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path
import re
from typing import Any

import pandas as pd
import plotly.express as px
import streamlit as st

from src.bim_ifc import (
    HAS_IFCOPENSHELL,
    PARAMETROS_REVIT_DEFECTO,
    REVIT_USER_DEFINED_PSETS_TXT,
    exportar_ifc_demo_bytes,
    generar_modelo_bim_demo,
    grafico_modelo_3d_bim,
    leer_modelo_ifc,
    vincular_elementos_bim_con_apu,
)
from src.charts import (
    PRISMA_GOLD,
    PRISMA_NAVY,
    PRISMA_NAVY_DARK,
    PRISMA_PALETTE,
    exportar_excel_estructurado,
    grafico_curva_s,
    grafico_dona_tipo_recurso,
    grafico_pareto_recursos,
    grafico_top15_recursos,
    grafico_treemap_jerarquico,
)
from src.curva_s import construir_serie_curva_s, generar_datos_demo
from src.parser import (
    acortar_etiqueta,
    construir_opciones_columnas,
    detectar_columnas_periodos_matriciales,
    detectar_fila_encabezado,
    extraer_metadatos_proyecto,
    formato_moneda,
    formato_numero,
    leer_libro_excel,
    normalizar_texto,
    procesar_datos_excel,
    sugerir_mapeo_columnas,
)

# ---------------------------------------------------------------------------
# Configuración de página e identidad PRISMA SpA Constructora
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="PRISMA SpA | Plataforma BIM 5D & Recursos",
    page_icon="🏗️",
    layout="wide",
    initial_sidebar_state="expanded",
)

BASE_DIR = Path(__file__).resolve().parent
ARCHIVO_LOCAL_DEFECTO = BASE_DIR / "7.21.5_Anexo_N°_4_Presupuesto.xlsx"
ARCHIVO_IFC_LOCAL_DEFECTO = BASE_DIR / "PRI_CCPDRZ_EST_MOD_CON_CM_002T.ifc"
LOGO_PRISMA_PATH = BASE_DIR / "assets" / "prisma_logo.jpg"


def aplicar_estilos_prisma() -> None:
    """Aplica estilos ligeros compatibles con tema claro y oscuro, reduciendo espacio superior."""
    st.markdown(
        f"""
<style>
[data-testid="stHeader"] {{
    background: transparent;
    height: 2.1rem;
}}
.main .block-container, [data-testid="stMainBlockContainer"] {{
    padding-top: 1.05rem !important;
    padding-bottom: 1.5rem !important;
}}
section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"] {{
    padding-top: 0 !important;
    margin-top: -1rem !important;
}}
section[data-testid="stSidebar"] [data-testid="stSidebarHeader"] {{
    height: 2rem !important;
    min-height: 2rem !important;
    padding-bottom: 0 !important;
}}
section[data-testid="stSidebar"] [data-testid="stElementContainer"]:has([data-testid="stImage"]) {{
    position: sticky;
    top: 0;
    z-index: 5;
    background: var(--secondary-background-color);
    padding: 0.25rem 0 0.5rem;
}}
.prisma-header {{
    background: linear-gradient(135deg, {PRISMA_NAVY_DARK} 0%, {PRISMA_NAVY} 68%, #204A73 100%);
    border-bottom: 4px solid {PRISMA_GOLD};
    border-radius: 12px;
    padding: 0.9rem 1.3rem;
    margin-bottom: 0.9rem;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 1.1rem;
    box-shadow: 0 4px 14px rgba(21, 51, 82, 0.14);
}}
.prisma-header-left {{
    display: flex;
    align-items: center;
    gap: 0.95rem;
}}
.prisma-emblem {{
    background: rgba(255, 255, 255, 0.12);
    border: 1px solid rgba(200, 146, 54, 0.6);
    border-radius: 10px;
    padding: 0.48rem 0.62rem;
    display: flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
}}
.prisma-eyebrow {{
    font-size: 0.72rem !important;
    font-weight: 700 !important;
    letter-spacing: 1.2px;
    text-transform: uppercase;
    color: #F6D89C !important;
    margin-bottom: 0.1rem;
}}
.prisma-header h1.prisma-title {{
    margin: 0 !important;
    padding: 0 !important;
    font-size: 1.35rem !important;
    font-weight: 700 !important;
    line-height: 1.2 !important;
    color: #FFFFFF !important;
}}
.prisma-header p.prisma-subtitle,
.prisma-header p.prisma-subtitle b {{
    margin: 0.22rem 0 0 0 !important;
    font-size: 0.83rem !important;
    color: #E2E8F0 !important;
}}
.prisma-badge {{
    background: rgba(200, 146, 54, 0.22);
    border: 1px solid {PRISMA_GOLD};
    color: #F6D89C !important;
    padding: 0.34rem 0.8rem;
    border-radius: 999px;
    font-size: 0.75rem;
    font-weight: 700;
    white-space: nowrap;
}}
div[data-testid="stMetric"] {{
    background-color: var(--secondary-background-color);
    border: 1px solid rgba(148, 163, 184, 0.35);
    border-top: 3px solid {PRISMA_NAVY};
    border-radius: 10px;
    padding: 0.75rem 0.85rem;
}}
div[data-testid="stMetricValue"] > div {{
    font-weight: 700 !important;
    font-size: clamp(1.05rem, 1.4vw, 1.42rem) !important;
    line-height: 1.25 !important;
    white-space: nowrap !important;
    overflow: visible !important;
}}
button[data-baseweb="tab"][aria-selected="true"] {{
    border-bottom-color: {PRISMA_GOLD} !important;
}}
</style>
        """.strip(),
        unsafe_allow_html=True,
    )


def render_banner_corporativo(meta_texto: str, modo_badge: str) -> None:
    """Muestra la cabecera corporativa sin indentación HTML (evita bloques de código en Markdown)."""
    svg_emblema = (
        '<div class="prisma-emblem">'
        '<svg width="34" height="34" viewBox="0 0 36 36" fill="none" xmlns="http://www.w3.org/2000/svg">'
        '<path d="M6 31V11L18 4L30 11V31H24V15L18 11.5L12 15V31H6Z" fill="#FFFFFF" fill-opacity="0.92"/>'
        '<path d="M18 4L30 11V14.5L18 7.5V4Z" fill="#C89236"/>'
        '<path d="M15 31V19H21V24H17.5V31H15Z" fill="#C89236"/>'
        "</svg>"
        "</div>"
    )
    html_banner = (
        '<div class="prisma-header">'
        '<div class="prisma-header-left">'
        f"{svg_emblema}"
        "<div>"
        '<div class="prisma-eyebrow">PRISMA SpA Constructora · Plataforma BIM 5D & PMO</div>'
        '<h1 class="prisma-title">Gestión Integrada de Modelos IFC, Partidas, APU y Recursos</h1>'
        f'<p class="prisma-subtitle">{meta_texto}</p>'
        "</div>"
        "</div>"
        f'<div class="prisma-badge">{modo_badge}</div>'
        "</div>"
    )
    st.markdown(html_banner, unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# Wrappers cacheados (@st.cache_data) para evitar recálculos por interacción
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def cached_leer_libro(file_bytes: bytes, nombre_archivo: str, hoja_objetivo: str | None) -> dict[str, Any]:
    return leer_libro_excel(file_bytes, nombre_archivo, hoja_objetivo)


@st.cache_data(show_spinner=False)
def cached_procesar_excel(
    filas: list[tuple[Any, ...]],
    header_row_1based: int,
    col_indices: dict[str, int | None],
    mapa_col_idx: dict[str, int],
    apu_sheets: dict[str, list[tuple[Any, ...]]],
    expandir_apu: bool,
    cols_periodo_matricial: list[str],
) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, Any]]:
    return procesar_datos_excel(
        filas=filas,
        header_row_1based=header_row_1based,
        col_indices=col_indices,
        mapa_col_idx=mapa_col_idx,
        apu_sheets=apu_sheets,
        expandir_apu=expandir_apu,
        cols_periodo_matricial=cols_periodo_matricial,
    )


@st.cache_data(show_spinner=False)
def cached_generar_demo() -> pd.DataFrame:
    return generar_datos_demo()


@st.cache_data(show_spinner=False)
def cached_leer_ifc(file_bytes: bytes, param_candidatos: tuple[str, ...]) -> list[dict[str, Any]]:
    return leer_modelo_ifc(file_bytes, list(param_candidatos))


@st.cache_data(show_spinner=False)
def cached_modelo_bim_demo(df_presupuesto: pd.DataFrame) -> list[dict[str, Any]]:
    return generar_modelo_bim_demo(df_presupuesto)


# ---------------------------------------------------------------------------
# Aplicación Principal
# ---------------------------------------------------------------------------
def main() -> None:
    aplicar_estilos_prisma()

    # -----------------------------------------------------------------------
    # Sidebar 1: Origen de Datos (Presupuesto / Metrados / Navisworks)
    # -----------------------------------------------------------------------
    with st.sidebar:
        if LOGO_PRISMA_PATH.exists():
            st.image(str(LOGO_PRISMA_PATH), use_container_width=True)
        else:
            st.markdown("### 🏗️ PRISMA SpA Constructora")

        st.header("1. Presupuesto / Metrados")
        modo_demo = st.checkbox(
            "Cargar datos de ejemplo (Edificación 5D)",
            value=False,
            help="Genera un presupuesto realista con recursos, fechas, PV y EV.",
        )

        archivo_subido = st.file_uploader(
            "Excel de Presupuesto / Navisworks (.xlsx / .xls)",
            type=["xlsx", "xls"],
            disabled=modo_demo,
            help="Soporta libros Anexo N° 4 con APU, Navisworks Quantification, Presto o planillas propias.",
        )
        if modo_demo:
            archivo_subido = None

        st.subheader("Modelo BIM (IFC)")
        ifc_subido = st.file_uploader(
            "Subir modelo IFC (.ifc)",
            type=["ifc"],
            help="Lee geometría 3D, cantidades y parámetros de Revit.",
        )

        with st.container(border=True):
            st.markdown("**Archivos del repositorio**")
            st.caption("Activa uno o ambos archivos para usarlos en este proyecto.")
            usar_local = False
            if ARCHIVO_LOCAL_DEFECTO.is_file():
                usar_local = st.checkbox(
                    f"Excel · {ARCHIVO_LOCAL_DEFECTO.name}",
                    value=False,
                    disabled=(modo_demo or archivo_subido is not None),
                    help="Carga el presupuesto incluido en el repositorio.",
                )
            else:
                st.caption(f"No se encontró el Excel: {ARCHIVO_LOCAL_DEFECTO.name}")

            usar_ifc_local = False
            if ARCHIVO_IFC_LOCAL_DEFECTO.is_file():
                usar_ifc_local = st.checkbox(
                    f"IFC · {ARCHIVO_IFC_LOCAL_DEFECTO.name}",
                    value=False,
                    disabled=(ifc_subido is not None),
                    help="Procesa el modelo IFC del repositorio al activarlo.",
                )
            else:
                st.caption(f"No se encontró el IFC: {ARCHIVO_IFC_LOCAL_DEFECTO.name}")

        usar_bim_demo = st.checkbox(
            "Usar modelo BIM 3D de demostración",
            value=(ifc_subido is None and not usar_ifc_local),
            disabled=(ifc_subido is not None or usar_ifc_local),
            help="Genera un edificio 3D vinculado automáticamente a los códigos de tu presupuesto.",
        )
        param_personalizado = st.text_input(
            "Parámetro compartido Revit → IFC",
            value="Código de Partida, Ítem EDT",
            help="Acepta Código de Partida, Ítem EDT o Comentarios; admite varios códigos separados por punto y coma.",
        )
        param_candidatos = tuple(
            dict.fromkeys(
                [p.strip() for p in param_personalizado.split(",") if p.strip()] + PARAMETROS_REVIT_DEFECTO
            )
        )

    df_datos = pd.DataFrame()
    df_pie = pd.DataFrame()
    metadatos: dict[str, str] = {}
    info_extra: dict[str, Any] = {"formulas_vacias": 0, "expandido_apu": False}
    nombre_fuente = "Proyecto Demo Edificación PRISMA"
    modo_badge = "MODO DEMO BIM 5D"

    if modo_demo:
        df_datos = cached_generar_demo()
        metadatos = {
            "Proyecto": "Edificio Corporativo PRISMA (Demo 5D)",
            "Ubicación": "Concepción, Región del Biobío",
        }
    else:
        if archivo_subido is None and not usar_local:
            render_banner_corporativo(
                "Usa el Excel del repositorio, sube otro archivo o activa el Modo Demo para iniciar.",
                "ESPERANDO DATOS",
            )
            st.info(
                "Activa **Excel** para cargar el presupuesto. Si también quieres revisar el modelo, activa **IFC**; puedes seleccionar ambos archivos del repositorio a la vez."
            )
            inicio_excel, inicio_ifc = st.columns(2)
            with inicio_excel:
                with st.container(border=True):
                    st.markdown("#### 📊 Presupuesto y metrados")
                    st.caption(
                        "Usa el Excel del repositorio, sube tu propio `.xlsx`/`.xls` o activa los datos de ejemplo."
                    )
            with inicio_ifc:
                with st.container(border=True):
                    st.markdown("#### 🧱 Modelo BIM")
                    st.caption(
                        "Activa el IFC del repositorio o sube un `.ifc`. El modelo es opcional para explorar el presupuesto."
                    )
            st.warning(
                "⏳ El Excel y, especialmente, los IFC grandes pueden tardar en procesarse. "
                "Mantén la página abierta mientras aparece el indicador de carga."
            )
            st.stop()

        try:
            if archivo_subido is not None:
                file_bytes = archivo_subido.getvalue()
                nombre_fuente = archivo_subido.name
            else:
                file_bytes = ARCHIVO_LOCAL_DEFECTO.read_bytes()
                nombre_fuente = ARCHIVO_LOCAL_DEFECTO.name
        except Exception as exc:
            st.error(f"No se pudo leer el archivo Excel: {exc}")
            st.stop()

        try:
            with st.spinner("Cargando libro Excel con openpyxl..."):
                paquete = cached_leer_libro(file_bytes, nombre_fuente, hoja_objetivo=None)
        except Exception as exc:
            st.error(f"Error al abrir el libro Excel: {exc}")
            st.stop()

        sheetnames: list[str] = paquete["sheetnames"]
        with st.sidebar:
            hoja_defecto = paquete["hoja"]
            hoja_sel = st.selectbox("Hoja de cálculo", options=sheetnames, index=sheetnames.index(hoja_defecto))

        if hoja_sel != paquete["hoja"]:
            try:
                with st.spinner(f"Cargando hoja '{hoja_sel}'..."):
                    paquete = cached_leer_libro(file_bytes, nombre_fuente, hoja_objetivo=hoja_sel)
            except Exception as exc:
                st.error(f"No se pudo leer la hoja '{hoja_sel}': {exc}")
                st.stop()

        filas_crudas = paquete["filas"]
        if not filas_crudas:
            st.warning("La hoja seleccionada está vacía.")
            st.stop()

        with st.sidebar:
            st.header("2. Mapeo de Columnas")
            fila_auto = detectar_fila_encabezado(filas_crudas)
            auto_hdr = st.checkbox("Detectar fila de encabezados", value=True)
            fila_hdr = (
                fila_auto
                if auto_hdr
                else int(
                    st.number_input(
                        "Fila de encabezados (1-based)",
                        min_value=1,
                        max_value=max(1, len(filas_crudas)),
                        value=fila_auto,
                    )
                )
            )
            if auto_hdr:
                st.caption(f"Encabezados detectados en **fila {fila_hdr}**.")

            fila_hdr_tuple = filas_crudas[fila_hdr - 1]
            max_cols = max(len(fila_hdr_tuple), max((len(r) for r in filas_crudas[:50]), default=0))
            etiquetas_cols, mapa_col_idx = construir_opciones_columnas(fila_hdr_tuple, max_cols)
            sugerencias = sugerir_mapeo_columnas(etiquetas_cols)

            expandir_apu = False
            if paquete["tiene_estructura_apu"]:
                expandir_apu = st.checkbox(
                    f"Vincular hojas APU ({len(paquete['apu_sheets'])} hojas)",
                    value=True,
                    help="Desglosa Materiales, Mano de Obra, Equipos y Subcontratos desde cada hoja APU.",
                )

            opciones_map = ["(Ninguna)"] + etiquetas_cols
            cols_seleccionadas_nombres: set[str] = set()

            def mapear_campo(label: str, rol: str) -> int | None:
                sug = sugerencias.get(rol)
                idx = opciones_map.index(sug) if sug in opciones_map else 0
                sel = st.selectbox(label, options=opciones_map, index=idx, key=f"map_{rol}_{hoja_sel}")
                if sel != "(Ninguna)":
                    cols_seleccionadas_nombres.add(sel)
                    return mapa_col_idx[sel]
                return None

            with st.expander("Mapeador dinámico (Navisworks / Presto / Excel)", expanded=False):
                col_indices = {
                    "codigo": mapear_campo("Código / ID Partida", "codigo"),
                    "partida": mapear_campo("Partida / Actividad", "partida"),
                    "capitulo": mapear_campo("Capítulo / Especialidad / WBS", "capitulo"),
                    "recurso": mapear_campo("Recurso / Insumo", "recurso"),
                    "tipo_recurso": mapear_campo("Tipo de Recurso", "tipo_recurso"),
                    "unidad": mapear_campo("Unidad de Medida", "unidad"),
                    "cantidad": mapear_campo("Cantidad / Metrado", "cantidad"),
                    "precio_unitario": mapear_campo("Precio Unitario (PU)", "precio_unitario"),
                    "total": mapear_campo("Costo Total / Parcial", "total"),
                    "fecha": mapear_campo("Fecha / Periodo (Opcional)", "fecha"),
                    "costo_real": mapear_campo("Costo Real / EV (Opcional)", "costo_real"),
                }

        cols_matriciales = (
            detectar_columnas_periodos_matriciales(etiquetas_cols, cols_seleccionadas_nombres)
            if col_indices["fecha"] is None
            else []
        )

        try:
            df_datos, df_pie, info_extra = cached_procesar_excel(
                filas=filas_crudas,
                header_row_1based=fila_hdr,
                col_indices=col_indices,
                mapa_col_idx=mapa_col_idx,
                apu_sheets=paquete["apu_sheets"],
                expandir_apu=expandir_apu,
                cols_periodo_matricial=cols_matriciales,
            )
            metadatos = extraer_metadatos_proyecto(filas_crudas, fila_hdr)
        except Exception as exc:
            st.error(f"Error al procesar la estructura del presupuesto: {exc}")
            st.stop()

        modo_badge = (
            f"BIM 5D · ANEXO N° 4 ({info_extra['partidas_apu_vinculadas']} APU)"
            if info_extra.get("expandido_apu")
            else f"HOJA: {hoja_sel}"
        )

    if df_datos.empty:
        st.warning("No se encontraron registros válidos. Ajusta la fila de encabezado o el mapeo de columnas.")
        st.stop()

    elementos_ifc: list[dict[str, Any]] = []
    fuente_bim = "Sin modelo IFC"
    if ifc_subido is not None or usar_ifc_local:
        if not HAS_IFCOPENSHELL:
            st.error("`ifcopenshell` no está instalado para leer archivos `.ifc`.")
        else:
            try:
                if ifc_subido is not None:
                    ifc_nombre = ifc_subido.name
                    ifc_bytes = ifc_subido.getvalue()
                else:
                    ifc_nombre = ARCHIVO_IFC_LOCAL_DEFECTO.name
                    ifc_bytes = ARCHIVO_IFC_LOCAL_DEFECTO.read_bytes()

                with st.spinner(f"Extrayendo geometría y parámetros de '{ifc_nombre}'..."):
                    elementos_ifc = cached_leer_ifc(ifc_bytes, param_candidatos)
                fuente_bim = ifc_nombre
            except Exception as exc:
                st.error(f"Error al procesar el archivo IFC: {exc}")
    elif usar_bim_demo:
        elementos_ifc = cached_modelo_bim_demo(df_datos)
        fuente_bim = "Modelo 3D Demo PRISMA (vinculado)"

    # -----------------------------------------------------------------------
    # Sidebar 4: Filtros Globales & Curva S
    # -----------------------------------------------------------------------
    with st.sidebar:
        st.header("4. Filtros Globales")
        caps_disp = list(dict.fromkeys(df_datos["Capítulo"].tolist()))
        caps_sel = st.multiselect("Capítulo / Especialidad", options=caps_disp, default=caps_disp)

        tipos_disp = sorted(df_datos["Tipo_Recurso"].unique().tolist())
        tipos_sel = st.multiselect("Tipo de Recurso", options=tipos_disp, default=tipos_disp)

        unidades_disp = sorted(df_datos["Unidad"].unique().tolist(), key=lambda x: (0 if x == "M2" else 1, x))
        unidades_sel = st.multiselect("Unidad de Medida", options=unidades_disp, default=unidades_disp)

        buscador = st.text_input("Buscar partida o recurso", placeholder="Ej. Hormigón, 2.6, Muro…").strip()

        st.header("5. Parámetros Curva S")
        tiene_fechas_reales = df_datos["Fecha"].notna().any()
        if not tiene_fechas_reales:
            c_f1, c_f2 = st.columns(2)
            with c_f1:
                fecha_ini_sim = st.date_input("Inicio", value=dt.date(2026, 3, 1))
            with c_f2:
                fecha_fin_sim = st.date_input("Término", value=dt.date(2026, 10, 31))
            modelo_sim = st.selectbox(
                "Distribución temporal",
                options=["Secuencial por Capítulos (WBS)", "Curva S Logística (PMO típica)", "Uniforme / Lineal"],
            )
        else:
            fecha_ini_sim = dt.date(2026, 1, 1)
            fecha_fin_sim = dt.date(2026, 12, 31)
            modelo_sim = "Secuencial por Capítulos (WBS)"

    # Aplicar filtros globales
    mask = (
        df_datos["Capítulo"].isin(caps_sel)
        & df_datos["Tipo_Recurso"].isin(tipos_sel)
        & df_datos["Unidad"].isin(unidades_sel)
    )
    if buscador:
        pat = re.escape(normalizar_texto(buscador))
        mask = mask & (
            df_datos["Partida"].map(normalizar_texto).str.contains(pat, regex=True)
            | df_datos["Recurso"].map(normalizar_texto).str.contains(pat, regex=True)
            | df_datos["Código"].map(normalizar_texto).str.contains(pat, regex=True)
        )

    df_filt = df_datos[mask].copy()

    # Vincular BIM con el presupuesto completo y/o filtrado
    df_bim_elem, df_bim_rec = vincular_elementos_bim_con_apu(elementos_ifc, df_datos)

    # Banner corporativo
    meta_str = f"<b>Presupuesto:</b> {nombre_fuente} &nbsp;|&nbsp; <b>BIM:</b> {fuente_bim}"
    for k, v in metadatos.items():
        meta_str += f" &nbsp;|&nbsp; <b>{k}:</b> {v}"
    render_banner_corporativo(meta_str, modo_badge)

    if info_extra.get("formulas_vacias", 0) > 0:
        st.warning(
            f"Se detectaron {info_extra['formulas_vacias']} filas con fórmulas sin valor cacheado en `data_only=True`. "
            "Guarda el libro desde Excel para evaluar todos los totales."
        )

    if df_filt.empty:
        st.warning("Los filtros actuales no devuelven registros. Amplía la selección en la barra lateral.")
        st.stop()

    # -----------------------------------------------------------------------
    # Panel Superior de KPIs
    # -----------------------------------------------------------------------
    total_presupuesto = df_filt["Total"].sum()
    partidas_activas = df_filt[["Código", "Partida"]].drop_duplicates().shape[0]
    recursos_unicos = df_filt["Recurso"].nunique()

    rank_recursos = df_filt.groupby("Recurso", as_index=False)["Total"].sum().sort_values("Total", ascending=False)
    top_rec_nombre = str(rank_recursos.iloc[0]["Recurso"]) if not rank_recursos.empty else "N/A"
    top_rec_pct = (rank_recursos.iloc[0]["Total"] / total_presupuesto * 100.0) if (not rank_recursos.empty and total_presupuesto > 0) else 0.0

    por_tipo = df_filt.groupby("Tipo_Recurso")["Total"].sum()
    pct_mat = (por_tipo.get("Materiales", 0.0) / total_presupuesto * 100.0) if total_presupuesto > 0 else 0.0
    pct_mo = (por_tipo.get("Mano de Obra", 0.0) / total_presupuesto * 100.0) if total_presupuesto > 0 else 0.0

    n_bim_tot = len(df_bim_elem)
    n_bim_ok = int((df_bim_elem["Estado_Vinculacion"] == "✅ Vinculado").sum()) if not df_bim_elem.empty else 0
    pct_bim = (n_bim_ok / n_bim_tot * 100.0) if n_bim_tot > 0 else 0.0

    k1, k2, k3, k4, k5, k6 = st.columns([1.4, 0.78, 0.78, 1.0, 1.0, 0.95])
    k1.metric("Presupuesto Directo", formato_moneda(total_presupuesto, 0))
    k2.metric("Partidas", f"{partidas_activas:,}".replace(",", "."))
    k3.metric("Recursos", f"{recursos_unicos:,}".replace(",", "."))
    k4.metric("Recurso Líder", f"{top_rec_pct:.1f}%", delta=acortar_etiqueta(top_rec_nombre, 24), delta_color="off")
    k5.metric("Mats. / M. Obra", f"{pct_mat:.0f}% / {pct_mo:.0f}%", delta="Participación", delta_color="off")
    k6.metric("Trazabilidad BIM", f"{pct_bim:.0f}%", delta=f"{n_bim_ok}/{n_bim_tot} elem.", delta_color="off")

    if not df_pie.empty:
        with st.expander("💼 Resumen Económico Oficial del Presupuesto (Pie)", expanded=False):
            cols_pie = st.columns(min(len(df_pie), 6))
            for i, (_, r_pie) in enumerate(df_pie.iterrows()):
                cols_pie[i % len(cols_pie)].metric(
                    label=str(r_pie["Concepto"]),
                    value=formato_moneda(r_pie["Monto"], 0),
                    delta=f"Factor: {r_pie['Factor'] * 100:.2f}%" if pd.notna(r_pie["Factor"]) and r_pie["Factor"] < 1 else None,
                )

    # -----------------------------------------------------------------------
    # Módulos complementarios de gestión de recursos y clasificación BIM.
    # -----------------------------------------------------------------------
    st.caption(
        "Módulo 1 analiza cantidades y recursos del presupuesto; Módulo 2 vincula "
        "los elementos IFC con sus partidas mediante el Código de Partida."
    )
    modules = st.tabs(["📊 Módulo 1 · Recursos", "🏗️ Módulo 2 · Gestión IFC"])
    with modules[0]:
        resource_tabs = st.tabs(
            ["Dashboard", "Partidas / Cantidades", "APU por Partida", "Pareto", "Curva S", "Escenarios / Calidad"]
        )
    with modules[1]:
        ifc_tabs = st.tabs(["Visor y Clasificación", "Flujo Revit → IFC"])

    # =======================================================================
    # MÓDULO 2: Visor 3D BIM + Integración Elemento IFC <-> Partida <-> APU
    # =======================================================================
    with ifc_tabs[0]:
        st.subheader("Módulo 2 · Gestión BIM — IFC")
        st.caption("Carga el modelo IFC, consulta la clasificación y detecta elementos sin Código de Partida.")
        if df_bim_elem.empty:
            st.info("Sube un archivo `.ifc` o activa el modelo BIM 3D de demostración en la barra lateral.")
        else:
            b_col1, b_col2, b_col3, b_col4 = st.columns([1.1, 1.1, 1.2, 1.2])
            niveles_bim = sorted(df_bim_elem["Nivel"].unique().tolist())
            tipos_bim = sorted(df_bim_elem["Tipo_IFC"].unique().tolist())
            with b_col1:
                niv_sel = st.multiselect("Nivel / Piso IFC", options=niveles_bim, default=niveles_bim)
            with b_col2:
                tipo_ifc_sel = st.multiselect("Entidad IFC", options=tipos_bim, default=tipos_bim)
            with b_col3:
                estados_disp = df_bim_elem["Estado_Vinculacion"].unique().tolist()
                est_sel = st.multiselect("Estado BIM-APU", options=estados_disp, default=estados_disp)
            with b_col4:
                color_por = st.selectbox(
                    "Colorear modelo 3D por",
                    options=["Estado_Vinculacion", "Capítulo", "Tipo_IFC", "Nivel", "Costo_Elemento"],
                    format_func=lambda x: {
                        "Estado_Vinculacion": "Estado de vinculación BIM-APU",
                        "Capítulo": "Capítulo / Especialidad",
                        "Tipo_IFC": "Tipo de entidad IFC",
                        "Nivel": "Nivel / Piso",
                        "Costo_Elemento": "Costo asignado ($)",
                    }[x],
                )

            df_bim_vis = df_bim_elem[
                df_bim_elem["Nivel"].isin(niv_sel)
                & df_bim_elem["Tipo_IFC"].isin(tipo_ifc_sel)
                & df_bim_elem["Estado_Vinculacion"].isin(est_sel)
            ].copy()

            if df_bim_vis.empty:
                st.warning("Los filtros BIM actuales no muestran elementos 3D.")
            else:
                if "bim_gid_sel" not in st.session_state or st.session_state["bim_gid_sel"] not in df_bim_vis["GlobalId"].values:
                    vinculados = df_bim_vis[df_bim_vis["Estado_Vinculacion"] == "✅ Vinculado"]
                    st.session_state["bim_gid_sel"] = str(
                        vinculados.iloc[0]["GlobalId"] if not vinculados.empty else df_bim_vis.iloc[0]["GlobalId"]
                    )

                # Selector explícito + captura de clic en el gráfico 3D
                opciones_elem = [
                    f"{r['Nombre']} [{r['Tipo_IFC']}] · Partida: {r['Código_Partida'] or 'Sin código'}"
                    for _, r in df_bim_vis.iterrows()
                ]
                gids_vis = df_bim_vis["GlobalId"].tolist()

                col_3d, col_insp = st.columns([1.45, 1.05])
                with col_3d:
                    idx_actual = gids_vis.index(st.session_state["bim_gid_sel"])
                    elem_elegido_lbl = st.selectbox(
                        "Seleccionar geometría / elemento constructivo",
                        options=opciones_elem,
                        index=idx_actual,
                    )
                    gid_dropdown = gids_vis[opciones_elem.index(elem_elegido_lbl)]
                    if gid_dropdown != st.session_state["bim_gid_sel"]:
                        st.session_state["bim_gid_sel"] = gid_dropdown

                    fig_3d = grafico_modelo_3d_bim(
                        df_elementos=df_bim_vis,
                        elementos_raw=elementos_ifc,
                        color_por=color_por,
                        selected_global_id=st.session_state["bim_gid_sel"],
                    )
                    evento_3d = st.plotly_chart(
                        fig_3d,
                        use_container_width=True,
                        on_select="rerun",
                        selection_mode="points",
                        key="visor_3d_plotly",
                    )
                    # Si el usuario hizo clic sobre un punto del modelo 3D, actualizar elemento seleccionado
                    if evento_3d and getattr(evento_3d, "selection", None):
                        pts = evento_3d.selection.get("points", [])
                        if pts and "customdata" in pts[0]:
                            gid_clic = pts[0]["customdata"]
                            if isinstance(gid_clic, list):
                                gid_clic = gid_clic[0]
                            if gid_clic in gids_vis and gid_clic != st.session_state["bim_gid_sel"]:
                                st.session_state["bim_gid_sel"] = gid_clic
                                st.rerun()

                with col_insp:
                    gid_activo = st.session_state["bim_gid_sel"]
                    el_row = df_bim_vis[df_bim_vis["GlobalId"] == gid_activo].iloc[0]

                    st.subheader(f"🔎 Ficha BIM 5D: {el_row['Nombre']}")
                    st.caption(
                        f"**GlobalId:** `{el_row['GlobalId']}` · **Entidad:** `{el_row['Tipo_IFC']}` · **Nivel:** {el_row['Nivel']}"
                    )
                    st.info(
                        f"**Estado:** {el_row['Estado_Vinculacion']}\n\n"
                        f"**Parámetro leído (`{el_row['Fuente_Parametro']}`):** `{el_row['Código_Partida'] or '—'}`\n\n"
                        f"**Partida asociada:** {el_row['Partida']}  \n"
                        f"**Capítulo / Especialidad:** {el_row['Capítulo']}"
                    )

                    m_b1, m_b2, m_b3 = st.columns(3)
                    cantidad_elemento = (
                        "Ver detalle por APU"
                        if el_row["Unidad"] == "Por APU"
                        else f"{formato_numero(el_row['Cantidad_Elemento'], 2)} {el_row['Unidad']}"
                    )
                    m_b1.metric("Cantidad Elemento", cantidad_elemento)
                    m_b2.metric("Área / Volumen", f"{el_row['Area_m2']:.1f} m²", delta=f"{el_row['Volumen_m3']:.2f} m³", delta_color="off")
                    m_b3.metric("Costo Elemento", formato_moneda(el_row["Costo_Elemento"], 0))

                    st.markdown("##### 🧱 Recursos requeridos del APU para este elemento")
                    if el_row["Unidad"] == "Por APU":
                        st.caption("El elemento tiene varios códigos; las cantidades se muestran separadas por partida.")
                    rec_elem = (
                        df_bim_rec[df_bim_rec["GlobalId"] == gid_activo].copy()
                        if not df_bim_rec.empty
                        else pd.DataFrame()
                    )
                    if rec_elem.empty:
                        st.warning("Este elemento no tiene recursos APU vinculados (verifica el parámetro exportado y los códigos del presupuesto).")
                    else:
                        st.dataframe(
                            rec_elem[
                                [
                                    "Código_Partida",
                                    "Partida",
                                    "Tipo_Recurso",
                                    "Recurso",
                                    "Unidad",
                                    "Cantidad_Elemento",
                                    "Costo_Elemento",
                                ]
                            ].sort_values("Costo_Elemento", ascending=False),
                            use_container_width=True,
                            hide_index=True,
                            column_config={
                                "Tipo_Recurso": st.column_config.TextColumn("Tipo"),
                                "Cantidad_Elemento": st.column_config.NumberColumn("Consumo", format="%.2f"),
                                "Costo_Elemento": st.column_config.NumberColumn("Costo ($)", format="$ %.0f"),
                            },
                        )

                with st.expander("📋 Tabla completa de elementos IFC vinculados al presupuesto", expanded=False):
                    st.dataframe(
                        df_bim_vis[
                            [
                                "GlobalId", "Nombre", "Tipo_IFC", "Nivel", "Código_Partida",
                                "Estado_Vinculacion", "Partida", "Cantidad_Elemento", "Unidad", "Costo_Elemento",
                            ]
                        ],
                        use_container_width=True,
                        hide_index=True,
                        column_config={
                            "Cantidad_Elemento": st.column_config.NumberColumn("Cant. Elemento", format="%.2f"),
                            "Costo_Elemento": st.column_config.NumberColumn("Costo Elemento", format="$ %.0f"),
                        },
                    )

    # =======================================================================
    # MÓDULO 1: Presupuesto y Cantidades por Partida
    # =======================================================================
    with resource_tabs[1]:
        insumo_rastrear = st.text_input(
            "Rastreador de partida o recurso",
            value="",
            key="rastreador_insumo",
            placeholder="Ej. Hormigón, Carpintero, OSB, 2.6",
        ).strip()

        df_tab2 = df_filt.copy()
        if insumo_rastrear:
            pat_ins = re.escape(normalizar_texto(insumo_rastrear))
            df_tab2 = df_tab2[
                df_tab2["Recurso"].map(normalizar_texto).str.contains(pat_ins, regex=True)
                | df_tab2["Partida"].map(normalizar_texto).str.contains(pat_ins, regex=True)
                | df_tab2["Código"].map(normalizar_texto).str.contains(pat_ins, regex=True)
            ]
            if df_tab2.empty:
                st.warning(f"No se encontraron partidas o recursos para '{insumo_rastrear}'.")
            else:
                imp = df_tab2["Total"].sum()
                st.success(
                    f"Impacto acumulado para **'{insumo_rastrear}'**: **{formato_moneda(imp, 0)}** "
                    f"({(imp / total_presupuesto * 100.0 if total_presupuesto else 0):.2f}%) en "
                    f"**{df_tab2[['Código', 'Partida']].drop_duplicates().shape[0]} partidas**."
                )

        if not df_tab2.empty:
            total_t2 = df_tab2["Total"].sum()
            df_vista = df_tab2[
                ["Capítulo", "Código", "Partida", "Tipo_Recurso", "Recurso", "Unidad", "Cantidad", "Precio_Unitario", "Total"]
            ].copy()
            df_vista["Incidencia (%)"] = df_vista["Total"] / total_t2 * 100.0 if total_t2 > 0 else 0.0

            st.dataframe(
                df_vista,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Capítulo": st.column_config.TextColumn("Capítulo / Especialidad", width="medium"),
                    "Código": st.column_config.TextColumn("Código", width="small"),
                    "Partida": st.column_config.TextColumn("Partida / Actividad", width="large"),
                    "Tipo_Recurso": st.column_config.TextColumn("Tipo", width="small"),
                    "Recurso": st.column_config.TextColumn("Recurso / Insumo", width="large"),
                    "Unidad": st.column_config.TextColumn("Und.", width="small"),
                    "Cantidad": st.column_config.NumberColumn("Cantidad", format="%.2f"),
                    "Precio_Unitario": st.column_config.NumberColumn("Precio Unitario", format="$ %.0f"),
                    "Total": st.column_config.NumberColumn("Costo Total", format="$ %.0f"),
                    "Incidencia (%)": st.column_config.ProgressColumn(
                        "Incidencia",
                        format="%.2f%%",
                        min_value=0.0,
                        max_value=max(float(df_vista["Incidencia (%)"].max()), 1.0),
                    ),
                },
            )

            with st.expander("🗂️ Vista Jerárquica Agrupada (Capítulo → Partida)", expanded=False):
                res_jer = (
                    df_tab2.groupby(["Capítulo", "Código", "Partida"], as_index=False)
                    .agg(Recursos=("Recurso", "nunique"), Costo_Total=("Total", "sum"))
                    .sort_values(["Capítulo", "Código"])
                )
                res_jer["% Incidencia"] = res_jer["Costo_Total"] / total_t2 * 100.0 if total_t2 > 0 else 0.0
                st.dataframe(res_jer, use_container_width=True, hide_index=True)

            st.download_button(
                "⬇️ Exportar estructuración a Excel (.xlsx)",
                data=exportar_excel_estructurado(df_vista),
                file_name=f"{Path(nombre_fuente).stem}_PRISMA_BIM5D.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

    # =======================================================================
    # MÓDULO 1: Recursos asociados a cada Partida (APU)
    # =======================================================================
    with resource_tabs[2]:
        partidas_disp = df_filt[["Código", "Partida"]].drop_duplicates().sort_values(["Código", "Partida"])
        partidas_disp["_Etiqueta"] = partidas_disp["Código"].astype(str) + " — " + partidas_disp["Partida"].astype(str)
        partida_sel = st.selectbox("Seleccione una partida", options=partidas_disp["_Etiqueta"].tolist())
        codigo_sel = partida_sel.split(" — ", 1)[0]
        df_apu = df_filt[df_filt["Código"].astype(str) == codigo_sel].copy()

        costo_apu = df_apu["Total"].sum()
        recursos_apu = df_apu["Recurso"].nunique()
        por_tipo_apu = df_apu.groupby("Tipo_Recurso", as_index=False)["Total"].sum().sort_values("Total", ascending=False)

        c1, c2, c3 = st.columns(3)
        c1.metric("Costo directo de la partida", formato_moneda(costo_apu, 0))
        c2.metric("Recursos requeridos", f"{recursos_apu:,}".replace(",", "."))
        c3.metric("Tipos de recurso", str(df_apu["Tipo_Recurso"].nunique()))

        cc1, cc2 = st.columns([1.35, 1])
        with cc1:
            st.dataframe(
                df_apu[["Tipo_Recurso", "Recurso", "Unidad", "Cantidad", "Precio_Unitario", "Total"]].sort_values(
                    "Total", ascending=False
                ),
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Cantidad": st.column_config.NumberColumn("Cantidad", format="%.2f"),
                    "Precio_Unitario": st.column_config.NumberColumn("Precio Unitario", format="$ %.0f"),
                    "Total": st.column_config.NumberColumn("Costo Total", format="$ %.0f"),
                },
            )
        with cc2:
            fig_apu = px.pie(por_tipo_apu, names="Tipo_Recurso", values="Total", hole=0.55, color_discrete_sequence=PRISMA_PALETTE)
            fig_apu.update_layout(title="Composición del APU", height=400, margin=dict(t=50, b=20))
            st.plotly_chart(fig_apu, use_container_width=True)

    # =======================================================================
    # MÓDULO 1: Dashboard global y distribución de recursos
    # =======================================================================
    with resource_tabs[0]:
        st.subheader("Módulo 1 · Gestión de Recursos y Cantidades")
        st.caption("Analiza los recursos asociados a partidas y especialidades a partir del Excel de presupuesto o Navisworks.")
        st.subheader("📦 Listado Global de Consumos y Abastecimiento")
        res_abast = (
            df_filt.groupby(["Recurso", "Tipo_Recurso", "Unidad"], as_index=False)
            .agg(Cantidad_Total=("Cantidad", "sum"), Costo_Total=("Total", "sum"), Partidas=("Código", "nunique"))
            .sort_values("Costo_Total", ascending=False)
        )
        res_abast["Precio_Ponderado"] = res_abast["Costo_Total"] / res_abast["Cantidad_Total"].where(
            res_abast["Cantidad_Total"] != 0
        )
        res_abast["Incidencia"] = res_abast["Costo_Total"] / total_presupuesto * 100.0 if total_presupuesto > 0 else 0.0

        st.dataframe(
            res_abast,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Cantidad_Total": st.column_config.NumberColumn("Consumo Total", format="%.2f"),
                "Costo_Total": st.column_config.NumberColumn("Costo Total", format="$ %.0f"),
                "Precio_Ponderado": st.column_config.NumberColumn("Costo / Und.", format="$ %.2f"),
                "Incidencia": st.column_config.ProgressColumn(
                    "Incidencia",
                    format="%.2f%%",
                    min_value=0.0,
                    max_value=max(float(res_abast["Incidencia"].max()), 1.0),
                ),
            },
        )

        st.divider()
        st.subheader("🏗️ Distribución de Recursos por Especialidad / Etapa Constructiva")
        dist_esp = (
            df_filt.groupby(["Capítulo", "Tipo_Recurso"], as_index=False)["Total"]
            .sum()
            .sort_values("Total", ascending=False)
        )
        fig_esp = px.bar(
            dist_esp,
            x="Capítulo",
            y="Total",
            color="Tipo_Recurso",
            barmode="stack",
            color_discrete_sequence=PRISMA_PALETTE,
            title="Consumo por Capítulo / Especialidad Constructiva y Tipo de Recurso",
        )
        fig_esp.update_layout(height=430, margin=dict(t=50, b=60), xaxis_title="", yaxis_title="Costo ($)")
        fig_esp.update_yaxes(tickformat="$,.0f", gridcolor="#E2E8F0")
        st.plotly_chart(fig_esp, use_container_width=True)

        st.download_button(
            "⬇️ Exportar listado de abastecimiento (CSV)",
            data=res_abast.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"{Path(nombre_fuente).stem}_abastecimiento.csv",
            mime="text/csv",
        )

    # =======================================================================
    # MÓDULO 1: Recursos críticos y Pareto
    # =======================================================================
    with resource_tabs[3]:
        c1, c2 = st.columns([1, 1.35])
        with c1:
            st.plotly_chart(grafico_dona_tipo_recurso(df_filt), use_container_width=True)
        with c2:
            st.plotly_chart(grafico_top15_recursos(df_filt), use_container_width=True)
        st.plotly_chart(grafico_pareto_recursos(df_filt, max_items=20), use_container_width=True)
        st.plotly_chart(grafico_treemap_jerarquico(df_filt), use_container_width=True)

    # =======================================================================
    # MÓDULO 1: Curva S y control 4D/5D
    # =======================================================================
    with resource_tabs[4]:
        c_s1, c_s2, c_s3 = st.columns([1.1, 1.1, 1.5])
        with c_s1:
            periodicidad = st.radio("Periodicidad:", options=["Mensual", "Semanal"], horizontal=True)
        with c_s2:
            vista_curva = st.radio("Vista Curva S:", options=["Monetaria ($)", "Porcentual (%)"], horizontal=True)
        with c_s3:
            tipos_curva_opts = ["Todos los Recursos"] + sorted(df_filt["Tipo_Recurso"].unique().tolist())
            tipo_curva_sel = st.selectbox("Filtrar por Tipo de Recurso:", options=tipos_curva_opts)

        df_curva_in = df_filt if tipo_curva_sel == "Todos los Recursos" else df_filt[df_filt["Tipo_Recurso"] == tipo_curva_sel]
        if df_curva_in.empty:
            st.info("No hay datos para el tipo de recurso seleccionado.")
        else:
            df_curva, es_simulada, tiene_real = construir_serie_curva_s(
                df=df_curva_in,
                periodicidad=periodicidad,
                fecha_inicio_sim=fecha_ini_sim,
                fecha_fin_sim=fecha_fin_sim,
                modelo_sim=modelo_sim,
            )
            if es_simulada:
                st.info(
                    f"Proyección generada con modelo **{modelo_sim}** entre **{fecha_ini_sim}** y **{fecha_fin_sim}**."
                )
            if not df_curva.empty:
                st.plotly_chart(
                    grafico_curva_s(df_curva, vista_porcentual=(vista_curva == "Porcentual (%)"), tiene_real=tiene_real),
                    use_container_width=True,
                )

    # =======================================================================
    # MÓDULO 1: Escenarios económicos y calidad de datos
    # =======================================================================
    with resource_tabs[5]:
        st.subheader("💱 Simulador de Sensibilidad de Precios")
        tipos_esc = ["Materiales", "Mano de Obra", "Maquinaria / Equipos", "Subcontratos", "Otros / Partida Directa"]
        variaciones: dict[str, float] = {}
        cols_esc = st.columns(len(tipos_esc))
        for i, tipo in enumerate(tipos_esc):
            if tipo in df_filt["Tipo_Recurso"].unique():
                variaciones[tipo] = cols_esc[i].slider(tipo, -30, 50, 0, 1, format="%d%%")

        df_esc = df_filt.copy()
        df_esc["Costo_Escenario"] = df_esc["Total"] * (1.0 + df_esc["Tipo_Recurso"].map(lambda x: variaciones.get(str(x), 0.0) / 100.0))
        costo_esc = df_esc["Costo_Escenario"].sum()

        e1, e2, e3 = st.columns(3)
        e1.metric("Presupuesto base", formato_moneda(total_presupuesto, 0))
        e2.metric("Presupuesto escenario", formato_moneda(costo_esc, 0))
        e3.metric("Variación", f"{((costo_esc / total_presupuesto - 1) * 100 if total_presupuesto else 0):.2f}%")

        st.divider()
        st.subheader("🛡️ Auditoría de Calidad Presupuestaria y Trazabilidad BIM 5D")
        costos_invalidos = df_filt[(df_filt["Total"].isna()) | (df_filt["Total"] <= 0)]
        cant_invalidas = df_filt[(df_filt["Cantidad"].isna()) | (df_filt["Cantidad"] <= 0)]
        bim_sin_param = df_bim_elem[df_bim_elem["Estado_Vinculacion"] == "❌ Sin parámetro Código de Partida"] if not df_bim_elem.empty else pd.DataFrame()
        bim_cod_roto = (
            df_bim_elem[
                df_bim_elem["Estado_Vinculacion"].isin(
                    ["⚠️ Código no encontrado en Presupuesto", "⚠️ Vinculación parcial"]
                )
            ]
            if not df_bim_elem.empty
            else pd.DataFrame()
        )

        diag_df = pd.DataFrame(
            [
                ("Registros con costo <= 0", len(costos_invalidos)),
                ("Registros con cantidad <= 0", len(cant_invalidas)),
                ("Elementos IFC sin parámetro 'Código de Partida'", len(bim_sin_param)),
                ("Elementos IFC con códigos sin partida en Excel", len(bim_cod_roto)),
            ],
            columns=["Control de Auditoría", "Hallazgos"],
        )
        st.dataframe(diag_df, use_container_width=True, hide_index=True)

        if not bim_sin_param.empty or not bim_cod_roto.empty:
            with st.expander("Revisar elementos IFC con problemas de trazabilidad", expanded=False):
                st.dataframe(pd.concat([bim_sin_param, bim_cod_roto], ignore_index=True), use_container_width=True, hide_index=True)

    # =======================================================================
    # MÓDULO 2: Guía de Implementación en Revit → IFC
    # =======================================================================
    with ifc_tabs[1]:
        st.subheader("⚙️ Implementación del Flujo Revit → IFC → Plataforma BIM 5D")
        st.markdown(
            """
Para garantizar la trazabilidad automática entre el modelo 3D (Revit), los metrados (Navisworks / Excel) y el presupuesto con APU:

1. **Definir el parámetro que se exportará:**
   - Ir a **Gestionar → Parámetros compartidos** y crear un archivo `.txt` de parámetros compartidos.
   - Crear el grupo `PRISMA_PMO_5D` y añadir el parámetro **`Código de Partida`** (o **`Ítem EDT`**) de tipo **Texto** (*Text*).
   - También puedes usar el campo **Comentarios** existente si contiene códigos de partida.
2. **Asignar y completar los códigos:**
   - Asignar el parámetro compartido a las categorías constructivas. Para **Código de Partida**, usar **Gestionar → Parámetros de proyecto → Añadir → Parámetro compartido**.
   - Configurar como parámetro de **Ejemplar** (*Instance*) o **Tipo**, agrupado bajo *Datos de identidad* (*Identity Data*).
   - Marcar todas las categorías constructivas: *Muros, Suelos, Pilares estructurales, Armazón estructural, Cimentación, Cubiertas, Ventanas, Puertas, Tuberías, Equipos*.
   - Escribir los códigos exactos de la columna `ITEM` del Excel (ej. `3.5.1`). Si un elemento se vincula a varios APU, separarlos con punto y coma (ej. `3.5.1; 3.6.2; 3.9.1`).
3. **Validar y exportar el IFC conservando el parámetro:**
   - Opcional: exportar tablas de planificación desde Revit o cuantificación desde **Navisworks Quantification** a Excel manteniendo la columna `Código de Partida`.
   - Ir a **Archivo → Exportar → IFC → Modificar configuración → Conjuntos de propiedades**.
   - Activar **"Export user defined property sets"** y adjuntar el archivo de mapeo descargable aquí abajo.
   - Cargar el `.ifc` resultante en la barra lateral de esta plataforma.
            """
        )

        col_r1, col_r2 = st.columns(2)
        with col_r1:
            st.download_button(
                "⬇️ Descargar mapeo Revit PropertySets (.txt)",
                data=REVIT_USER_DEFINED_PSETS_TXT.encode("utf-8"),
                file_name="PRISMA_Revit_IFC_PropertySets.txt",
                mime="text/plain",
                use_container_width=True,
            )
        with col_r2:
            if HAS_IFCOPENSHELL and elementos_ifc:
                try:
                    ifc_bytes_demo = exportar_ifc_demo_bytes(elementos_ifc)
                    st.download_button(
                        "⬇️ Descargar IFC de ejemplo con 'Código de Partida' (.ifc)",
                        data=ifc_bytes_demo,
                        file_name="PRISMA_Modelo_5D_Ejemplo.ifc",
                        mime="application/octet-stream",
                        use_container_width=True,
                    )
                except Exception as exc:
                    st.warning(f"No se pudo generar el IFC de ejemplo: {exc}")


if __name__ == "__main__":
    main()
