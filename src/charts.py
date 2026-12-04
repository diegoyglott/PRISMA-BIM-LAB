"""Visualizaciones Plotly y exportación Excel con identidad PRISMA SpA Constructora."""

from __future__ import annotations

import io
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots

from src.parser import acortar_etiqueta

PRISMA_NAVY = "#153352"
PRISMA_NAVY_DARK = "#0E2238"
PRISMA_GOLD = "#C89236"
PRISMA_SLATE = "#5A6570"
PRISMA_PALETTE = [
    "#153352",
    "#C89236",
    "#3E6B89",
    "#64748B",
    "#9A6B21",
    "#2A4D6E",
    "#8C939A",
]


def grafico_dona_tipo_recurso(df: pd.DataFrame) -> go.Figure:
    """Gráfico de Dona: Distribución porcentual del costo por Tipo de Recurso."""
    agrupado = df.groupby("Tipo_Recurso", as_index=False)["Total"].sum().sort_values("Total", ascending=False)
    fig = px.pie(
        agrupado,
        names="Tipo_Recurso",
        values="Total",
        hole=0.55,
        color_discrete_sequence=PRISMA_PALETTE,
    )
    fig.update_traces(
        textposition="outside",
        textinfo="percent+label",
        hovertemplate="<b>%{label}</b><br>Costo: $ %{value:,.0f}<br>Participación: %{percent}<extra></extra>",
        marker=dict(line=dict(color="#FFFFFF", width=2)),
    )
    fig.update_layout(
        title=dict(text="Distribución de Costo por Tipo de Recurso", font=dict(color=PRISMA_NAVY, size=15)),
        height=440,
        margin=dict(t=60, b=55, l=35, r=35),
        legend=dict(orientation="h", yanchor="bottom", y=-0.16, xanchor="center", x=0.5),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
    )
    return fig


def grafico_top15_recursos(df: pd.DataFrame) -> go.Figure:
    """Gráfico de Barras Horizontales: Top 15 insumos más costosos del proyecto."""
    agrupado = (
        df.groupby(["Recurso", "Tipo_Recurso"], as_index=False)["Total"]
        .sum()
        .sort_values("Total", ascending=False)
        .head(15)
        .sort_values("Total", ascending=True)
    )
    total_proyecto = df["Total"].sum()
    agrupado["Incidencia"] = (agrupado["Total"] / total_proyecto * 100.0) if total_proyecto > 0 else 0.0
    agrupado["Etiqueta"] = agrupado["Recurso"].map(lambda s: acortar_etiqueta(s, 36))

    fig = px.bar(
        agrupado,
        x="Total",
        y="Etiqueta",
        color="Tipo_Recurso",
        orientation="h",
        color_discrete_sequence=PRISMA_PALETTE,
        custom_data=["Recurso", "Tipo_Recurso", "Incidencia"],
    )
    fig.update_traces(
        hovertemplate=(
            "<b>%{customdata[0]}</b><br>"
            "Tipo: %{customdata[1]}<br>"
            "Costo: $ %{x:,.0f}<br>"
            "Incidencia: %{customdata[2]:.2f}%<extra></extra>"
        )
    )
    fig.update_layout(
        title=dict(text="Top 15 Recursos / Insumos de Mayor Costo", font=dict(color=PRISMA_NAVY, size=15)),
        height=440,
        xaxis_title="Costo Total ($)",
        yaxis_title="",
        margin=dict(t=60, b=55, l=10, r=20),
        legend=dict(title="", orientation="h", yanchor="bottom", y=-0.2, xanchor="center", x=0.5),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="#FFFFFF",
    )
    fig.update_xaxes(gridcolor="#E2E8F0", tickformat="$,.0f")
    return fig


def grafico_pareto_recursos(df: pd.DataFrame, max_items: int = 20) -> go.Figure:
    """Diagrama de Pareto (80/20): Barras de costo por recurso + línea de porcentaje acumulado."""
    agrupado = (
        df[df["Total"] > 0]
        .groupby("Recurso", as_index=False)["Total"]
        .sum()
        .sort_values("Total", ascending=False)
    )
    total_global = agrupado["Total"].sum()
    top = agrupado.head(max_items).copy()
    top["Pct"] = (top["Total"] / total_global * 100.0) if total_global > 0 else 0.0
    top["Pct_Acum"] = top["Pct"].cumsum()
    top["Etiqueta"] = top["Recurso"].map(lambda s: acortar_etiqueta(s, 26))

    fig = make_subplots(specs=[[{"secondary_y": True}]])
    fig.add_trace(
        go.Bar(
            x=top["Etiqueta"],
            y=top["Total"],
            name="Costo Recurso ($)",
            marker_color=PRISMA_NAVY,
            customdata=np.stack([top["Recurso"], top["Pct"]], axis=-1),
            hovertemplate="<b>%{customdata[0]}</b><br>Costo: $ %{y:,.0f}<br>Incidencia: %{customdata[1]:.2f}%<extra></extra>",
        ),
        secondary_y=False,
    )
    fig.add_trace(
        go.Scatter(
            x=top["Etiqueta"],
            y=top["Pct_Acum"],
            name="% Acumulado",
            mode="lines+markers",
            line=dict(color=PRISMA_GOLD, width=3),
            marker=dict(size=7, color=PRISMA_GOLD, line=dict(width=1.5, color="#FFFFFF")),
            hovertemplate="<b>%{x}</b><br>Acumulado: %{y:.1f}%<extra></extra>",
        ),
        secondary_y=True,
    )
    fig.add_hline(
        y=80,
        line_dash="dot",
        line_color="#DC2626",
        annotation_text="Umbral Pareto 80%",
        annotation_position="top left",
        secondary_y=True,
    )
    fig.update_layout(
        title=dict(
            text=f"Diagrama de Pareto 80/20 — Top {len(top)} Recursos Críticos",
            font=dict(color=PRISMA_NAVY, size=15),
        ),
        hovermode="x unified",
        margin=dict(t=55, b=85, l=20, r=20),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1.0),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="#FFFFFF",
    )
    fig.update_xaxes(tickangle=-35, tickfont=dict(size=10))
    fig.update_yaxes(title_text="Costo ($)", tickformat="$,.0f", gridcolor="#E2E8F0", secondary_y=False)
    fig.update_yaxes(title_text="% Acumulado", range=[0, 108], ticksuffix="%", showgrid=False, secondary_y=True)
    return fig


def grafico_treemap_jerarquico(df: pd.DataFrame) -> go.Figure:
    """Treemap jerárquico: Capítulo -> Tipo de Recurso -> Recurso."""
    datos = df[df["Total"] > 0].copy()
    datos["Capítulo_C"] = datos["Capítulo"].map(lambda s: acortar_etiqueta(s, 32))
    datos["Recurso_C"] = datos["Recurso"].map(lambda s: acortar_etiqueta(s, 36))
    agrupado = datos.groupby(["Capítulo_C", "Tipo_Recurso", "Recurso_C"], as_index=False)["Total"].sum()

    fig = px.treemap(
        agrupado,
        path=[px.Constant("Presupuesto Directo"), "Capítulo_C", "Tipo_Recurso", "Recurso_C"],
        values="Total",
        color="Tipo_Recurso",
        color_discrete_sequence=PRISMA_PALETTE,
    )
    fig.update_traces(
        hovertemplate="<b>%{label}</b><br>Costo: $ %{value:,.0f}<br>% del Padre: %{percentParent:.1%}<br>% del Total: %{percentRoot:.1%}<extra></extra>",
        textinfo="label+percent parent",
    )
    fig.update_layout(
        title=dict(
            text="Mapa de Árbol (Treemap): Capítulo → Tipo de Recurso → Recurso",
            font=dict(color=PRISMA_NAVY, size=15),
        ),
        margin=dict(t=50, b=15, l=10, r=10),
        paper_bgcolor="rgba(0,0,0,0)",
    )
    return fig


def grafico_curva_s(df_curva: pd.DataFrame, vista_porcentual: bool, tiene_real: bool) -> go.Figure:
    """Gráfico Combinado Curva S: Barras parciales + Curva Acumulada Planificada (PV) y Real (EV)."""
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    tot_pv = df_curva["PV_Parcial"].sum()

    if vista_porcentual:
        y_bar_pv = (df_curva["PV_Parcial"] / tot_pv * 100.0) if tot_pv > 0 else 0.0
        y_line_pv = df_curva["PV_Pct"]
        titulo_y1 = "Inversión Parcial (%)"
        titulo_y2 = "Avance Acumulado (%)"
        fmt_y1 = ".1f"
        suf_y1 = "%"
        hover_bar = "<b>%{x}</b><br>Planificado Parcial: %{y:.2f}%<extra></extra>"
        hover_pv = "<b>%{x}</b><br>Curva S Planificada (PV): %{y:.2f}%<extra></extra>"
    else:
        y_bar_pv = df_curva["PV_Parcial"]
        y_line_pv = df_curva["PV_Acum"]
        titulo_y1 = "Inversión Parcial ($)"
        titulo_y2 = "Costo Acumulado ($)"
        fmt_y1 = "$,.0f"
        suf_y1 = ""
        hover_bar = "<b>%{x}</b><br>Planificado Parcial: $ %{y:,.0f}<extra></extra>"
        hover_pv = "<b>%{x}</b><br>Curva S Planificada (PV): $ %{y:,.0f}<extra></extra>"

    fig.add_trace(
        go.Bar(
            x=df_curva["Periodo"],
            y=y_bar_pv,
            name="Parcial Planificado (PV)",
            marker_color="rgba(21, 51, 82, 0.35)",
            marker_line_color=PRISMA_NAVY,
            marker_line_width=1,
            hovertemplate=hover_bar,
        ),
        secondary_y=False,
    )
    fig.add_trace(
        go.Scatter(
            x=df_curva["Periodo"],
            y=y_line_pv,
            name="Curva S Planificada (PV)",
            mode="lines+markers",
            line=dict(color=PRISMA_NAVY, width=3.2),
            marker=dict(size=7, color=PRISMA_NAVY),
            hovertemplate=hover_pv,
        ),
        secondary_y=True,
    )

    if tiene_real and "EV_Acum" in df_curva.columns:
        if vista_porcentual:
            y_bar_ev = (df_curva["EV_Parcial"] / tot_pv * 100.0) if tot_pv > 0 else 0.0
            y_line_ev = df_curva["EV_Pct"]
            hover_bar_ev = "<b>%{x}</b><br>Ejecutado Parcial: %{y:.2f}%<extra></extra>"
            hover_ev = "<b>%{x}</b><br>Curva S Real (EV): %{y:.2f}%<extra></extra>"
        else:
            y_bar_ev = df_curva["EV_Parcial"]
            y_line_ev = df_curva["EV_Acum"]
            hover_bar_ev = "<b>%{x}</b><br>Ejecutado Parcial: $ %{y:,.0f}<extra></extra>"
            hover_ev = "<b>%{x}</b><br>Curva S Real (EV): $ %{y:,.0f}<extra></extra>"

        fig.add_trace(
            go.Bar(
                x=df_curva["Periodo"],
                y=y_bar_ev,
                name="Parcial Ejecutado (EV)",
                marker_color="rgba(200, 146, 54, 0.48)",
                marker_line_color=PRISMA_GOLD,
                marker_line_width=1,
                hovertemplate=hover_bar_ev,
            ),
            secondary_y=False,
        )
        fig.add_trace(
            go.Scatter(
                x=df_curva["Periodo"],
                y=y_line_ev,
                name="Curva S Real (EV)",
                mode="lines+markers",
                line=dict(color=PRISMA_GOLD, width=3.2),
                marker=dict(size=7, symbol="diamond", color=PRISMA_GOLD),
                hovertemplate=hover_ev,
            ),
            secondary_y=True,
        )

    fig.update_layout(
        title=dict(
            text="Curva S de Control Físico / Financiero (Parcial vs. Acumulado)",
            font=dict(color=PRISMA_NAVY, size=15),
        ),
        barmode="group",
        hovermode="x unified",
        margin=dict(t=60, b=45, l=20, r=20),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1.0),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="#FFFFFF",
    )
    fig.update_yaxes(
        title_text=titulo_y1,
        tickformat=fmt_y1,
        ticksuffix=suf_y1,
        gridcolor="#E2E8F0",
        secondary_y=False,
    )
    fig.update_yaxes(
        title_text=titulo_y2,
        tickformat=".0f" if vista_porcentual else "$,.0f",
        ticksuffix="%" if vista_porcentual else "",
        range=[0, 108] if vista_porcentual else None,
        showgrid=False,
        secondary_y=True,
    )
    return fig


def exportar_excel_estructurado(df_export: pd.DataFrame) -> bytes:
    """Exporta la tabla filtrada y resúmenes por capítulo y tipo de recurso a .xlsx."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_export.to_excel(writer, index=False, sheet_name="Detalle_Recursos")
        df_export.groupby("Capítulo", as_index=False)["Total"].sum().sort_values("Total", ascending=False).to_excel(
            writer, index=False, sheet_name="Resumen_Capitulos"
        )
        df_export.groupby("Tipo_Recurso", as_index=False)["Total"].sum().sort_values("Total", ascending=False).to_excel(
            writer, index=False, sheet_name="Resumen_Tipos"
        )

        for ws in writer.sheets.values():
            for col in ws.columns:
                max_len = max((len(str(cell.value or "")) for cell in col), default=10)
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 48)

    buffer.seek(0)
    return buffer.getvalue()
