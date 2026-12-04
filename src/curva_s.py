"""Generación de datos de demostración y cálculo de Curvas S (PV / EV)."""

from __future__ import annotations

import datetime as dt
import numpy as np
import pandas as pd


def generar_datos_demo() -> pd.DataFrame:
    """Genera en memoria un proyecto de edificación realista con fechas, recursos, PV y EV."""
    partidas_demo = [
        ("1.1", "01. Obras Preliminares", "Instalación de faenas y cierro", "GL", 1, "2026-03-10", "Cierro perimetral OSB y malla", "Materiales", "ML", 140, 18500, 1.02),
        ("1.1", "01. Obras Preliminares", "Instalación de faenas y cierro", "GL", 1, "2026-03-15", "Cuadrilla obras preliminares", "Mano de Obra", "DÍA", 18, 42000, 1.05),
        ("1.2", "01. Obras Preliminares", "Trazado, niveles y replanteo", "M2", 950, "2026-03-22", "Estación total y topógrafo", "Subcontratos", "GL", 1, 950000, 1.00),
        ("2.1", "02. Obra Gruesa", "Excavación masiva y fundaciones", "M3", 420, "2026-04-05", "Retroexcavadora 90 HP", "Maquinaria / Equipos", "HR", 65, 58000, 1.08),
        ("2.1", "02. Obra Gruesa", "Excavación masiva y fundaciones", "M3", 420, "2026-04-12", "Jornal excavación manual", "Mano de Obra", "DÍA", 45, 34000, 1.12),
        ("2.2", "02. Obra Gruesa", "Hormigón H30 fundaciones y pilares", "M3", 285, "2026-04-25", "Hormigón H30 premezclado", "Materiales", "M3", 295, 118000, 1.03),
        ("2.2", "02. Obra Gruesa", "Hormigón H30 fundaciones y pilares", "M3", 285, "2026-05-08", "Bomba telescópica hormigón", "Maquinaria / Equipos", "HR", 28, 95000, 1.00),
        ("2.2", "02. Obra Gruesa", "Hormigón H30 fundaciones y pilares", "M3", 285, "2026-05-15", "Concretero y vibrador", "Mano de Obra", "DÍA", 60, 41000, 0.96),
        ("2.3", "02. Obra Gruesa", "Enfierradura A630-420H", "KG", 24500, "2026-05-12", "Acero A630-420H cortado y doblado", "Materiales", "KG", 25200, 1190, 1.04),
        ("2.3", "02. Obra Gruesa", "Enfierradura A630-420H", "KG", 24500, "2026-05-24", "Enfierrador especialista", "Mano de Obra", "DÍA", 140, 48000, 1.07),
        ("2.4", "02. Obra Gruesa", "Moldajes de muros y losas", "M2", 1280, "2026-06-05", "Arriendo moldaje metálico", "Maquinaria / Equipos", "M2", 1280, 9800, 1.05),
        ("2.4", "02. Obra Gruesa", "Moldajes de muros y losas", "M2", 1280, "2026-06-18", "Carpintero obra gruesa", "Mano de Obra", "DÍA", 155, 49000, 1.10),
        ("2.5", "02. Obra Gruesa", "Albañilería confinada ladrillo titan", "M2", 520, "2026-06-28", "Ladrillo fiscal / titan reforzado", "Materiales", "UN", 18200, 560, 1.01),
        ("2.5", "02. Obra Gruesa", "Albañilería confinada ladrillo titan", "M2", 520, "2026-07-05", "Albañil + ayudante", "Mano de Obra", "DÍA", 95, 45000, 0.98),
        ("3.1", "03. Terminaciones", "Cubierta metálica ZincAlum + aislación", "M2", 640, "2026-07-18", "Panel ZincAlum PV6 0.5mm", "Materiales", "M2", 672, 16900, 1.00),
        ("3.1", "03. Terminaciones", "Cubierta metálica ZincAlum + aislación", "M2", 640, "2026-07-26", "Subcontrato hojalatería y cubierta", "Subcontratos", "M2", 640, 12500, 1.04),
        ("3.2", "03. Terminaciones", "Revestimiento EIFS y pintura exterior", "M2", 980, "2026-08-10", "Sistema EIFS + malla + pasta", "Materiales", "M2", 1020, 19500, 0.97),
        ("3.2", "03. Terminaciones", "Revestimiento EIFS y pintura exterior", "M2", 980, "2026-08-22", "Pintor fachada y terminaciones", "Mano de Obra", "DÍA", 88, 43000, 0.94),
        ("3.3", "03. Terminaciones", "Porcelanato y cerámica áreas húmedas", "M2", 710, "2026-09-04", "Porcelanato 60x60 alto tráfico", "Materiales", "M2", 760, 21400, 1.06),
        ("3.3", "03. Terminaciones", "Porcelanato y cerámica áreas húmedas", "M2", 710, "2026-09-14", "Ceramista especialista", "Mano de Obra", "DÍA", 75, 48000, 1.02),
        ("3.4", "03. Terminaciones", "Ventanas termopanel aluminio", "M2", 145, "2026-09-24", "Suministro e inst. termopanel", "Subcontratos", "M2", 145, 132000, 0.95),
        ("4.1", "04. Instalaciones", "Red eléctrica, tableros y luminarias LED", "GL", 1, "2026-10-08", "Subcontrato eléctrico SEC", "Subcontratos", "GL", 1, 18500000, 0.92),
        ("4.2", "04. Instalaciones", "Instalación sanitaria agua potable y alcant.", "GL", 1, "2026-10-18", "Cañerías PPR/PVC y artefactos", "Materiales", "GL", 1, 9800000, 0.96),
        ("4.2", "04. Instalaciones", "Instalación sanitaria agua potable y alcant.", "GL", 1, "2026-10-25", "Gásfiter autorizado", "Mano de Obra", "DÍA", 65, 46000, 0.90),
    ]

    registros = []
    for cod, cap, part, u_part, c_part, f_str, rec, tipo, u_rec, c_rec, pu, f_real in partidas_demo:
        total = float(c_rec) * float(pu)
        fecha_dt = pd.to_datetime(f_str)
        costo_real = total * f_real if fecha_dt <= pd.Timestamp("2026-09-30") else 0.0
        registros.append(
            {
                "Código": cod,
                "Partida": part,
                "Capítulo": cap,
                "Unidad_Partida": u_part,
                "Cantidad_Partida": float(c_part),
                "Código_Recurso": cod,
                "Recurso": rec,
                "Tipo_Recurso": tipo,
                "Unidad": u_rec,
                "Cantidad": float(c_rec),
                "Precio_Unitario": float(pu),
                "Total": total,
                "Fecha": fecha_dt,
                "Costo_Real": costo_real,
            }
        )
    return pd.DataFrame(registros)


def construir_serie_curva_s(
    df: pd.DataFrame,
    periodicidad: str,
    fecha_inicio_sim: dt.date,
    fecha_fin_sim: dt.date,
    modelo_sim: str,
) -> tuple[pd.DataFrame, bool, bool]:
    """
    Construye la serie temporal de inversión parcial y acumulada (PV y EV si existe).
    Retorna: (df_curva, es_simulada, tiene_real).
    """
    datos = df.copy()
    tiene_real = (
        "Costo_Real" in datos.columns
        and datos["Costo_Real"].notna().any()
        and (datos["Costo_Real"].fillna(0).sum() > 0)
    )

    if datos["Fecha"].notna().any() and datos["Fecha"].dtype == object:
        fechas_parseadas = pd.to_datetime(datos["Fecha"], errors="coerce")
        if fechas_parseadas.notna().sum() >= len(datos) * 0.6:
            datos["Fecha_Dt"] = fechas_parseadas
            es_simulada = False
        else:
            agg_cols = {"Total": "sum"}
            if tiene_real:
                agg_cols["Costo_Real"] = "sum"
            res = datos.groupby("Fecha", sort=False, as_index=False).agg(agg_cols)
            res = res.rename(columns={"Fecha": "Periodo", "Total": "PV_Parcial"})
            res["PV_Acum"] = res["PV_Parcial"].cumsum()
            tot_pv = res["PV_Parcial"].sum()
            res["PV_Pct"] = (res["PV_Acum"] / tot_pv * 100.0) if tot_pv > 0 else 0.0
            if tiene_real:
                res["EV_Parcial"] = res["Costo_Real"]
                res["EV_Acum"] = res["EV_Parcial"].cumsum()
                res["EV_Pct"] = (res["EV_Acum"] / tot_pv * 100.0) if tot_pv > 0 else 0.0
            return res, False, tiene_real
    elif datos["Fecha"].notna().any():
        datos["Fecha_Dt"] = pd.to_datetime(datos["Fecha"], errors="coerce")
        es_simulada = False
    else:
        es_simulada = True
        datos["Fecha_Dt"] = pd.NaT

    if datos["Fecha_Dt"].isna().all():
        es_simulada = True
        inicio_ts = pd.Timestamp(fecha_inicio_sim)
        fin_ts = pd.Timestamp(max(fecha_fin_sim, fecha_inicio_sim + dt.timedelta(days=14)))
        total_dias = max(1, (fin_ts - inicio_ts).days)

        freq = "MS" if periodicidad == "Mensual" else "W-MON"
        periodos_idx = pd.date_range(start=inicio_ts, end=fin_ts, freq=freq)
        if len(periodos_idx) < 2:
            periodos_idx = pd.date_range(start=inicio_ts, periods=6, freq=freq)

        n_per = len(periodos_idx)
        t_norm = np.linspace(0.05, 0.95, n_per)
        if modelo_sim == "Curva S Logística (PMO típica)":
            pesos_base = np.exp(-((t_norm - 0.5) ** 2) / (2 * 0.21**2))
            pesos_base = pesos_base / pesos_base.sum()
            pv_parcial = datos["Total"].sum() * pesos_base
            res = pd.DataFrame(
                {
                    "Periodo_Dt": periodos_idx,
                    "Periodo": [
                        p.strftime("%b %Y") if periodicidad == "Mensual" else p.strftime("%d-%b-%y")
                        for p in periodos_idx
                    ],
                    "PV_Parcial": pv_parcial,
                }
            )
            res["PV_Acum"] = res["PV_Parcial"].cumsum()
            tot = res["PV_Parcial"].sum()
            res["PV_Pct"] = (res["PV_Acum"] / tot * 100.0) if tot > 0 else 0.0
            if tiene_real:
                ev_total = datos["Costo_Real"].fillna(0.0).sum()
                res["EV_Parcial"] = ev_total * pesos_base
                res["EV_Acum"] = res["EV_Parcial"].cumsum()
                res["EV_Pct"] = (res["EV_Acum"] / tot * 100.0) if tot > 0 else 0.0
            return res, True, tiene_real
        elif modelo_sim == "Secuencial por Capítulos (WBS)":
            caps = list(dict.fromkeys(datos["Capítulo"].tolist()))
            mapa_cap_idx = {c: i for i, c in enumerate(caps)}
            n_caps = max(1, len(caps))
            datos["Fecha_Dt"] = [
                inicio_ts + pd.Timedelta(days=int(((mapa_cap_idx[c] + 0.5) / n_caps) * total_dias))
                for c in datos["Capítulo"]
            ]
        else:
            datos["Fecha_Dt"] = [
                inicio_ts + pd.Timedelta(days=int(i / max(1, len(datos) - 1) * total_dias))
                for i in range(len(datos))
            ]

    datos = datos[datos["Fecha_Dt"].notna()].copy()
    if datos.empty:
        return pd.DataFrame(), es_simulada, tiene_real

    if periodicidad == "Mensual":
        datos["Periodo_Dt"] = datos["Fecha_Dt"].dt.to_period("M").dt.start_time
    else:
        datos["Periodo_Dt"] = datos["Fecha_Dt"].dt.to_period("W-MON").dt.start_time

    agg_dict: dict[str, str] = {"Total": "sum"}
    if tiene_real:
        datos["Costo_Real_Clean"] = datos["Costo_Real"].fillna(0.0)
        agg_dict["Costo_Real_Clean"] = "sum"

    res = datos.groupby("Periodo_Dt", as_index=False).agg(agg_dict).sort_values("Periodo_Dt")
    res = res.rename(columns={"Total": "PV_Parcial"})
    res["Periodo"] = res["Periodo_Dt"].dt.strftime("%b %Y" if periodicidad == "Mensual" else "%d-%b-%y")
    res["PV_Acum"] = res["PV_Parcial"].cumsum()
    tot_pv = res["PV_Parcial"].sum()
    res["PV_Pct"] = (res["PV_Acum"] / tot_pv * 100.0) if tot_pv > 0 else 0.0

    if tiene_real:
        res["EV_Parcial"] = res["Costo_Real_Clean"]
        res["EV_Acum"] = res["EV_Parcial"].cumsum()
        res["EV_Pct"] = (res["EV_Acum"] / tot_pv * 100.0) if tot_pv > 0 else 0.0

    return res.reset_index(drop=True), es_simulada, tiene_real
