"""Pruebas unitarias para el motor de parsing, Curva S e integración BIM 5D (IFC + APU)."""

from __future__ import annotations

import datetime as dt
import sys
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src.bim_ifc import (
    HAS_IFCOPENSHELL,
    PARAMETROS_REVIT_DEFECTO,
    _buscar_parametro_en_psets,
    exportar_ifc_demo_bytes,
    grafico_modelo_3d_bim,
    generar_modelo_bim_demo,
    leer_modelo_ifc,
    vincular_elementos_bim_con_apu,
)
from src.curva_s import construir_serie_curva_s, generar_datos_demo
from src.parser import (
    es_fila_resumen_pie,
    normalizar_item,
    normalizar_unidad_estandar,
    parsear_hoja_apu,
    parsear_numero,
)


class TestPrismaBIM5D(unittest.TestCase):
    def test_parsear_numero_y_moneda(self) -> None:
        self.assertEqual(parsear_numero("$ 4.100.000"), 4100000.0)
        self.assertEqual(parsear_numero("1.234,56"), 1234.56)
        self.assertEqual(parsear_numero("23.446"), 23.446)
        self.assertIsNone(parsear_numero("$ -"))
        self.assertEqual(parsear_numero("(1500)"), -1500.0)

    def test_normalizar_item_y_unidades(self) -> None:
        self.assertEqual(normalizar_item(1.0), "1")
        self.assertEqual(normalizar_item(dt.datetime(2026, 1, 10), "10 - LIMPIEZA"), "10.1")
        self.assertEqual(normalizar_item(dt.datetime(2026, 4, 5), "5 - PAISAJISMO"), "5.4")
        self.assertEqual(normalizar_unidad_estandar("m²"), "M2")
        self.assertEqual(normalizar_unidad_estandar("uni"), "UN")
        self.assertEqual(normalizar_unidad_estandar("U"), "UN")

    def test_resumen_pie_sin_falsos_positivos(self) -> None:
        es_pie, _ = es_fila_resumen_pie("3.1", "TOTAL pintura exterior", 100, "m2", 5000)
        self.assertFalse(es_pie)
        es_pie_real, etiqueta = es_fila_resumen_pie(None, None, "DIRECTO", None, None)
        self.assertTrue(es_pie_real)
        self.assertEqual(etiqueta, "DIRECTO")

    def test_parsear_hoja_apu_dinamico(self) -> None:
        filas_apu = [
            (None, "A- Materiales", None, None, None, None, None, None),
            (None, "Código", "Descripción Recurso", "Rendimiento", "Unidad", "% Perdida", "Costo Unitario", "Total"),
            (None, "MAT-1", "Placa OSB", 0.5, "Plancha", 1.0, 10000, 5000),
            (None, "C- Mano de Obra", None, None, None, None, None, None),
            (None, "Código", "Descripción Recurso", "Rendimiento", "Unidad", "% Perdida", "Costo Unitario", "Total"),
            (None, None, None, None, None, "Leyes Sociales", 0.5, 1000),
        ]
        recs = parsear_hoja_apu("2.9.1", "Placa", "2 - OBRA GRUESA", "M2", 10.0, 60000.0, filas_apu)
        self.assertEqual(len(recs), 2)
        self.assertAlmostEqual(sum(r["Total"] for r in recs), 60000.0)
        self.assertEqual(recs[1]["Tipo_Recurso"], "Mano de Obra")

    def test_curva_s_logistica_conserva_ev(self) -> None:
        df_demo = generar_datos_demo()
        df_sin_fecha = df_demo.copy()
        df_sin_fecha["Fecha"] = None
        res, sim, tiene_real = construir_serie_curva_s(
            df_sin_fecha, "Mensual", dt.date(2026, 3, 1), dt.date(2026, 8, 31), "Curva S Logística (PMO típica)"
        )
        self.assertTrue(sim)
        self.assertTrue(tiene_real)
        self.assertIn("EV_Acum", res.columns)

    def test_vinculacion_bim_apu_y_ifc_real(self) -> None:
        df_demo = generar_datos_demo()
        elementos_demo = generar_modelo_bim_demo(df_demo)
        df_elem, df_rec = vincular_elementos_bim_con_apu(elementos_demo, df_demo)
        self.assertGreater(len(df_elem), 10)
        self.assertGreater((df_elem["Estado_Vinculacion"] == "✅ Vinculado").sum(), 10)
        self.assertGreater(len(df_rec), 10)

        if HAS_IFCOPENSHELL:
            ifc_bytes = exportar_ifc_demo_bytes(elementos_demo)
            with patch("src.bim_ifc.MAX_TRIANGLES_IFC_VIEW", len(elementos_demo)):
                elementos_leidos = leer_modelo_ifc(ifc_bytes)
            self.assertEqual(len(elementos_leidos), len(elementos_demo))
            con_codigo = [e for e in elementos_leidos if e["Codigo_Partida"]]
            self.assertGreater(len(con_codigo), 10)
            self.assertLessEqual(sum(len(e["faces"]) for e in elementos_leidos), len(elementos_demo))

    def test_comentarios_vincula_un_elemento_a_varios_apu(self) -> None:
        codigos = ["3.5.1", "3.6.2", "3.9.1"]
        valor_comentarios = "; ".join(codigos)
        codigo_leido, fuente = _buscar_parametro_en_psets(
            {"Pset_PRISMA_Presupuesto": {"Comentarios": valor_comentarios}},
            PARAMETROS_REVIT_DEFECTO,
        )
        self.assertEqual(codigo_leido, valor_comentarios)
        self.assertEqual(fuente, "Pset_PRISMA_Presupuesto.Comentarios")

        df_presupuesto = pd.DataFrame(
            [
                {
                    "Código": codigo,
                    "Partida": f"Partida {codigo}",
                    "Capítulo": "Ventanas",
                    "Unidad_Partida": "UN",
                    "Cantidad_Partida": 1.0,
                    "Total": costo,
                    "Tipo_Recurso": "Materiales",
                    "Recurso": f"Recurso {codigo}",
                    "Unidad": "UN",
                    "Cantidad": 1.0,
                    "Precio_Unitario": costo,
                }
                for codigo, costo in zip(codigos, (100.0, 200.0, 300.0))
            ]
        )
        elemento = {
            "GlobalId": "ventana-1",
            "Nombre": "Ventana corredera",
            "Tipo_IFC": "IfcWindow",
            "Nivel": "N.P.T",
            "Codigo_Partida": codigo_leido,
            "Fuente_Parametro": fuente,
            "Area_m2": 0.0,
            "Volumen_m3": 0.0,
            "Longitud_m": 0.0,
        }

        df_elementos, df_recursos = vincular_elementos_bim_con_apu([elemento], df_presupuesto)

        fila = df_elementos.iloc[0]
        self.assertEqual(fila["Estado_Vinculacion"], "✅ Vinculado")
        self.assertEqual(fila["Código_Partida"], valor_comentarios)
        self.assertEqual(fila["Unidad"], "Por APU")
        self.assertTrue(pd.isna(fila["Cantidad_Elemento"]))
        self.assertEqual(fila["Costo_Elemento"], 600.0)
        self.assertEqual(fila["Recursos_APU"], 3)
        self.assertEqual(set(df_recursos["Código_Partida"]), set(codigos))
        self.assertEqual(df_recursos["Costo_Elemento"].sum(), 600.0)

    def test_grafico_ifc_respeta_presupuesto_global_de_triangulos(self) -> None:
        elementos_raw = [
            {
                "GlobalId": gid,
                "verts": [[0, 0, 0], [1, 0, 0], [0, 1, 0]],
                "faces": [[0, 1, 2]] * 3,
                "cx": 0.5,
                "cy": 0.5,
                "cz": 0.0,
            }
            for gid in ("elemento-1", "elemento-2")
        ]
        df_elementos = pd.DataFrame(
            [
                {
                    "GlobalId": item["GlobalId"],
                    "Nombre": item["GlobalId"],
                    "Tipo_IFC": "IfcWall",
                    "Nivel": "Nivel 1",
                    "Estado_Vinculacion": "❌ Sin parámetro Código de Partida",
                    "Costo_Elemento": 0.0,
                    "Código_Partida": "",
                    "Partida": "Sin partida asociada",
                    "Cantidad_Elemento": 0.0,
                    "Unidad": "—",
                }
                for item in elementos_raw
            ]
        )

        with patch("src.bim_ifc.MAX_TRIANGLES_IFC_VIEW", 2):
            figura = grafico_modelo_3d_bim(df_elementos, elementos_raw)

        mallas = [traza for traza in figura.data if traza.type == "mesh3d"]
        self.assertEqual(sum(len(traza.i) for traza in mallas), 2)
        self.assertEqual(len(mallas), 2)


if __name__ == "__main__":
    unittest.main()
