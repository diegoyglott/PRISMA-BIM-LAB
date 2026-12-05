"""Integración BIM 5D (IFC + Parámetros Compartidos Revit + Vinculación APU + Visor 3D)."""

from __future__ import annotations

import math
import re
import tempfile
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import plotly.graph_objects as go

from src.parser import normalizar_item, normalizar_texto, normalizar_unidad_estandar

try:
    import ifcopenshell
    import ifcopenshell.geom
    import ifcopenshell.util.element

    HAS_IFCOPENSHELL = True
except ImportError:
    HAS_IFCOPENSHELL = False


PRISMA_NAVY = "#153352"
PRISMA_GOLD = "#C89236"
PRISMA_TEAL = "#1F6E7A"
PRISMA_SLATE = "#64748B"
PRISMA_RED = "#B91C1C"
PRISMA_GREEN = "#0F766E"
MAX_TRIANGLES_IFC_VIEW = 50_000

BIM_PALETTE = [
    "#153352",
    "#C89236",
    "#2A6F97",
    "#0F766E",
    "#64748B",
    "#9A6B21",
    "#475569",
    "#3B82F6",
]

PARAMETROS_REVIT_DEFECTO = [
    "Código de Partida",
    "Codigo de Partida",
    "Ítem EDT",
    "Item EDT",
    "Codigo_Partida",
    "WBS",
    "Assembly Code",
    "Keynote",
    "Item",
    "Comentarios",
    "Comments",
]

REVIT_USER_DEFINED_PSETS_TXT = """# Archivo de mapeo de Parámetros Compartidos Revit -> IFC (PRISMA SpA Constructora)
# En Revit: Archivo -> Exportar -> IFC -> Modificar configuración -> Conjuntos de propiedades
# Marcar: "Export user defined property sets" y seleccionar este archivo .txt

PropertySet:\tPset_PRISMA_Presupuesto\tI\tIfcBuildingElement,IfcDistributionElement,IfcFurnishingElement
\tCódigo de Partida\tText\tCódigo de Partida
\tÍtem EDT\tText\tÍtem EDT
\tComentarios\tText\tComentarios
\tEspecialidad\tText\tEspecialidad
\tEtapa Constructiva\tText\tEtapa Constructiva
"""


def _crear_prisma_malla(
    x0: float, y0: float, z0: float, dx: float, dy: float, dz: float
) -> tuple[list[list[float]], list[list[int]]]:
    """Genera vértices y triángulos de un prisma rectangular 3D para visualización Mesh3d."""
    x1, y1, z1 = x0 + dx, y0 + dy, z0 + dz
    verts = [
        [x0, y0, z0],
        [x1, y0, z0],
        [x1, y1, z0],
        [x0, y1, z0],
        [x0, y0, z1],
        [x1, y0, z1],
        [x1, y1, z1],
        [x0, y1, z1],
    ]
    faces = [
        [0, 1, 2], [0, 2, 3],
        [4, 6, 5], [4, 7, 6],
        [0, 4, 5], [0, 5, 1],
        [1, 5, 6], [1, 6, 2],
        [2, 6, 7], [2, 7, 3],
        [3, 7, 4], [3, 4, 0],
    ]
    return verts, faces


def _crear_cubierta_dos_aguas(
    x0: float, y0: float, z0: float, dx: float, dy: float, dz_cumbrera: float, espesor: float = 0.12
) -> tuple[list[list[float]], list[list[int]]]:
    """Genera vértices y caras de una cubierta a dos aguas."""
    x1, y1 = x0 + dx, y0 + dy
    ym = (y0 + y1) / 2.0
    z_top = z0 + dz_cumbrera
    verts = [
        [x0, y0, z0], [x1, y0, z0], [x1, ym, z_top], [x0, ym, z_top], [x1, y1, z0], [x0, y1, z0],
        [x0, y0, z0 + espesor], [x1, y0, z0 + espesor], [x1, ym, z_top + espesor],
        [x0, ym, z_top + espesor], [x1, y1, z0 + espesor], [x0, y1, z0 + espesor],
    ]
    faces = [
        [0, 1, 2], [0, 2, 3],
        [3, 2, 4], [3, 4, 5],
        [6, 8, 7], [6, 9, 8],
        [9, 10, 8], [9, 11, 10],
        [0, 1, 7], [0, 7, 6],
        [5, 4, 10], [5, 10, 11],
        [0, 3, 9], [0, 9, 6],
        [3, 5, 11], [3, 11, 9],
        [1, 2, 8], [1, 8, 7],
        [2, 4, 10], [2, 10, 8],
    ]
    return verts, faces


def _calcular_metricas_desde_malla(
    verts: list[list[float]], faces: list[list[int]]
) -> tuple[float, float, float, float, float, float]:
    """Calcula centroide (cx, cy, cz), volumen aprox, área y longitud desde una malla 3D."""
    arr = np.asarray(verts, dtype=float)
    if arr.size == 0:
        return 0.0, 0.0, 0.0, 0.0, 0.0, 0.0
    mins = arr.min(axis=0)
    maxs = arr.max(axis=0)
    dims = np.maximum(maxs - mins, 0.0)
    cx, cy, cz = ((mins + maxs) / 2.0).tolist()

    # Área superficial total de triángulos / 2 como estimación de área útil si no viene en Qto
    area_tri = 0.0
    if faces:
        f_arr = np.asarray(faces, dtype=int)
        v0 = arr[f_arr[:, 0]]
        v1 = arr[f_arr[:, 1]]
        v2 = arr[f_arr[:, 2]]
        cross = np.cross(v1 - v0, v2 - v0)
        area_tri = float(0.5 * np.linalg.norm(cross, axis=1).sum())

    vol_bbox = float(dims[0] * dims[1] * dims[2])
    longitud = float(max(dims[0], dims[1]))
    # Para elementos laminares/prismáticos, la cara mayor aproxima m²
    dims_sorted = sorted(dims.tolist(), reverse=True)
    area_principal = float(dims_sorted[0] * dims_sorted[1]) if area_tri == 0 else float(max(dims_sorted[0] * dims_sorted[1], area_tri / 2.5))
    return cx, cy, cz, area_principal, vol_bbox, longitud


def _distribuir_presupuesto_mallas(cantidades: list[int], presupuesto: int) -> list[int]:
    """Reparte un máximo de triángulos entre las mallas visibles, preservando cada malla si es posible."""
    asignaciones = [0] * len(cantidades)
    indices_validos = [i for i, cantidad in enumerate(cantidades) if cantidad > 0]
    total = sum(cantidades)
    if total <= presupuesto:
        return cantidades.copy()
    if presupuesto <= 0:
        return asignaciones
    if len(indices_validos) > presupuesto:
        for i in sorted(indices_validos, key=lambda idx: (-cantidades[idx], idx))[:presupuesto]:
            asignaciones[i] = 1
        return asignaciones

    for i in indices_validos:
        asignaciones[i] = 1
    restante = presupuesto - len(indices_validos)
    capacidades = [max(0, cantidades[i] - 1) for i in range(len(cantidades))]
    capacidad_total = sum(capacidades)
    if restante <= 0 or capacidad_total == 0:
        return asignaciones

    cuotas = [restante * capacidad / capacidad_total for capacidad in capacidades]
    adicionales = [min(capacidades[i], int(cuota)) for i, cuota in enumerate(cuotas)]
    for i, adicional in enumerate(adicionales):
        asignaciones[i] += adicional

    sin_asignar = restante - sum(adicionales)
    orden = sorted(
        range(len(cantidades)),
        key=lambda i: (-(cuotas[i] - int(cuotas[i])), i),
    )
    for i in orden:
        if sin_asignar == 0:
            break
        if asignaciones[i] < cantidades[i]:
            asignaciones[i] += 1
            sin_asignar -= 1
    return asignaciones


def _preparar_malla_para_visualizacion(
    verts: list[list[float]], faces: list[list[int]], max_triangulos: int
) -> tuple[np.ndarray, np.ndarray]:
    """Limita los triángulos y elimina vértices no usados antes de enviar la malla al navegador."""
    if max_triangulos <= 0:
        return np.empty((0, 3), dtype=np.float32), np.empty((0, 3), dtype=int)

    if len(faces) > max_triangulos:
        indices = np.linspace(0, len(faces) - 1, num=max_triangulos, dtype=int)
        faces_vis = [faces[i] for i in indices]
    else:
        faces_vis = faces

    arr_f = np.asarray(faces_vis, dtype=int)
    vertices_usados = np.unique(arr_f)
    arr_v = np.asarray([verts[i] for i in vertices_usados], dtype=np.float32)
    arr_f = np.searchsorted(vertices_usados, arr_f)
    return arr_v, arr_f


def _color_con_opacidad(color: str, opacidad: float) -> str:
    if color.startswith("#"):
        rgb = tuple(int(color[i : i + 2], 16) for i in (1, 3, 5))
    else:
        coincidencia = re.fullmatch(r"rgb\((\d+),\s*(\d+),\s*(\d+)\)", color)
        if coincidencia is None:
            return color
        rgb = tuple(int(valor) for valor in coincidencia.groups())
    return f"rgba({rgb[0]}, {rgb[1]}, {rgb[2]}, {opacidad})"


def _buscar_parametro_en_psets(
    psets: dict[str, Any], candidatos: list[str], fallback_tag: str = ""
) -> tuple[str, str]:
    """Busca el parámetro compartido de Revit en todos los PropertySets del elemento IFC."""
    cand_norm = [normalizar_texto(c) for c in candidatos if c.strip()]
    for pset_name, props in psets.items():
        if not isinstance(props, dict):
            continue
        for prop_key, prop_val in props.items():
            if prop_key == "id" or prop_val is None or str(prop_val).strip() == "":
                continue
            key_norm = normalizar_texto(prop_key)
            for cand in cand_norm:
                if key_norm == cand or cand in key_norm:
                    return normalizar_item(prop_val), f"{pset_name}.{prop_key}"
    if fallback_tag and str(fallback_tag).strip():
        tag_norm = normalizar_item(fallback_tag)
        if any(ch.isdigit() for ch in tag_norm) and "." in tag_norm:
            return tag_norm, "IfcElement.Tag"
    return "", ""


def _separar_codigos_partida(valor: Any) -> list[str]:
    if valor is None:
        return []

    codigos: list[str] = []
    for fragmento in re.split(r"[;\r\n]+", str(valor)):
        codigo = normalizar_item(fragmento)
        if codigo and codigo not in codigos:
            codigos.append(codigo)
    return codigos


def _extraer_cantidades_de_psets(psets: dict[str, Any]) -> tuple[float, float, float]:
    """Extrae Area, Volume y Length desde BaseQuantities / Qto_* o PropertySets."""
    area = 0.0
    volumen = 0.0
    longitud = 0.0
    for _, props in psets.items():
        if not isinstance(props, dict):
            continue
        for k, v in props.items():
            if not isinstance(v, (int, float)) or isinstance(v, bool):
                continue
            kn = normalizar_texto(k)
            if area == 0.0 and kn in {"netarea", "grossarea", "area", "netsidearea", "grosssidearea", "footprintarea"}:
                area = float(v)
            elif volumen == 0.0 and kn in {"netvolume", "grossvolume", "volume"}:
                volumen = float(v)
            elif longitud == 0.0 and kn in {"length", "longitud", "largo", "perimeter"}:
                longitud = float(v)
    return area, volumen, longitud


def leer_modelo_ifc(file_bytes: bytes, param_candidatos: list[str] | None = None) -> list[dict[str, Any]]:
    """
    Lee un archivo .ifc usando ifcopenshell y extrae elementos constructivos,
    parámetros compartidos ('Código de Partida' / 'Ítem EDT'), cantidades y mallas 3D.
    """
    if not HAS_IFCOPENSHELL:
        raise RuntimeError(
            "La librería 'ifcopenshell' no está instalada en este entorno. "
            "Instala 'ifcopenshell>=0.8.0' para leer archivos .ifc reales."
        )

    candidatos = param_candidatos or PARAMETROS_REVIT_DEFECTO

    with tempfile.NamedTemporaryFile(suffix=".ifc", delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = Path(tmp.name)

    try:
        modelo = ifcopenshell.open(str(tmp_path))
        settings = ifcopenshell.geom.settings()
        settings.set(settings.USE_WORLD_COORDS, True)

        tipos_ignorar = {
            "IfcOpeningElement",
            "IfcSpace",
            "IfcSite",
            "IfcBuilding",
            "IfcBuildingStorey",
            "IfcVirtualElement",
            "IfcAnnotation",
            "IfcGrid",
        }

        elementos: list[dict[str, Any]] = []
        productos = [
            elem for elem in modelo.by_type("IfcElement") if elem.is_a() not in tipos_ignorar
        ]
        triangulos_restantes = MAX_TRIANGLES_IFC_VIEW
        elementos_restantes = len(productos)

        for elem in productos:
            tipo_ifc = elem.is_a()

            psets = ifcopenshell.util.element.get_psets(elem, psets_only=False)
            codigo_partida, fuente_param = _buscar_parametro_en_psets(
                psets, candidatos, fallback_tag=getattr(elem, "Tag", "") or ""
            )

            container = ifcopenshell.util.element.get_container(elem)
            nivel = getattr(container, "Name", None) or "Sin Nivel"

            area_qto, vol_qto, long_qto = _extraer_cantidades_de_psets(psets)

            verts: list[list[float]] = []
            faces: list[list[int]] = []
            cx = cy = cz = 0.0
            area_mesh = vol_mesh = long_mesh = 0.0
            triangulos_por_elemento = max(1, triangulos_restantes // max(elementos_restantes, 1))

            try:
                shape = ifcopenshell.geom.create_shape(settings, elem)
                geom = shape.geometry
                v_flat = geom.verts
                f_flat = geom.faces
                if len(v_flat) >= 9 and len(f_flat) >= 3:
                    verts = [list(v_flat[i : i + 3]) for i in range(0, len(v_flat), 3)]
                    faces = [list(f_flat[i : i + 3]) for i in range(0, len(f_flat), 3)]
                    cx, cy, cz, area_mesh, vol_mesh, long_mesh = _calcular_metricas_desde_malla(verts, faces)
                    verts_reducidos, caras_reducidas = _preparar_malla_para_visualizacion(
                        verts, faces, triangulos_por_elemento
                    )
                    verts = verts_reducidos.tolist()
                    faces = caras_reducidas.tolist()
                    triangulos_restantes -= len(faces)
            except Exception:
                # Si algún elemento no tiene representación B-rep triangulable, continuar con datos y caja simbólica
                pass

            elementos_restantes -= 1
            elementos.append(
                {
                    "GlobalId": getattr(elem, "GlobalId", str(elem.id())),
                    "Nombre": getattr(elem, "Name", None) or f"{tipo_ifc} #{elem.id()}",
                    "Tipo_IFC": tipo_ifc,
                    "Nivel": str(nivel),
                    "Codigo_Partida": codigo_partida,
                    "Fuente_Parametro": fuente_param or "No detectado",
                    "Area_m2": area_qto if area_qto > 0 else area_mesh,
                    "Volumen_m3": vol_qto if vol_qto > 0 else vol_mesh,
                    "Longitud_m": long_qto if long_qto > 0 else long_mesh,
                    "cx": cx,
                    "cy": cy,
                    "cz": cz,
                    "verts": verts,
                    "faces": faces,
                    "Psets": psets,
                }
            )

        return elementos
    finally:
        tmp_path.unlink(missing_ok=True)


def generar_modelo_bim_demo(df_presupuesto: pd.DataFrame) -> list[dict[str, Any]]:
    """
    Genera un modelo BIM 3D realista con parámetros 'Código de Partida' mapeados al
    presupuesto activo (compatible tanto con Anexo N° 4 como con el Modo Demo).
    """
    codigos_ppto = set(df_presupuesto["Código"].astype(str).tolist()) if not df_presupuesto.empty else set()

    # Detectar si el presupuesto cargado corresponde a Anexo N° 4 o al Demo estándar
    es_anexo4 = "2.6" in codigos_ppto and "2.9.3" in codigos_ppto
    es_demo_pmo = "2.2" in codigos_ppto and "3.1" in codigos_ppto and not es_anexo4

    def elegir_codigo(preferidos: list[str], indice_respaldo: int) -> str:
        for c in preferidos:
            if c in codigos_ppto:
                return c
        lista = sorted(codigos_ppto)
        if lista:
            return lista[indice_respaldo % len(lista)]
        return preferidos[0]

    c_exc = elegir_codigo(["2.1", "2.2"], 0)
    c_cim = elegir_codigo(["2.3.1", "2.2"], 1)
    c_sob = elegir_codigo(["2.4.1", "2.2"], 2)
    c_rad = elegir_codigo(["2.7", "2.2"], 3)
    c_pil = elegir_codigo(["2.5.1", "2.2", "2.3"], 4)
    c_vig = elegir_codigo(["2.5.1", "2.4", "2.2"], 5)
    c_mur = elegir_codigo(["2.6", "2.5"], 6)
    c_est = elegir_codigo(["3.1.2", "3.2"], 7)
    c_ven = elegir_codigo(["3.5.1", "3.4"], 8)
    c_cub = elegir_codigo(["2.9.3", "3.1"], 9)
    c_san = elegir_codigo(["7.3.1", "4.2"], 10)
    c_ele = elegir_codigo(["8.8.1", "4.1"], 11)

    if es_demo_pmo:
        c_exc, c_cim, c_sob, c_rad = "2.1", "2.2", "2.2", "2.2"
        c_pil, c_vig, c_mur, c_est = "2.3", "2.4", "2.5", "3.2"
        c_ven, c_cub, c_san, c_ele = "3.4", "3.1", "4.2", "4.1"

    especificaciones = [
        # Fundaciones (Nivel Fundaciones, z = -0.7 .. 0.0)
        ("BIM-F01", "Zapata Corrida Eje A", "IfcFooting", "Nivel 00 - Fundaciones", c_cim, (0.0, 0.0, -0.7), (16.0, 0.55, 0.7), "box"),
        ("BIM-F02", "Zapata Corrida Eje B", "IfcFooting", "Nivel 00 - Fundaciones", c_cim, (0.0, 9.45, -0.7), (16.0, 0.55, 0.7), "box"),
        ("BIM-F03", "Zapata Corrida Eje 1", "IfcFooting", "Nivel 00 - Fundaciones", c_exc, (0.0, 0.55, -0.7), (0.55, 8.9, 0.7), "box"),
        ("BIM-F04", "Zapata Corrida Eje 4", "IfcFooting", "Nivel 00 - Fundaciones", c_exc, (15.45, 0.55, -0.7), (0.55, 8.9, 0.7), "box"),
        # Sobrecimientos y Radier (Nivel 01, z = 0.0 .. 0.25)
        ("BIM-S01", "Radier Hormigón Principal", "IfcSlab", "Nivel 01 - Piso 1", c_rad, (0.25, 0.25, 0.0), (15.5, 9.5, 0.14), "box"),
        ("BIM-S02", "Sobrecimiento Perimetral Norte", "IfcWall", "Nivel 01 - Piso 1", c_sob, (0.0, 9.6, 0.0), (16.0, 0.25, 0.35), "box"),
        # Pilares estructurales (Nivel 01, z = 0.14 .. 3.2)
        ("BIM-C01", "Pilar Hormigón A-1", "IfcColumn", "Nivel 01 - Piso 1", c_pil, (0.15, 0.15, 0.14), (0.35, 0.35, 3.06), "box"),
        ("BIM-C02", "Pilar Hormigón A-2", "IfcColumn", "Nivel 01 - Piso 1", c_pil, (5.3, 0.15, 0.14), (0.35, 0.35, 3.06), "box"),
        ("BIM-C03", "Pilar Hormigón A-3", "IfcColumn", "Nivel 01 - Piso 1", c_pil, (10.5, 0.15, 0.14), (0.35, 0.35, 3.06), "box"),
        ("BIM-C04", "Pilar Hormigón A-4", "IfcColumn", "Nivel 01 - Piso 1", c_pil, (15.5, 0.15, 0.14), (0.35, 0.35, 3.06), "box"),
        ("BIM-C05", "Pilar Hormigón B-1", "IfcColumn", "Nivel 01 - Piso 1", c_pil, (0.15, 9.5, 0.14), (0.35, 0.35, 3.06), "box"),
        ("BIM-C06", "Pilar Hormigón B-2", "IfcColumn", "Nivel 01 - Piso 1", c_pil, (5.3, 9.5, 0.14), (0.35, 0.35, 3.06), "box"),
        ("BIM-C07", "Pilar Hormigón B-3", "IfcColumn", "Nivel 01 - Piso 1", c_pil, (10.5, 9.5, 0.14), (0.35, 0.35, 3.06), "box"),
        ("BIM-C08", "Pilar Hormigón B-4", "IfcColumn", "Nivel 01 - Piso 1", c_pil, (15.5, 9.5, 0.14), (0.35, 0.35, 3.06), "box"),
        # Muros albañilería y revestimientos
        ("BIM-W01", "Muro Albañilería Fachada Sur", "IfcWall", "Nivel 01 - Piso 1", c_mur, (0.5, 0.18, 0.14), (15.0, 0.2, 2.9), "box"),
        ("BIM-W02", "Muro Albañilería Fachada Norte", "IfcWall", "Nivel 01 - Piso 1", c_mur, (0.5, 9.62, 0.14), (15.0, 0.2, 2.9), "box"),
        ("BIM-W03", "Muro Albañilería Poniente", "IfcWall", "Nivel 01 - Piso 1", c_est, (0.18, 0.5, 0.14), (0.2, 9.0, 2.9), "box"),
        ("BIM-W04", "Muro Albañilería Oriente", "IfcWall", "Nivel 01 - Piso 1", c_est, (15.62, 0.5, 0.14), (0.2, 9.0, 2.9), "box"),
        ("BIM-W05", "Tabique Interior Zona Multiuso", "IfcWall", "Nivel 01 - Piso 1", c_mur, (8.0, 0.4, 0.14), (0.15, 6.4, 2.9), "box"),
        # Ventanas termopanel aluminio
        ("BIM-V01", "Ventanal Aluminio Sur 1", "IfcWindow", "Nivel 01 - Piso 1", c_ven, (2.0, 0.14, 1.0), (2.6, 0.28, 1.5), "box"),
        ("BIM-V02", "Ventanal Aluminio Sur 2", "IfcWindow", "Nivel 01 - Piso 1", c_ven, (6.4, 0.14, 1.0), (2.6, 0.28, 1.5), "box"),
        ("BIM-V03", "Ventanal Aluminio Norte 1", "IfcWindow", "Nivel 01 - Piso 1", c_ven, (11.5, 9.58, 1.0), (2.8, 0.28, 1.5), "box"),
        # Cadenas y Vigas (z = 3.04 .. 3.40)
        ("BIM-B01", "Cadena Hormigón Eje A", "IfcBeam", "Nivel 02 - Cielo / Techumbre", c_vig, (0.15, 0.15, 3.05), (15.7, 0.35, 0.35), "box"),
        ("BIM-B02", "Cadena Hormigón Eje B", "IfcBeam", "Nivel 02 - Cielo / Techumbre", c_vig, (0.15, 9.5, 3.05), (15.7, 0.35, 0.35), "box"),
        # Cubierta dos aguas
        ("BIM-R01", "Cubierta Emballetada ZincAlum", "IfcRoof", "Nivel 02 - Cielo / Techumbre", c_cub, (-0.4, -0.4, 3.4), (16.8, 10.8, 1.35), "roof"),
        # Instalaciones MEP
        ("BIM-MEP01", "Red Matriz Agua Potable", "IfcPipeSegment", "Nivel 01 - Piso 1", c_san, (1.2, 7.6, 2.65), (13.0, 0.12, 0.12), "box"),
        ("BIM-MEP02", "Canalización y Luminarias LED", "IfcFlowTerminal", "Nivel 02 - Cielo / Techumbre", c_ele, (2.2, 4.8, 2.85), (11.5, 0.25, 0.15), "box"),
        # Elemento sin parámetro compartido para validar auditoría BIM-APU
        ("BIM-ERR01", "Banca Exterior (Sin Código EDT)", "IfcFurnishingElement", "Nivel 00 - Exterior", "", (6.5, -1.6, 0.0), (2.4, 0.65, 0.48), "box"),
    ]

    elementos: list[dict[str, Any]] = []
    for gid, nombre, tipo_ifc, nivel, cod_p, origen, dims, forma in especificaciones:
        x0, y0, z0 = origen
        dx, dy, dz = dims
        if forma == "roof":
            verts, faces = _crear_cubierta_dos_aguas(x0, y0, z0, dx, dy, dz)
            area_m2 = dx * math.hypot(dy / 2.0, dz) * 2.0
            vol_m3 = area_m2 * 0.12
            long_m = dx
        else:
            verts, faces = _crear_prisma_malla(x0, y0, z0, dx, dy, dz)
            dims_s = sorted([dx, dy, dz], reverse=True)
            area_m2 = dims_s[0] * dims_s[1]
            vol_m3 = dx * dy * dz
            long_m = max(dx, dy)

        cx, cy, cz = x0 + dx / 2.0, y0 + dy / 2.0, z0 + dz / 2.0
        psets = {
            "Pset_PRISMA_Presupuesto": {
                "Código de Partida": cod_p,
                "Ítem EDT": cod_p,
            },
            "Qto_PRISMA_BaseQuantities": {
                "NetArea": round(area_m2, 3),
                "NetVolume": round(vol_m3, 3),
                "Length": round(long_m, 3),
            },
        }
        elementos.append(
            {
                "GlobalId": gid,
                "Nombre": nombre,
                "Tipo_IFC": tipo_ifc,
                "Nivel": nivel,
                "Codigo_Partida": cod_p,
                "Fuente_Parametro": "Pset_PRISMA_Presupuesto.Código de Partida" if cod_p else "No detectado",
                "Area_m2": round(area_m2, 3),
                "Volumen_m3": round(vol_m3, 3),
                "Longitud_m": round(long_m, 3),
                "cx": cx,
                "cy": cy,
                "cz": cz,
                "verts": verts,
                "faces": faces,
                "Psets": psets,
            }
        )
    return elementos


def exportar_ifc_demo_bytes(elementos: list[dict[str, Any]]) -> bytes:
    """
    Genera un archivo IFC4 válido (.ifc) en memoria con geometría 3D extruida y
    el PropertySet 'Pset_PRISMA_Presupuesto' ('Código de Partida') para pruebas reales.
    """
    if not HAS_IFCOPENSHELL:
        raise RuntimeError("Se requiere ifcopenshell para exportar un archivo .ifc.")

    f = ifcopenshell.file(schema="IFC4")
    person = f.createIfcPerson(GivenName="BIM", FamilyName="PRISMA")
    org = f.createIfcOrganization(Name="PRISMA SpA Constructora")
    p_and_o = f.createIfcPersonAndOrganization(ThePerson=person, TheOrganization=org)
    app_ent = f.createIfcApplication(ApplicationDeveloper=org, Version="1.0", ApplicationFullName="PRISMA BIM 5D", ApplicationIdentifier="PRISMA5D")
    owner_hist = f.createIfcOwnerHistory(OwningUser=p_and_o, OwningApplication=app_ent, ChangeAction="NOCHANGE", CreationDate=0)

    unit_len = f.createIfcSIUnit(UnitType="LENGTHUNIT", Name="METRE")
    unit_area = f.createIfcSIUnit(UnitType="AREAUNIT", Name="SQUARE_METRE")
    unit_vol = f.createIfcSIUnit(UnitType="VOLUMEUNIT", Name="CUBIC_METRE")
    unit_assign = f.createIfcUnitAssignment([unit_len, unit_area, unit_vol])

    origin_3d = f.createIfcCartesianPoint((0.0, 0.0, 0.0))
    dir_z = f.createIfcDirection((0.0, 0.0, 1.0))
    dir_x = f.createIfcDirection((1.0, 0.0, 0.0))
    wcs = f.createIfcAxis2Placement3D(origin_3d, dir_z, dir_x)
    ctx = f.createIfcGeometricRepresentationContext(ContextIdentifier="Model", ContextType="Model", CoordinateSpaceDimension=3, Precision=1e-5, WorldCoordinateSystem=wcs)

    proj = f.createIfcProject(GlobalId=ifcopenshell.guid.new(), OwnerHistory=owner_hist, Name="Proyecto BIM 5D PRISMA", UnitsInContext=unit_assign, RepresentationContexts=[ctx])
    site = f.createIfcSite(GlobalId=ifcopenshell.guid.new(), OwnerHistory=owner_hist, Name="Terreno")
    bldg = f.createIfcBuilding(GlobalId=ifcopenshell.guid.new(), OwnerHistory=owner_hist, Name="Edificio PRISMA")
    f.createIfcRelAggregates(GlobalId=ifcopenshell.guid.new(), OwnerHistory=owner_hist, RelatingObject=proj, RelatedObjects=[site])
    f.createIfcRelAggregates(GlobalId=ifcopenshell.guid.new(), OwnerHistory=owner_hist, RelatingObject=site, RelatedObjects=[bldg])

    niveles_map: dict[str, Any] = {}
    elementos_por_nivel: dict[str, list[Any]] = {}

    for el in elementos:
        nivel_nom = el["Nivel"]
        if nivel_nom not in niveles_map:
            storey = f.createIfcBuildingStorey(GlobalId=ifcopenshell.guid.new(), OwnerHistory=owner_hist, Name=nivel_nom)
            niveles_map[nivel_nom] = storey
            elementos_por_nivel[nivel_nom] = []

        verts = el.get("verts") or []
        if not verts:
            continue
        arr = np.asarray(verts, dtype=float)
        mins = arr.min(axis=0)
        maxs = arr.max(axis=0)
        dx, dy, dz = np.maximum(maxs - mins, 0.05).tolist()
        cx, cy = float((mins[0] + maxs[0]) / 2.0), float((mins[1] + maxs[1]) / 2.0)
        z0 = float(mins[2])

        pt_loc = f.createIfcCartesianPoint((cx, cy, z0))
        pl_3d = f.createIfcAxis2Placement3D(pt_loc, dir_z, dir_x)
        local_pl = f.createIfcLocalPlacement(RelativePlacement=pl_3d)

        pt_2d = f.createIfcCartesianPoint((0.0, 0.0))
        dir_2d = f.createIfcDirection((1.0, 0.0))
        pl_2d = f.createIfcAxis2Placement2D(pt_2d, dir_2d)
        rect = f.createIfcRectangleProfileDef("AREA", None, pl_2d, dx, dy)
        extrude = f.createIfcExtrudedAreaSolid(rect, f.createIfcAxis2Placement3D(origin_3d, dir_z, dir_x), dir_z, dz)
        shape_rep = f.createIfcShapeRepresentation(ctx, "Body", "SweptSolid", [extrude])
        prod_shape = f.createIfcProductDefinitionShape(Representations=[shape_rep])

        tipo_ifc = el["Tipo_IFC"]
        try:
            ifc_elem = f.create_entity(
                tipo_ifc,
                GlobalId=ifcopenshell.guid.new(),
                OwnerHistory=owner_hist,
                Name=el["Nombre"],
                ObjectPlacement=local_pl,
                Representation=prod_shape,
            )
        except Exception:
            ifc_elem = f.createIfcBuildingElementProxy(
                GlobalId=ifcopenshell.guid.new(),
                OwnerHistory=owner_hist,
                Name=el["Nombre"],
                ObjectPlacement=local_pl,
                Representation=prod_shape,
            )

        elementos_por_nivel[nivel_nom].append(ifc_elem)

        # Asignar parámetro compartido si existe
        if el.get("Codigo_Partida"):
            p1 = f.createIfcPropertySingleValue("Código de Partida", None, f.createIfcLabel(str(el["Codigo_Partida"])), None)
            p2 = f.createIfcPropertySingleValue("Ítem EDT", None, f.createIfcLabel(str(el["Codigo_Partida"])), None)
            pset = f.createIfcPropertySet(GlobalId=ifcopenshell.guid.new(), OwnerHistory=owner_hist, Name="Pset_PRISMA_Presupuesto", HasProperties=[p1, p2])
            f.createIfcRelDefinesByProperties(GlobalId=ifcopenshell.guid.new(), OwnerHistory=owner_hist, RelatedObjects=[ifc_elem], RelatingPropertyDefinition=pset)

        q1 = f.createIfcQuantityArea("NetArea", None, None, float(el["Area_m2"]))
        q2 = f.createIfcQuantityVolume("NetVolume", None, None, float(el["Volumen_m3"]))
        q3 = f.createIfcQuantityLength("Length", None, None, float(el["Longitud_m"]))
        qto = f.createIfcElementQuantity(GlobalId=ifcopenshell.guid.new(), OwnerHistory=owner_hist, Name="Qto_PRISMA_BaseQuantities", Quantities=[q1, q2, q3])
        f.createIfcRelDefinesByProperties(GlobalId=ifcopenshell.guid.new(), OwnerHistory=owner_hist, RelatedObjects=[ifc_elem], RelatingPropertyDefinition=qto)

    f.createIfcRelAggregates(GlobalId=ifcopenshell.guid.new(), OwnerHistory=owner_hist, RelatingObject=bldg, RelatedObjects=list(niveles_map.values()))
    for niv, elems_niv in elementos_por_nivel.items():
        if elems_niv:
            f.createIfcRelContainedInSpatialStructure(GlobalId=ifcopenshell.guid.new(), OwnerHistory=owner_hist, RelatedElements=elems_niv, RelatingStructure=niveles_map[niv])

    with tempfile.NamedTemporaryFile(suffix=".ifc", delete=False) as tmp:
        tmp_path = Path(tmp.name)
    try:
        f.write(str(tmp_path))
        return tmp_path.read_bytes()
    finally:
        tmp_path.unlink(missing_ok=True)


def vincular_elementos_bim_con_apu(
    elementos: list[dict[str, Any]], df_presupuesto: pd.DataFrame
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Vincula cada elemento IFC con una o varias partidas y sus recursos APU.
    Retorna:
      - df_elementos: tabla por elemento IFC con Partida, Cantidad vinculada, Costo y Estado.
      - df_recursos_bim: recursos del APU prorrateados al nivel de cada elemento IFC.
    """
    if not elementos:
        return pd.DataFrame(), pd.DataFrame()

    # Resumen por código de partida en el presupuesto
    resumen_partidas: dict[str, dict[str, Any]] = {}
    if not df_presupuesto.empty:
        for cod, grp in df_presupuesto.groupby("Código", sort=False):
            cod_norm = normalizar_item(cod)
            cant_p = float(grp["Cantidad_Partida"].iloc[0]) if "Cantidad_Partida" in grp.columns else float(grp["Cantidad"].sum())
            unit_p = str(grp["Unidad_Partida"].iloc[0]) if "Unidad_Partida" in grp.columns else str(grp["Unidad"].iloc[0])
            tot_p = float(grp["Total"].sum())
            resumen_partidas[cod_norm] = {
                "Código": str(cod),
                "Partida": str(grp["Partida"].iloc[0]),
                "Capítulo": str(grp["Capítulo"].iloc[0]),
                "Unidad_Partida": normalizar_unidad_estandar(unit_p),
                "Cantidad_Partida": cant_p,
                "Total_Partida": tot_p,
                "Recursos_DF": grp,
            }

    codigos_por_elemento = [_separar_codigos_partida(el.get("Codigo_Partida", "")) for el in elementos]
    conteo_por_codigo: dict[str, int] = {}
    suma_metrica_por_codigo: dict[str, float] = {}

    def obtener_metrica_elemento(el: dict[str, Any], unidad_p: str) -> float:
        if unidad_p == "M2":
            return float(el.get("Area_m2", 0.0))
        if unidad_p == "M3":
            return float(el.get("Volumen_m3", 0.0))
        if unidad_p in {"ML", "M"}:
            return float(el.get("Longitud_m", 0.0))
        return 1.0

    for el, codigos in zip(elementos, codigos_por_elemento):
        for cp in codigos:
            conteo_por_codigo[cp] = conteo_por_codigo.get(cp, 0) + 1
            if cp in resumen_partidas:
                u_p = resumen_partidas[cp]["Unidad_Partida"]
                suma_metrica_por_codigo[cp] = suma_metrica_por_codigo.get(cp, 0.0) + obtener_metrica_elemento(el, u_p)

    filas_elem: list[dict[str, Any]] = []
    filas_rec_bim: list[dict[str, Any]] = []

    for el, codigos in zip(elementos, codigos_por_elemento):
        if not codigos:
            filas_elem.append(
                {
                    "GlobalId": el["GlobalId"],
                    "Nombre": el["Nombre"],
                    "Tipo_IFC": el["Tipo_IFC"],
                    "Nivel": el["Nivel"],
                    "Código_Partida": "",
                    "Fuente_Parametro": el["Fuente_Parametro"],
                    "Estado_Vinculacion": "❌ Sin parámetro Código de Partida",
                    "Capítulo": "Sin Vincular",
                    "Partida": "Sin partida asociada",
                    "Unidad": "—",
                    "Cantidad_Elemento": 0.0,
                    "Area_m2": el.get("Area_m2", 0.0),
                    "Volumen_m3": el.get("Volumen_m3", 0.0),
                    "Longitud_m": el.get("Longitud_m", 0.0),
                    "Costo_Elemento": 0.0,
                    "Recursos_APU": 0,
                }
            )
            continue

        codigos_encontrados = [cp for cp in codigos if cp in resumen_partidas]
        codigos_sin_partida = [cp for cp in codigos if cp not in resumen_partidas]
        if not codigos_encontrados:
            filas_elem.append(
                {
                    "GlobalId": el["GlobalId"],
                    "Nombre": el["Nombre"],
                    "Tipo_IFC": el["Tipo_IFC"],
                    "Nivel": el["Nivel"],
                    "Código_Partida": "; ".join(codigos),
                    "Fuente_Parametro": el["Fuente_Parametro"],
                    "Estado_Vinculacion": "⚠️ Código no encontrado en Presupuesto",
                    "Capítulo": "No encontrado",
                    "Partida": f"Códigos '{'; '.join(codigos)}' sin partida en Excel",
                    "Unidad": "—",
                    "Cantidad_Elemento": 0.0,
                    "Area_m2": el.get("Area_m2", 0.0),
                    "Volumen_m3": el.get("Volumen_m3", 0.0),
                    "Longitud_m": el.get("Longitud_m", 0.0),
                    "Costo_Elemento": 0.0,
                    "Recursos_APU": 0,
                }
            )
            continue

        detalles_partidas: list[dict[str, Any]] = []
        recursos_elemento: list[dict[str, Any]] = []
        for cp in codigos_encontrados:
            info_p = resumen_partidas[cp]
            unidad_p = info_p["Unidad_Partida"]
            cant_partida = info_p["Cantidad_Partida"]
            n_elem = max(1, conteo_por_codigo.get(cp, 1))

            cant_elem = obtener_metrica_elemento(el, unidad_p)
            if unidad_p in {"M2", "M3", "ML", "M"} and cant_partida > 0 and cant_elem > 0:
                denom = max(cant_partida, suma_metrica_por_codigo.get(cp, 0.0))
                factor = cant_elem / denom if denom > 0 else 1.0 / n_elem
            else:
                cant_elem = (
                    cant_partida / n_elem
                    if unidad_p == "KG" and cant_partida > 0
                    else (1.0 if unidad_p in {"UN", "GL"} else cant_elem)
                )
                factor = 1.0 / n_elem

            detalles_partidas.append(
                {
                    "Código": info_p["Código"],
                    "Partida": info_p["Partida"],
                    "Capítulo": info_p["Capítulo"],
                    "Unidad": unidad_p,
                    "Cantidad_Elemento": round(cant_elem, 3),
                    "Costo_Elemento": info_p["Total_Partida"] * factor,
                }
            )
            grp_rec = info_p["Recursos_DF"]
            for _, r_rec in grp_rec.iterrows():
                recursos_elemento.append(
                    {
                        "GlobalId": el["GlobalId"],
                        "Elemento": el["Nombre"],
                        "Código_Partida": info_p["Código"],
                        "Partida": info_p["Partida"],
                        "Tipo_Recurso": r_rec["Tipo_Recurso"],
                        "Recurso": r_rec["Recurso"],
                        "Unidad": r_rec["Unidad"],
                        "Cantidad_Elemento": float(r_rec["Cantidad"]) * factor,
                        "Precio_Unitario": float(r_rec["Precio_Unitario"]),
                        "Costo_Elemento": float(r_rec["Total"]) * factor,
                    }
                )

        codigo_unidad = detalles_partidas[0]["Unidad"] if len(detalles_partidas) == 1 else "Por APU"
        cantidad_resumen = (
            detalles_partidas[0]["Cantidad_Elemento"] if len(detalles_partidas) == 1 else float("nan")
        )
        estado_vinculacion = "⚠️ Vinculación parcial" if codigos_sin_partida else "✅ Vinculado"
        filas_elem.append(
            {
                "GlobalId": el["GlobalId"],
                "Nombre": el["Nombre"],
                "Tipo_IFC": el["Tipo_IFC"],
                "Nivel": el["Nivel"],
                "Código_Partida": "; ".join(codigos),
                "Fuente_Parametro": el["Fuente_Parametro"],
                "Estado_Vinculacion": estado_vinculacion,
                "Capítulo": "; ".join(dict.fromkeys(d["Capítulo"] for d in detalles_partidas)),
                "Partida": "; ".join(dict.fromkeys(d["Partida"] for d in detalles_partidas)),
                "Unidad": codigo_unidad,
                "Cantidad_Elemento": cantidad_resumen,
                "Area_m2": round(float(el.get("Area_m2", 0.0)), 3),
                "Volumen_m3": round(float(el.get("Volumen_m3", 0.0)), 3),
                "Longitud_m": round(float(el.get("Longitud_m", 0.0)), 3),
                "Costo_Elemento": sum(d["Costo_Elemento"] for d in detalles_partidas),
                "Recursos_APU": len({r["Recurso"] for r in recursos_elemento}),
            }
        )
        filas_rec_bim.extend(recursos_elemento)

    return pd.DataFrame(filas_elem), pd.DataFrame(filas_rec_bim)


def grafico_modelo_3d_bim(
    df_elementos: pd.DataFrame,
    elementos_raw: list[dict[str, Any]],
    color_por: str = "Estado_Vinculacion",
    selected_global_id: str | None = None,
) -> go.Figure:
    """
    Renderiza el modelo 3D IFC interactivo con Plotly Mesh3d + centroides seleccionables.
    Destaca el elemento seleccionado en Dorado PRISMA (#C89236).
    """
    raw_map = {el["GlobalId"]: el for el in elementos_raw}
    fig = go.Figure()

    if df_elementos.empty:
        fig.update_layout(title="No hay elementos 3D visibles con los filtros actuales.")
        return fig

    # Mapa de colores según criterio seleccionado
    colores_estado = {
        "✅ Vinculado": PRISMA_GREEN,
        "⚠️ Vinculación parcial": PRISMA_GOLD,
        "⚠️ Código no encontrado en Presupuesto": PRISMA_GOLD,
        "❌ Sin parámetro Código de Partida": PRISMA_RED,
    }

    cats = sorted(df_elementos[color_por].astype(str).unique().tolist()) if color_por != "Costo_Elemento" else []
    mapa_cats = {cat: BIM_PALETTE[i % len(BIM_PALETTE)] for i, cat in enumerate(cats)}
    max_costo = max(float(df_elementos["Costo_Elemento"].max()), 1.0)

    mallas_visibles = []
    for _, row in df_elementos.iterrows():
        raw = raw_map.get(row["GlobalId"])
        if raw and raw.get("verts") and raw.get("faces"):
            mallas_visibles.append((row["GlobalId"], raw))
    presupuestos_mallas = _distribuir_presupuesto_mallas(
        [len(raw["faces"]) for _, raw in mallas_visibles],
        MAX_TRIANGLES_IFC_VIEW,
    )
    presupuesto_por_gid = {
        gid: presupuesto
        for (gid, _), presupuesto in zip(mallas_visibles, presupuestos_mallas)
    }

    cx_list, cy_list, cz_list, gid_list, hover_list, marker_colors, marker_sizes = [], [], [], [], [], [], []
    mesh_x: list[float] = []
    mesh_y: list[float] = []
    mesh_z: list[float] = []
    mesh_i: list[int] = []
    mesh_j: list[int] = []
    mesh_k: list[int] = []
    mesh_facecolors: list[str] = []

    for _, row in df_elementos.iterrows():
        gid = row["GlobalId"]
        raw = raw_map.get(gid)
        if not raw:
            continue

        es_sel = selected_global_id is not None and gid == selected_global_id
        if es_sel:
            color_hex = "#F59E0B"
            opacidad = 0.95
        else:
            opacidad = 0.35 if selected_global_id else 0.78
            if color_por == "Estado_Vinculacion":
                color_hex = colores_estado.get(row["Estado_Vinculacion"], PRISMA_SLATE)
            elif color_por == "Costo_Elemento":
                ratio = min(1.0, max(0.0, float(row["Costo_Elemento"]) / max_costo))
                r_c = int(21 + ratio * (200 - 21))
                g_c = int(51 + ratio * (146 - 51))
                b_c = int(82 + ratio * (54 - 82))
                color_hex = f"rgb({r_c},{g_c},{b_c})"
            else:
                color_hex = mapa_cats.get(str(row[color_por]), PRISMA_NAVY)

        verts = raw.get("verts") or []
        faces = raw.get("faces") or []

        if verts and faces:
            presupuesto = presupuesto_por_gid.get(gid, 0)
            if presupuesto:
                arr_v, arr_f = _preparar_malla_para_visualizacion(verts, faces, presupuesto)
                offset = len(mesh_x)
                mesh_x.extend(arr_v[:, 0].tolist())
                mesh_y.extend(arr_v[:, 1].tolist())
                mesh_z.extend(arr_v[:, 2].tolist())
                mesh_i.extend((arr_f[:, 0] + offset).tolist())
                mesh_j.extend((arr_f[:, 1] + offset).tolist())
                mesh_k.extend((arr_f[:, 2] + offset).tolist())
                mesh_facecolors.extend([_color_con_opacidad(color_hex, opacidad)] * len(arr_f))

        hover_txt = (
            f"<b>{row['Nombre']}</b><br>"
            f"Tipo IFC: {row['Tipo_IFC']} | Nivel: {row['Nivel']}<br>"
            f"Estado: {row['Estado_Vinculacion']}<br>"
            f"Código Partida: <b>{row['Código_Partida'] or '—'}</b><br>"
            f"Partida: {row['Partida']}<br>"
            f"Cantidad vinculada: {row['Cantidad_Elemento']:,.2f} {row['Unidad']}<br>"
            f"Costo asociado: <b>$ {row['Costo_Elemento']:,.0f}</b>"
        )
        cx_list.append(float(raw.get("cx", 0.0)))
        cy_list.append(float(raw.get("cy", 0.0)))
        cz_list.append(float(raw.get("cz", 0.0)))
        gid_list.append(gid)
        hover_list.append(hover_txt)
        marker_colors.append("#F59E0B" if es_sel else PRISMA_NAVY)
        marker_sizes.append(12 if es_sel else 6)

    if mesh_i:
        fig.add_trace(
            go.Mesh3d(
                x=mesh_x,
                y=mesh_y,
                z=mesh_z,
                i=mesh_i,
                j=mesh_j,
                k=mesh_k,
                facecolor=mesh_facecolors,
                opacity=1.0,
                flatshading=True,
                lighting=dict(ambient=0.65, diffuse=0.8, specular=0.25, roughness=0.5),
                name="Geometría IFC",
                showlegend=False,
                hoverinfo="skip",
            )
        )

    # Nodos centroides interactivos (clickeables con on_select="rerun" en Streamlit)
    fig.add_trace(
        go.Scatter3d(
            x=cx_list,
            y=cy_list,
            z=cz_list,
            mode="markers",
            marker=dict(
                size=marker_sizes,
                color=marker_colors,
                line=dict(width=1.5, color="#FFFFFF"),
                opacity=0.95,
            ),
            customdata=gid_list,
            hovertext=hover_list,
            hoverinfo="text",
            name="Elementos BIM (clic para seleccionar)",
            showlegend=True,
        )
    )

    fig.update_layout(
        title=dict(
            text="Modelo BIM 5D Interactivo — Haz clic en un nodo o selecciona el elemento abajo",
            font=dict(color=PRISMA_NAVY, size=15),
        ),
        height=560,
        margin=dict(t=45, b=10, l=10, r=10),
        paper_bgcolor="#FFFFFF",
        scene=dict(
            xaxis=dict(title="X (m)", backgroundcolor="#F8FAFC", gridcolor="#E2E8F0", showspikes=False),
            yaxis=dict(title="Y (m)", backgroundcolor="#F8FAFC", gridcolor="#E2E8F0", showspikes=False),
            zaxis=dict(title="Z (m)", backgroundcolor="#F1F5F9", gridcolor="#CBD5E1", showspikes=False),
            aspectmode="data",
            camera=dict(eye=dict(x=1.45, y=-1.55, z=1.05)),
        ),
        legend=dict(orientation="h", yanchor="bottom", y=0.01, xanchor="left", x=0.01),
    )
    return fig
