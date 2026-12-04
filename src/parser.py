"""Motor de lectura, limpieza jerárquica y extracción APU para presupuestos Excel."""

from __future__ import annotations

import datetime as dt
import io
import math
import re
import unicodedata
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
import pandas as pd

HEADER_KEYWORDS: dict[str, list[str]] = {
    "codigo": ["codigo", "id", "item", "cod", "nro", "numero", "n°", "codigo partida", "item edt", "wbs"],
    "partida": [
        "partida",
        "designacion",
        "descripcion",
        "actividad",
        "especificacion",
        "concepto",
        "glosa",
        "selection set",
        "object",
    ],
    "capitulo": ["capitulo", "especialidad", "area", "wbs", "grupo", "rubro", "etapa", "layer", "level", "nivel"],
    "recurso": ["recurso", "insumo", "material", "descripcion recurso", "detalle", "resource"],
    "tipo_recurso": ["tipo", "categoria", "tipo de recurso", "naturaleza", "clase", "resource type"],
    "unidad": ["unidad", "und", "un.", "un", "u", "um", "u.m.", "unit", "primary unit"],
    "cantidad": [
        "cantidad",
        "cant",
        "cant.",
        "metrado",
        "cubicacion",
        "rendimiento",
        "primary quantity",
        "model volume",
        "model area",
        "model length",
        "model count",
    ],
    "precio_unitario": [
        "precio unitario",
        "precio_unitario",
        "pu",
        "p.u.",
        "p.u",
        "valor unitario",
        "costo unitario",
        "valor",
        "precio",
        "unit cost",
    ],
    "total": [
        "costo total",
        "costo_total",
        "valor total",
        "total ($)",
        "total",
        "parcial",
        "monto",
        "importe",
        "total cost",
    ],
    "fecha": ["fecha", "periodo", "mes", "semana", "fecha inicio", "fecha_inicio"],
    "costo_real": ["costo_real", "costo real", "ev", "ejecutado", "avance real", "real"],
}

FOOTER_SUMMARY_TOKENS = {
    "DIRECTO",
    "COSTO DIRECTO",
    "GG",
    "GASTOS GENERALES",
    "UTIL",
    "UTILIDAD",
    "UTILIDADES",
    "NETO",
    "TOTAL NETO",
    "IVA",
    "I.V.A.",
    "TOTAL",
    "TOTAL GENERAL",
    "GRAN TOTAL",
    "TOTAL PRESUPUESTO",
}

SUBTOTAL_PREFIXES = (
    "SUBTOTAL",
    "SUB TOTAL",
    "SUB-TOTAL",
    "TOTAL CAPITULO",
    "TOTAL PARTIDA",
    "TOTAL HOJA",
)


def normalizar_texto(valor: Any) -> str:
    """Convierte texto a minúsculas sin tildes ni espacios múltiples."""
    if valor is None:
        return ""
    texto = str(valor).strip().lower()
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", texto)


def normalizar_unidad_estandar(valor: Any) -> str:
    """Normaliza unidades de medida evitando duplicados (m2/m² -> M2, U/UN/UNI -> UN)."""
    if valor is None:
        return ""
    raw = str(valor).strip()
    if not raw or raw.lower() in {"none", "nan", "-"}:
        return ""
    norm = normalizar_texto(raw).upper().replace("²", "2").replace("³", "3").replace(".", "").strip()
    compact = re.sub(r"\s+", "", norm)
    if compact in {"M2", "MT2", "MTS2", "METROCUADRADO", "METROSCUADRADOS"}:
        return "M2"
    if compact in {"M3", "MT3", "MTS3"}:
        return "M3"
    if compact in {"GL", "GLB", "GLOBAL"}:
        return "GL"
    if compact in {"ML", "MTL"}:
        return "ML"
    if compact in {"KG", "KGS", "KILO", "KILOS"}:
        return "KG"
    if compact in {"U", "UN", "UND", "UNI", "UNIDAD", "UNIDADES"}:
        return "UN"
    if compact in {"DIA", "DIAS"}:
        return "DÍA"
    if compact in {"HH", "HR", "HRS", "HORA", "HORAS"}:
        return "HH"
    return norm


def normalizar_tipo_recurso(valor: Any, codigo_recurso: str = "") -> str:
    """Agrupa los tipos de recurso en categorías estándar de control PMO."""
    norm = normalizar_texto(valor)
    cod = str(codigo_recurso).strip().upper()

    if any(k in norm for k in ("mano de obra", "mano obra", "jornal", "operario", "maestro", "leyes sociales")) or norm == "mo":
        return "Mano de Obra"
    if any(k in norm for k in ("material", "insumo")) or norm == "mat":
        return "Materiales"
    if any(k in norm for k in ("maquin", "equipo", "herramienta", "arriendo")) or norm == "maq":
        return "Maquinaria / Equipos"
    if any(k in norm for k in ("subcontrat", "servicio", "tercero")) or norm == "sub":
        return "Subcontratos"

    if cod.startswith("MAT"):
        return "Materiales"
    if cod.startswith("MO"):
        return "Mano de Obra"
    if cod.startswith("MAQ") or cod.startswith("EQ"):
        return "Maquinaria / Equipos"
    if cod.startswith("SUB"):
        return "Subcontratos"

    return str(valor).strip() if valor is not None and str(valor).strip() else "Otros / Partida Directa"


def parsear_numero(valor: Any) -> float | None:
    """Convierte de forma segura celdas numéricas o texto con formato moneda a float."""
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float, np.number)):
        fval = float(valor)
        return None if (math.isnan(fval) or math.isinf(fval)) else fval

    texto = str(valor).strip()
    if not texto:
        return None

    limpio = texto.replace("$", "").replace("CLP", "").replace("USD", "").strip()
    if limpio in {"-", "—", "–", "N/A", "NA", "S/I", "None", "nan", ""}:
        return None

    tiene_moneda = "$" in texto or "CLP" in texto.upper() or "USD" in texto.upper()
    negativo = False
    if limpio.startswith("(") and limpio.endswith(")"):
        negativo = True
        limpio = limpio[1:-1].strip()

    candidato = re.sub(r"[^\d.,\-]", "", limpio)
    if not candidato or candidato in {"-", ".", ","}:
        return None
    if candidato.startswith("-"):
        negativo = True
        candidato = candidato[1:]
    candidato = candidato.replace("-", "")
    if not candidato:
        return None

    if "." in candidato and "," in candidato:
        if candidato.rfind(",") > candidato.rfind("."):
            candidato = candidato.replace(".", "").replace(",", ".")
        else:
            candidato = candidato.replace(",", "")
    elif "," in candidato:
        candidato = candidato.replace(",", "") if candidato.count(",") > 1 else candidato.replace(",", ".")
    elif "." in candidato:
        partes = candidato.split(".")
        if len(partes) > 2 or (len(partes) == 2 and len(partes[1]) == 3 and tiene_moneda):
            candidato = "".join(partes)

    try:
        numero = float(candidato)
        return -numero if negativo else numero
    except ValueError:
        return None


def normalizar_item(valor: Any, capitulo_actual: str = "") -> str:
    """Normaliza códigos de ítem (1.0 -> '1') y recupera códigos convertidos a fecha por Excel (10.1)."""
    if valor is None:
        return ""
    if isinstance(valor, (dt.datetime, dt.date, pd.Timestamp)):
        cap_num = capitulo_actual.split(" - ")[0].strip() if capitulo_actual else ""
        dia_mes = f"{valor.day}.{valor.month}"
        mes_dia = f"{valor.month}.{valor.day}"
        if cap_num and str(valor.month) == cap_num and str(valor.day) != cap_num:
            return mes_dia
        return dia_mes
    if isinstance(valor, (int, np.integer)):
        return str(int(valor))
    if isinstance(valor, (float, np.floating)):
        if math.isnan(float(valor)) or math.isinf(float(valor)):
            return ""
        return str(int(valor)) if float(valor).is_integer() else f"{float(valor):g}"
    texto = str(valor).strip()
    return texto.split(".")[0] if re.fullmatch(r"\d+\.0+", texto) else texto


def formato_moneda(valor: float | None, decimales: int = 0) -> str:
    """Formatea un valor numérico como moneda legible con separador de miles '.'."""
    if valor is None or (isinstance(valor, float) and math.isnan(valor)):
        return "$ 0"
    texto = f"{valor:,.{decimales}f}"
    texto = texto.replace(",", "X").replace(".", ",").replace("X", ".")
    return f"$ {texto}"


def formato_numero(valor: float | None, decimales: int = 2) -> str:
    """Formatea números con separador de miles '.' y decimal ','."""
    if valor is None or (isinstance(valor, float) and math.isnan(valor)):
        return "0"
    texto = f"{valor:,.{decimales}f}"
    return texto.replace(",", "X").replace(".", ",").replace("X", ".")


def acortar_etiqueta(texto: str, max_len: int = 40) -> str:
    """Acorta etiquetas largas manteniendo claridad en gráficos."""
    texto = re.sub(r"\s+", " ", str(texto)).strip()
    return texto if len(texto) <= max_len else texto[: max_len - 1].rstrip() + "…"


def seleccionar_hoja_por_defecto(sheetnames: list[str]) -> str:
    """Selecciona la hoja principal de presupuesto si existe."""
    prioridad = ["PPTO MODIFICADO", "PRESUPUESTO", "PPTO", "RESUMEN", "ANEXO"]
    for clave in prioridad:
        for sheet in sheetnames:
            if clave in normalizar_texto(sheet).upper():
                return sheet
    return sheetnames[0]


def detectar_hojas_apu(sheetnames: list[str]) -> set[str]:
    """Identifica hojas de Análisis de Precios Unitarios cuyo nombre es un código (ej. '1.1.1', '2.9.1')."""
    patron = re.compile(r"^\d+(\.\d+)+$")
    return {s for s in sheetnames if patron.fullmatch(s.strip())}


def leer_libro_excel(
    file_bytes: bytes, nombre_archivo: str, hoja_objetivo: str | None = None
) -> dict[str, Any]:
    """Lee el libro Excel en una sola apertura (openpyxl data_only=True o xlrd para .xls)."""
    ext = Path(nombre_archivo).suffix.lower()

    if ext == ".xls":
        xls = pd.ExcelFile(io.BytesIO(file_bytes), engine="xlrd")
        sheetnames = list(xls.sheet_names)
        if not sheetnames:
            raise ValueError("El archivo .xls no contiene hojas.")
        hoja = hoja_objetivo if hoja_objetivo in sheetnames else seleccionar_hoja_por_defecto(sheetnames)
        df_raw = xls.parse(hoja, header=None)
        filas = [tuple(None if pd.isna(v) else v for v in row) for row in df_raw.itertuples(index=False, name=None)]
        return {
            "sheetnames": sheetnames,
            "hoja": hoja,
            "filas": filas,
            "apu_sheets": {},
            "tiene_estructura_apu": False,
        }

    wb = None
    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
        sheetnames = list(wb.sheetnames)
        if not sheetnames:
            raise ValueError("El libro Excel no contiene hojas visibles.")

        hoja = hoja_objetivo if hoja_objetivo in sheetnames else seleccionar_hoja_por_defecto(sheetnames)
        ws = wb[hoja]
        filas = [tuple(row) for row in ws.iter_rows(values_only=True)]

        hojas_apu_nombres = detectar_hojas_apu(sheetnames)
        tiene_apu = len(hojas_apu_nombres) >= 5 and hoja not in hojas_apu_nombres
        apu_sheets: dict[str, list[tuple[Any, ...]]] = {}

        if tiene_apu:
            for apu_name in hojas_apu_nombres:
                ws_apu = wb[apu_name]
                apu_sheets[apu_name] = [tuple(r) for r in ws_apu.iter_rows(max_row=80, values_only=True)]

        return {
            "sheetnames": sheetnames,
            "hoja": hoja,
            "filas": filas,
            "apu_sheets": apu_sheets,
            "tiene_estructura_apu": tiene_apu,
        }
    finally:
        if wb is not None:
            wb.close()


def detectar_fila_encabezado(filas: list[tuple[Any, ...]], max_scan: int = 60) -> int:
    """Detecta la fila (1-based) de encabezados según palabras clave de control de proyectos."""
    mejor_fila = 1
    mejor_puntaje = -1.0

    for idx in range(min(len(filas), max_scan)):
        celdas = [normalizar_texto(c) for c in filas[idx]]
        no_vacias = [c for c in celdas if c]
        if len(no_vacias) < 3:
            continue

        roles: set[str] = set()
        for celda in no_vacias:
            for rol, keywords in HEADER_KEYWORDS.items():
                if any(celda == kw or (len(kw) >= 4 and kw in celda) for kw in keywords):
                    roles.add(rol)

        puntaje = float(len(roles))
        if "partida" in roles:
            puntaje += 0.6
        if "total" in roles:
            puntaje += 0.5
        if "codigo" in roles:
            puntaje += 0.4
        if "unidad" in roles:
            puntaje += 0.3

        if puntaje > mejor_puntaje and len(roles) >= 3:
            mejor_puntaje = puntaje
            mejor_fila = idx + 1

    return mejor_fila


def extraer_metadatos_proyecto(filas: list[tuple[Any, ...]], header_row_1based: int) -> dict[str, str]:
    """Extrae metadatos institucionales sobre la tabla."""
    metadatos: dict[str, str] = {}
    claves = {
        "proyecto": "Proyecto",
        "ubicacion": "Ubicación",
        "contratista": "Contratista",
        "mandante": "Mandante",
        "obra": "Obra",
        "fecha": "Fecha",
    }
    for fila in filas[: max(0, header_row_1based - 1)]:
        valores = [v for v in fila if v is not None and str(v).strip() != ""]
        if len(valores) < 2:
            continue
        etiqueta = normalizar_texto(valores[0]).rstrip(":").strip()
        for k, label in claves.items():
            if etiqueta == k or etiqueta.startswith(k):
                val = valores[1]
                metadatos[label] = val.strftime("%d-%m-%Y") if isinstance(val, (dt.datetime, dt.date)) else str(val).strip()
                break
    return metadatos


def construir_opciones_columnas(
    fila_encabezado: tuple[Any, ...], max_cols: int
) -> tuple[list[str], dict[str, int]]:
    """Genera nombres únicos por columna y su índice 0-based."""
    etiquetas: list[str] = []
    mapa_idx: dict[str, int] = {}
    conteo: dict[str, int] = {}

    for col_idx in range(max_cols):
        val = fila_encabezado[col_idx] if col_idx < len(fila_encabezado) else None
        nombre = str(val).strip() if val is not None and str(val).strip() else ""
        if not nombre:
            nombre = f"Columna {openpyxl.utils.get_column_letter(col_idx + 1)}"

        if nombre in conteo:
            conteo[nombre] += 1
            nombre_unico = f"{nombre} ({conteo[nombre]})"
        else:
            conteo[nombre] = 1
            nombre_unico = nombre
        etiquetas.append(nombre_unico)
        mapa_idx[nombre_unico] = col_idx

    return etiquetas, mapa_idx


def sugerir_mapeo_columnas(etiquetas: list[str]) -> dict[str, str | None]:
    """Sugiere automáticamente las columnas clave del presupuesto o programación."""
    sugerencias: dict[str, str | None] = {rol: None for rol in HEADER_KEYWORDS}
    usadas: set[str] = set()

    for rol, keywords in HEADER_KEYWORDS.items():
        mejor_col = None
        mejor_score = 0
        for etiqueta in etiquetas:
            if etiqueta in usadas:
                continue
            norm = normalizar_texto(etiqueta)
            if not norm or norm.startswith("columna "):
                continue
            for prioridad, kw in enumerate(keywords):
                score = 0
                if norm == kw:
                    score = 100 - prioridad
                elif len(kw) >= 4 and kw in norm:
                    score = 60 - prioridad
                if score > mejor_score:
                    mejor_score = score
                    mejor_col = etiqueta
        if mejor_col is not None:
            sugerencias[rol] = mejor_col
            usadas.add(mejor_col)

    return sugerencias


def detectar_columnas_periodos_matriciales(etiquetas: list[str], usadas: set[str]) -> list[str]:
    """Detecta columnas matriciales de periodos (ej. 'Mes 1', 'Ene-26', 'Sem 01', '2026-03')."""
    patron_periodo = re.compile(
        r"^(mes\s*\d+|sem(ana)?\s*\d+|p\d+|(ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)[-/\s]?\d{2,4}|\d{4}[-/]\d{2})$",
        re.IGNORECASE,
    )
    return [et for et in etiquetas if et not in usadas and patron_periodo.match(normalizar_texto(et))]


def _detectar_indices_subtabla_apu(fila: tuple[Any, ...]) -> dict[str, int] | None:
    """Detecta dinámicamente índices de columnas en subtablas APU ('Código | Descripción | ... | Total')."""
    norm_celdas = [normalizar_texto(c) for c in fila]
    mapa: dict[str, int] = {}
    for idx, txt in enumerate(norm_celdas):
        if not txt:
            continue
        if txt in {"codigo", "item", "cod"} and "codigo" not in mapa:
            mapa["codigo"] = idx
        elif ("descripcion" in txt or "recurso" in txt) and "descripcion" not in mapa:
            mapa["descripcion"] = idx
        elif "rendimiento" in txt and "rendimiento" not in mapa:
            mapa["rendimiento"] = idx
        elif txt in {"unidad", "und", "un"} and "unidad" not in mapa:
            mapa["unidad"] = idx
        elif "perdida" in txt and "perdida" not in mapa:
            mapa["perdida"] = idx
        elif ("costo unitario" in txt or "precio unitario" in txt) and "pu" not in mapa:
            mapa["pu"] = idx
        elif txt == "total" and "total" not in mapa:
            mapa["total"] = idx

    if "descripcion" in mapa and "total" in mapa:
        return mapa
    return None


def parsear_hoja_apu(
    codigo_partida: str,
    nombre_partida: str,
    capitulo: str,
    unidad_partida: str,
    cantidad_partida: float,
    total_partida: float,
    filas_apu: list[tuple[Any, ...]],
) -> list[dict[str, Any]]:
    """
    Extrae insumos (Materiales, Maquinaria, Mano de Obra, Subcontratos) desde una hoja APU
    detectando dinámicamente las columnas de la subtabla y manteniendo consistencia numérica.
    """
    recursos: list[dict[str, Any]] = []
    tipo_actual = "Materiales"
    en_seccion_recursos = False
    total_apu_acumulado = 0.0

    # Índices por defecto para Anexo N° 4, actualizados dinámicamente al encontrar cabecera interna
    cols_apu = {"codigo": 1, "descripcion": 2, "rendimiento": 3, "unidad": 4, "perdida": 5, "pu": 6, "total": 7}

    def val_col(fila: tuple[Any, ...], key: str) -> Any:
        idx = cols_apu.get(key)
        return fila[idx] if (idx is not None and 0 <= idx < len(fila)) else None

    for fila in filas_apu:
        # Buscar cabecera de sección en primeras columnas no vacías
        primeros_textos = [normalizar_texto(c) for c in fila[:4] if c is not None and str(c).strip()]
        primer_txt = primeros_textos[0] if primeros_textos else ""

        if primer_txt.startswith(("a-", "a -")):
            tipo_actual = "Materiales"
            en_seccion_recursos = True
            continue
        if primer_txt.startswith(("b-", "b -")):
            tipo_actual = "Maquinaria / Equipos"
            en_seccion_recursos = True
            continue
        if primer_txt.startswith(("c-", "c -")):
            tipo_actual = "Mano de Obra"
            en_seccion_recursos = True
            continue
        if primer_txt.startswith(("d-", "d -")):
            tipo_actual = "Subcontratos"
            en_seccion_recursos = True
            continue

        if not en_seccion_recursos:
            continue

        # Detectar fila de encabezados de la subtabla APU para adaptar índices dinámicamente
        nuevo_mapa = _detectar_indices_subtabla_apu(fila)
        if nuevo_mapa is not None:
            cols_apu = {**cols_apu, **nuevo_mapa}
            continue

        celda_cod = val_col(fila, "codigo")
        celda_desc = val_col(fila, "descripcion")
        celda_rend = val_col(fila, "rendimiento")
        celda_unit = val_col(fila, "unidad")
        celda_perd = val_col(fila, "perdida")
        celda_pu = val_col(fila, "pu")
        celda_tot = val_col(fila, "total")

        texto_cod = str(celda_cod).strip() if celda_cod is not None else ""
        norm_cod = normalizar_texto(texto_cod)

        if celda_pu and "subtotal" in normalizar_texto(celda_pu):
            continue
        if "total costo unitario" in norm_cod or "firma" in norm_cod:
            break

        tot_unit_apu = parsear_numero(celda_tot)
        if tot_unit_apu is None or tot_unit_apu == 0:
            continue

        desc_rec = re.sub(r"\s+", " ", str(celda_desc)).strip() if celda_desc is not None else ""
        if not desc_rec and celda_perd is not None and isinstance(celda_perd, str):
            desc_rec = celda_perd.strip()
        if not desc_rec:
            continue

        rend = parsear_numero(celda_rend)
        perd = parsear_numero(celda_perd)
        pu_insumo = parsear_numero(celda_pu)
        es_leyes = "leyes" in normalizar_texto(desc_rec)
        unit_rec = normalizar_unidad_estandar(celda_unit) or ("%" if es_leyes else "UN")

        if rend is not None and rend > 0:
            factor_perd = perd if (perd is not None and perd > 0) else 1.0
            cant_total_recurso = rend * factor_perd * cantidad_partida
        else:
            cant_total_recurso = cantidad_partida

        monto_total_recurso = tot_unit_apu * cantidad_partida
        if pu_insumo is not None and pu_insumo > 0 and not es_leyes:
            pu_efectivo = pu_insumo
        else:
            pu_efectivo = monto_total_recurso / cant_total_recurso if cant_total_recurso > 0 else tot_unit_apu

        total_apu_acumulado += monto_total_recurso
        recursos.append(
            {
                "Código": codigo_partida,
                "Partida": nombre_partida,
                "Capítulo": capitulo,
                "Unidad_Partida": unidad_partida,
                "Cantidad_Partida": cantidad_partida,
                "Código_Recurso": texto_cod,
                "Recurso": desc_rec,
                "Tipo_Recurso": tipo_actual,
                "Unidad": unit_rec,
                "Cantidad": cant_total_recurso,
                "Precio_Unitario": pu_efectivo,
                "Total": monto_total_recurso,
                "Fecha": pd.NaT,
                "Costo_Real": np.nan,
            }
        )

    if recursos and total_apu_acumulado > 0 and abs(total_apu_acumulado - total_partida) > 1.0:
        factor_ajuste = total_partida / total_apu_acumulado
        if 0.85 <= factor_ajuste <= 1.15:
            for r in recursos:
                r["Total"] *= factor_ajuste
                if r["Cantidad"] > 0:
                    r["Precio_Unitario"] = r["Total"] / r["Cantidad"]
        else:
            return []

    return recursos


def es_fila_resumen_pie(
    item_raw: Any, desc_raw: Any, cant_raw: Any, unit_raw: Any, pu_raw: Any
) -> tuple[bool, str]:
    """Detecta filas resumen de pie de presupuesto evitando falsos positivos sobre partidas válidas."""
    tiene_unidad = unit_raw is not None and str(unit_raw).strip() != ""
    cant_num = parsear_numero(cant_raw)
    pu_num = parsear_numero(pu_raw)

    if tiene_unidad and (cant_num is not None or pu_num is not None):
        return False, ""

    for candidato in (desc_raw, cant_raw, item_raw):
        if candidato is None:
            continue
        norm = normalizar_texto(candidato).upper().rstrip(":").strip()
        if norm in FOOTER_SUMMARY_TOKENS or any(norm.startswith(pref) for pref in SUBTOTAL_PREFIXES):
            return True, norm

    if item_raw is None and desc_raw is None and unit_raw is None and isinstance(cant_raw, str):
        norm_cant = normalizar_texto(cant_raw).upper().strip()
        if norm_cant and parsear_numero(norm_cant) is None:
            return True, norm_cant

    return False, ""


def procesar_datos_excel(
    filas: list[tuple[Any, ...]],
    header_row_1based: int,
    col_indices: dict[str, int | None],
    mapa_col_idx: dict[str, int],
    apu_sheets: dict[str, list[tuple[Any, ...]]],
    expandir_apu: bool,
    cols_periodo_matricial: list[str],
) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, Any]]:
    """Transforma la hoja Excel en un DataFrame estándar de Control de Proyectos."""

    def celda(fila: tuple[Any, ...], idx: int | None) -> Any:
        return fila[idx] if (idx is not None and 0 <= idx < len(fila)) else None

    idx_cod = col_indices.get("codigo")
    idx_part = col_indices.get("partida")
    idx_cap = col_indices.get("capitulo")
    idx_rec = col_indices.get("recurso")
    idx_tipo = col_indices.get("tipo_recurso")
    idx_unit = col_indices.get("unidad")
    idx_cant = col_indices.get("cantidad")
    idx_pu = col_indices.get("precio_unitario")
    idx_tot = col_indices.get("total")
    idx_fecha = col_indices.get("fecha")
    idx_real = col_indices.get("costo_real")

    filas_partidas: list[dict[str, Any]] = []
    filas_recursos_expandidos: list[dict[str, Any]] = []
    resumen_pie: list[dict[str, Any]] = []
    filas_con_formula_vacia = 0

    capitulo_actual = "General"

    for num_fila, fila in enumerate(filas[header_row_1based:], start=header_row_1based + 1):
        vals_check = [
            celda(fila, i)
            for i in (idx_cod, idx_part, idx_cap, idx_rec, idx_unit, idx_cant, idx_pu, idx_tot)
            if i is not None
        ]
        if not any(v is not None and str(v).strip() != "" for v in vals_check):
            continue

        raw_cod = celda(fila, idx_cod)
        raw_part = celda(fila, idx_part)
        raw_cap = celda(fila, idx_cap)
        raw_rec = celda(fila, idx_rec)
        raw_tipo = celda(fila, idx_tipo)
        raw_unit = celda(fila, idx_unit)
        raw_cant = celda(fila, idx_cant)
        raw_pu = celda(fila, idx_pu)
        raw_tot = celda(fila, idx_tot)
        raw_fecha = celda(fila, idx_fecha)
        raw_real = celda(fila, idx_real)

        es_pie, etiqueta_pie = es_fila_resumen_pie(raw_cod, raw_part, raw_cant, raw_unit, raw_pu)
        if es_pie:
            tot_pie = parsear_numero(raw_tot)
            pu_pie = parsear_numero(raw_pu)
            if tot_pie is not None or pu_pie is not None:
                resumen_pie.append(
                    {
                        "Concepto": etiqueta_pie,
                        "Factor": pu_pie,
                        "Monto": tot_pie if tot_pie is not None else pu_pie,
                    }
                )
            continue

        cod_str = normalizar_item(raw_cod, capitulo_actual)
        part_str = re.sub(r"\s+", " ", str(raw_part)).strip() if raw_part is not None else ""
        cap_val = re.sub(r"\s+", " ", str(raw_cap)).strip() if raw_cap is not None else ""
        rec_str = re.sub(r"\s+", " ", str(raw_rec)).strip() if raw_rec is not None else ""
        unit_str = normalizar_unidad_estandar(raw_unit)

        cant_val = parsear_numero(raw_cant)
        pu_val = parsear_numero(raw_pu)
        tot_val = parsear_numero(raw_tot)
        real_val = parsear_numero(raw_real)

        if not cod_str and not unit_str and cant_val is None and pu_val is None and tot_val is None:
            continue

        if cant_val is not None and pu_val is not None and tot_val is None:
            tot_val = cant_val * pu_val
        elif cant_val is not None and pu_val is None and tot_val is None:
            filas_con_formula_vacia += 1

        profundidad = len(cod_str.split(".")) if re.fullmatch(r"\d+(\.\d+)*", cod_str) else 0
        tiene_valores = any(v is not None for v in (cant_val, pu_val, tot_val)) or bool(unit_str)

        if not cap_val:
            if not tiene_valores and part_str:
                if profundidad == 1 or not cod_str:
                    capitulo_actual = f"{cod_str} - {part_str}" if cod_str else part_str
                continue
            elif profundidad == 1 and part_str:
                capitulo_actual = f"{cod_str} - {part_str}"
            cap_efectivo = capitulo_actual
        else:
            cap_efectivo = cap_val
            if not tiene_valores:
                continue

        fecha_dt = pd.NaT
        if raw_fecha is not None and str(raw_fecha).strip() != "":
            fecha_dt = pd.to_datetime(raw_fecha, errors="coerce", dayfirst=True)

        cant_f = cant_val if cant_val is not None else 0.0
        pu_f = pu_val if pu_val is not None else 0.0
        tot_f = tot_val if tot_val is not None else 0.0
        nombre_partida = part_str or rec_str or f"Ítem {cod_str}"

        registro_base = {
            "Código": cod_str or f"F-{num_fila}",
            "Partida": nombre_partida,
            "Capítulo": cap_efectivo,
            "Unidad_Partida": unit_str or "UN",
            "Cantidad_Partida": cant_f,
            "Código_Recurso": cod_str,
            "Recurso": rec_str or nombre_partida,
            "Tipo_Recurso": normalizar_tipo_recurso(raw_tipo, cod_str),
            "Unidad": unit_str or "UN",
            "Cantidad": cant_f,
            "Precio_Unitario": pu_f,
            "Total": tot_f,
            "Fecha": fecha_dt,
            "Costo_Real": real_val if real_val is not None else np.nan,
        }

        if cols_periodo_matricial:
            pares_periodo = [
                (col_p, parsear_numero(celda(fila, mapa_col_idx[col_p])))
                for col_p in cols_periodo_matricial
            ]
            pares_activos = [(c, v) for c, v in pares_periodo if v is not None and v != 0]
            if pares_activos:
                suma_matricial = sum(v for _, v in pares_activos)
                for col_p, val_p in pares_activos:
                    reg_p = dict(registro_base)
                    reg_p["Total"] = val_p
                    reg_p["Fecha"] = col_p
                    # Evitar replicar Costo_Real completo en cada periodo: prorratear proporcionalmente
                    if real_val is not None and suma_matricial > 0:
                        reg_p["Costo_Real"] = real_val * (val_p / suma_matricial)
                    filas_partidas.append(reg_p)
            else:
                filas_partidas.append(registro_base)
        else:
            filas_partidas.append(registro_base)

        if expandir_apu and cod_str in apu_sheets and cant_f > 0 and tot_f > 0:
            recs_apu = parsear_hoja_apu(
                codigo_partida=cod_str,
                nombre_partida=nombre_partida,
                capitulo=cap_efectivo,
                unidad_partida=unit_str or "UN",
                cantidad_partida=cant_f,
                total_partida=tot_f,
                filas_apu=apu_sheets[cod_str],
            )
            filas_recursos_expandidos.extend(recs_apu if recs_apu else [registro_base])
        elif expandir_apu:
            filas_recursos_expandidos.append(registro_base)

    datos_finales = filas_recursos_expandidos if (expandir_apu and filas_recursos_expandidos) else filas_partidas
    df = pd.DataFrame(datos_finales)
    df_pie = pd.DataFrame(resumen_pie)

    if df.empty:
        return df, df_pie, {"formulas_vacias": filas_con_formula_vacia, "expandido_apu": False}

    if not (expandir_apu and filas_recursos_expandidos):
        codigos = [c for c in df["Código"].tolist() if re.fullmatch(r"\d+(\.\d+)*", str(c))]
        es_padre_sub = []
        for _, r in df.iterrows():
            c = str(r["Código"])
            sin_cant = r["Cantidad"] == 0 and r["Precio_Unitario"] == 0
            es_padre_sub.append(
                bool(c and sin_cant and r["Total"] > 0 and any(x != c and x.startswith(f"{c}.") for x in codigos))
            )
        df = df[~pd.Series(es_padre_sub, index=df.index)].reset_index(drop=True)

    info_extra = {
        "formulas_vacias": filas_con_formula_vacia,
        "expandido_apu": bool(expandir_apu and filas_recursos_expandidos),
        "partidas_apu_vinculadas": (
            len({r["Código"] for r in filas_recursos_expandidos if r["Código"] in apu_sheets})
            if expandir_apu
            else 0
        ),
    }
    return df, df_pie, info_extra
