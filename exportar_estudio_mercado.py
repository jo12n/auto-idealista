"""
Exportación segura de viviendas estructuradas por Gemini hacia el Excel principal
`PLURIFAMILIARES - ESTUDIO DE MERCADO 2025.xlsx`:

  1. Pestaña `APT INFO` (tabla `APARTAMENTOS_INFO`):
     - Inserta cada vivienda nueva en la penúltima fila de la tabla (justo antes de la
       fila de totales `SUBTOTAL(...)`, desplazando esta hacia abajo).
     - Rellena `CÓDIGO PROMOCIÓN` (obtenido de `PROMOCIONES`) y los datos de la vivienda
       (`PORTAL`, `ALTURA`, `LETRA`, `HAB`, `GARAJES`, `SUP_CONST`, `SUP_ÚTIL_VIV`,
       `SUP_ÚTIL_TERR_JARD`, `DUPLEX`), **manteniendo todas las fórmulas** de la fila
       anterior (incluido `PRECIO BRUTO`, que se calcula desde `HISTORIAL PRECIOS`).

  2. Pestaña `HISTORIAL PRECIOS` (tabla `HISTORIAL_PRECIOS`):
     - Inserta cada registro en la penúltima fila de la tabla (justo antes de la fila
       de totales), manteniendo las fórmulas de la fila anterior.
     - Rellena `FECHA` (fecha de descarga del HTML de referencia en formato fecha Excel),
       `CÓDIGO PROMOCIÓN`, `APT` (`<PORTAL>-<ALTURA><LETRA>`) y `PRECIO` (precio bruto
       en formato de euros de Excel).

Modifica únicamente los XML afectados dentro del `.xlsx` (`sheet10`, `sheet11`,
`table4`, `table5`, `sharedStrings`, `workbook`) para preservar intactos el Dashboard,
los Slicers, las tablas dinámicas, validaciones y estilos.
"""

from __future__ import annotations

import json
import logging
import os
import re
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Optional
from xml.sax.saxutils import escape as xml_escape

from interfaz_promociones import (
    MAIN_NS,
    REL_NS,
    PromocionInfo,
    _append_shared_strings,
    _norm_key,
    _read_cell_text,
    _read_shared_strings_list,
    clean_folder_name,
    load_catalog_from_excel,
)

APT_INFO_SHEET_NAME = "APT INFO"
HISTORIAL_SHEET_NAME = "HISTORIAL PRECIOS"

EXCEL_EPOCH = date(1899, 12, 30)


def excel_date_serial(d: date) -> int:
    """Convierte una fecha Python al número de serie entero de fechas de Excel (sistema 1900)."""
    return (d - EXCEL_EPOCH).days


def get_html_download_date(html_path: Path) -> date:
    """
    Obtiene la fecha de descarga del archivo HTML de referencia.
    En Windows NTFS, `st_mtime` conserva la fecha original de descarga incluso si el archivo
    se movió o copió a otra carpeta de zona/promoción.
    """
    stat = html_path.stat()
    return datetime.fromtimestamp(stat.st_mtime).date()


def _clean_val(raw: Any) -> Any:
    if raw is None:
        return None
    if isinstance(raw, str):
        s = raw.strip()
        if s.upper() in {"", "NONE", "NULL"}:
            return None
        return s
    return raw


def _as_int_if_pure_digits(val: Any) -> Any:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, int):
        return val
    if isinstance(val, float) and val.is_integer():
        return int(val)
    s = str(val).strip()
    if re.fullmatch(r"\d+", s):
        return int(s)
    return s


def _as_float(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def _as_int(val: Any) -> Optional[int]:
    fv = _as_float(val)
    if fv is None:
        return None
    return int(round(fv))


def _format_num_xml(val: float | int) -> str:
    if isinstance(val, int):
        return str(val)
    if val.is_integer():
        return str(int(val))
    return f"{val:.10g}"


def build_apt_code(portal: Any, altura: Any, letra: Any) -> str:
    """Construye `APT` como concatenación de `<PORTAL>-<ALTURA><LETRA>` (igual que la fórmula Excel)."""
    p = "" if _clean_val(portal) is None else str(_clean_val(portal)).strip()
    a = "" if _clean_val(altura) is None else str(_clean_val(altura)).strip()
    l = "" if _clean_val(letra) is None else str(_clean_val(letra)).strip()
    return f"{p}-{a}{l}"


def _calc_precio_est_terr_jard(sup_terr: Optional[float]) -> float:
    """Replica la fórmula de `PRECIO_EST_TERR_JARD` en `APT INFO` para valor cacheado."""
    t = 0.0 if sup_terr is None else sup_terr
    if t <= 20.0:
        return round(t * 600.0, 2)
    if t <= 40.0:
        return round(20.0 * 600.0 + (t - 20.0) * 500.0, 2)
    return round(20.0 * 600.0 + 20.0 * 500.0 + (t - 40.0) * 400.0, 2)


def resolve_promocion_for_html(
    html_path: Path,
    input_dir: Path,
    excel_path: Path,
    logger: Optional[logging.Logger] = None,
) -> Optional[PromocionInfo]:
    """
    Si un HTML está dentro de `html_entrada/<ZONA>/<PROMOCIÓN>/archivo.html`,
    resuelve automáticamente su `PromocionInfo` (con `CÓDIGO PROMOCIÓN`) desde el Excel.
    """
    if not excel_path.is_file():
        return None
    try:
        rel = html_path.resolve().relative_to(input_dir.resolve())
    except ValueError:
        return None
    parts = rel.parts
    if len(parts) < 3:
        return None

    zona_folder = _norm_key(parts[0])
    promo_folder = _norm_key(parts[1])

    try:
        _, promociones = load_catalog_from_excel(excel_path, input_dir, logger=None)
    except Exception as exc:
        if logger:
            logger.warning("No se pudo cargar catálogo de promociones desde %s: %s", excel_path.name, exc)
        return None

    for p in promociones:
        if _norm_key(clean_folder_name(p.zona)) == zona_folder and _norm_key(
            clean_folder_name(p.nombre)
        ) == promo_folder:
            return p
    return None


def _locate_sheet_and_table_paths(
    zf: zipfile.ZipFile,
    sheet_name: str,
) -> tuple[str, str]:
    ns = {"m": MAIN_NS}
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rid_to_target = {el.attrib["Id"]: el.attrib["Target"] for el in rels_root}

    sheet_path: Optional[str] = None
    for sh in wb_root.findall(".//m:sheet", ns):
        if sh.attrib.get("name") == sheet_name:
            rid = sh.attrib.get(f"{{{REL_NS}}}id", "")
            target = rid_to_target.get(rid, "")
            if target:
                sheet_path = "xl/" + target.lstrip("/")
            break

    if not sheet_path or sheet_path not in zf.namelist():
        raise ValueError(f"No se encontró la hoja '{sheet_name}' dentro del archivo Excel.")

    table_path: Optional[str] = None
    sheet_rels = f"xl/worksheets/_rels/{Path(sheet_path).name}.rels"
    if sheet_rels in zf.namelist():
        srels_root = ET.fromstring(zf.read(sheet_rels))
        for rel in srels_root:
            if rel.attrib.get("Type", "").endswith("/table"):
                tgt = rel.attrib.get("Target", "")
                candidate = (
                    "xl/" + tgt[3:]
                    if tgt.startswith("../")
                    else "xl/worksheets/" + tgt.lstrip("/")
                )
                if candidate in zf.namelist():
                    table_path = candidate
                    break

    if not table_path:
        raise ValueError(f"No se encontró la tabla estructurada de la hoja '{sheet_name}'.")

    return sheet_path, table_path


def _parse_table_bounds(table_xml: str) -> tuple[str, int, str, int, int]:
    """
    Extrae `(start_col, start_row, end_col, end_row, totals_row_count)` del atributo `ref`
    de `<table>` (ej. `ref="B2:X1510" totalsRowCount="1"`).
    """
    root = ET.fromstring(table_xml.encode("utf-8"))
    ref = root.attrib.get("ref", "")
    m = re.fullmatch(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", ref)
    if not m:
        raise ValueError(f"Rango de tabla no reconocido: {ref!r}")
    totals_count = int(root.attrib.get("totalsRowCount", "0"))
    return m.group(1), int(m.group(2)), m.group(3), int(m.group(4)), totals_count


def _update_table_xml_ranges(
    table_xml: str,
    start_col: str,
    start_row: int,
    end_col: str,
    old_end_row: int,
    new_end_row: int,
    totals_count: int,
) -> str:
    """
    Actualiza `ref` de `<table>`, `<autoFilter>`, `<sortState>` y `<sortCondition>`
    cuando se añaden filas antes de la fila de totales.
    """
    old_data_end = old_end_row - totals_count
    new_data_end = new_end_row - totals_count

    updated = table_xml
    # 1. Rango principal de la tabla (incluye fila de totales si totals_count > 0)
    updated = re.sub(
        rf'(<table\b[^>]*?\bref="{start_col}{start_row}:{end_col}){old_end_row}(")',
        rf"\g<1>{new_end_row}\g<2>",
        updated,
        count=1,
    )
    # 2. autoFilter (puede cubrir hasta data_end o end_row)
    updated = re.sub(
        rf'(<autoFilter\b[^>]*?\bref="{start_col}{start_row}:{end_col}){old_data_end}(")',
        rf"\g<1>{new_data_end}\g<2>",
        updated,
        count=1,
    )
    updated = re.sub(
        rf'(<autoFilter\b[^>]*?\bref="{start_col}{start_row}:{end_col}){old_end_row}(")',
        rf"\g<1>{new_end_row}\g<2>",
        updated,
        count=1,
    )
    # 3. sortState y sortCondition (hasta la última fila de datos)
    updated = re.sub(
        rf'(<sortState\b[^>]*?\bref="[A-Z]+\d+:[A-Z]+){old_data_end}(")',
        rf"\g<1>{new_data_end}\g<2>",
        updated,
    )
    updated = re.sub(
        rf'(<sortCondition\b[^>]*?\bref="[A-Z]+\d+:[A-Z]+){old_data_end}(")',
        rf"\g<1>{new_data_end}\g<2>",
        updated,
    )
    return updated


def _shift_row_xml_by(row_chunk: str, delta: int) -> str:
    """
    Desplaza en `+delta` el número de fila de `<row>`, de todas sus celdas `<c>` y de
    cualquier referencia explícita a su propia fila dentro de `<f>...</f>`
    (p. ej. `VLOOKUP(G3,PROMOCIONES[],5,FALSE)` -> `VLOOKUP(G4,...)`).
    """
    row_m = re.match(r'^<row\b[^>]*?\br="(\d+)"', row_chunk)
    old_row_num = int(row_m.group(1)) if row_m else None

    shifted = re.sub(
        r'^(<row\b[^>]*?\br=")(\d+)(")',
        lambda m: f"{m.group(1)}{int(m.group(2)) + delta}{m.group(3)}",
        row_chunk,
        count=1,
    )
    shifted = re.sub(
        r'(<c\b[^>]*?\br=")([A-Z]+)(\d+)(")',
        lambda m: f"{m.group(1)}{m.group(2)}{int(m.group(3)) + delta}{m.group(4)}",
        shifted,
    )
    if old_row_num is not None and delta != 0:
        new_row_num = old_row_num + delta

        def _shift_formula_tag(fm: re.Match[str]) -> str:
            f_open, f_body, f_close = fm.group(1), fm.group(2), fm.group(3)
            new_body = re.sub(
                rf"(?<![A-Za-z0-9_])([A-Z]+){old_row_num}(?![A-Za-z0-9_])",
                rf"\g<1>{new_row_num}",
                f_body,
            )
            return f"{f_open}{new_body}{f_close}"

        shifted = re.sub(
            r"(<f\b[^>]*>)(.*?)(</f>)",
            _shift_formula_tag,
            shifted,
            flags=re.DOTALL,
        )
    return shifted


def _insert_rows_in_sheet_xml(
    sheet_xml: str,
    insert_row: int,
    new_rows_xml: list[str],
) -> str:
    """
    Inserta `new_rows_xml` a partir de `insert_row` en `<sheetData>`,
    desplazando todas las filas con `r >= insert_row` en `+len(new_rows_xml)`.
    """
    if not new_rows_xml:
        return sheet_xml

    delta = len(new_rows_xml)
    combined_new = "".join(new_rows_xml)

    sd_match = re.search(r"(<sheetData\b[^>]*>)(.*?)(</sheetData>)", sheet_xml, flags=re.DOTALL)
    if not sd_match:
        raise ValueError("Formato inesperado en hoja XML (falta <sheetData>).")

    sd_open, sd_body, sd_close = sd_match.group(1), sd_match.group(2), sd_match.group(3)
    row_pattern = re.compile(r"<row\b[^>]*>.*?</row>|<row\b[^>]*/>", flags=re.DOTALL)

    out_parts: list[str] = []
    pos = 0
    inserted = False

    for m in row_pattern.finditer(sd_body):
        out_parts.append(sd_body[pos : m.start()])
        chunk = m.group(0)
        r_match = re.search(r'\br="(\d+)"', chunk)
        r_num = int(r_match.group(1)) if r_match else -1

        if r_num >= insert_row:
            if not inserted:
                out_parts.append(combined_new)
                inserted = True
            out_parts.append(_shift_row_xml_by(chunk, delta))
        else:
            out_parts.append(chunk)
        pos = m.end()

    out_parts.append(sd_body[pos:])
    if not inserted:
        out_parts.append(combined_new)

    new_sd = sd_open + "".join(out_parts) + sd_close
    return sheet_xml[: sd_match.start()] + new_sd + sheet_xml[sd_match.end() :]


def _extract_row_template(
    sheet_xml: str,
    target_row_num: int,
) -> tuple[dict[str, str], dict[str, str]]:
    """
    Lee los estilos `s` y las fórmulas `<f>` de `target_row_num` (la última fila de datos
    antes de la fila de totales). Si una celda usa fórmula compartida (`t="shared"`),
    busca la definición maestra `si` en la misma hoja y devuelve su texto de fórmula.
    """
    ns = {"m": MAIN_NS}
    root = ET.fromstring(sheet_xml.encode("utf-8"))

    shared_masters: dict[str, tuple[int, str]] = {}
    target_row_el: Optional[ET.Element] = None

    for row_el in root.findall(".//m:sheetData/m:row", ns):
        r_num = int(row_el.attrib["r"])
        if r_num == target_row_num:
            target_row_el = row_el
        for c in row_el.findall("m:c", ns):
            f_el = c.find("m:f", ns)
            if f_el is not None and f_el.attrib.get("t") == "shared" and f_el.text:
                si = f_el.attrib.get("si", "")
                if si:
                    shared_masters[si] = (r_num, f_el.text)

    if target_row_el is None:
        raise ValueError(f"No se encontró la fila plantilla {target_row_num} en la hoja.")

    styles: dict[str, str] = {}
    formulas: dict[str, str] = {}

    for c in target_row_el.findall("m:c", ns):
        col = re.sub(r"\d+", "", c.attrib.get("r", ""))
        if "s" in c.attrib:
            styles[col] = c.attrib["s"]
        f_el = c.find("m:f", ns)
        if f_el is not None:
            if f_el.text:
                formulas[col] = f_el.text
            elif f_el.attrib.get("t") == "shared":
                si = f_el.attrib.get("si", "")
                if si in shared_masters:
                    master_row, master_formula = shared_masters[si]
                    # Adaptar referencias de fila del maestro a target_row_num
                    adapted = re.sub(
                        rf"\b([A-Z]+){master_row}\b",
                        rf"\g<1>{target_row_num}",
                        master_formula,
                    )
                    formulas[col] = adapted

    return styles, formulas


def _adapt_formula_row(formula: str, template_row: int, target_row: int) -> str:
    """Actualiza referencias explícitas a `template_row` (ej. `G1978`, `F1509`) hacia `target_row`."""
    if template_row == target_row:
        return formula
    return re.sub(
        rf"(?<![A-Za-z0-9_])([A-Z]+){template_row}(?![A-Za-z0-9_])",
        rf"\g<1>{target_row}",
        formula,
    )


def _canon_promo_code(raw: Any) -> str:
    """Normaliza `CÓDIGO PROMOCIÓN` (ej. '2.16' -> '02.16', quita espacios y acentos)."""
    s = re.sub(r"\s+", "", _norm_key(str(raw or "")))
    m = re.fullmatch(r"(\d+)\.(\d+)", s)
    if m:
        return f"{int(m.group(1)):02d}.{int(m.group(2)):02d}"
    return s


def _canon_portal(raw: Any) -> str:
    """Normaliza `PORTAL` (ej. '07' -> '7', '1 & 2' -> '1Y2', sin espacios ni acentos)."""
    s = re.sub(r"\s+", "", _norm_key(str(raw or "")))
    if not s or s in {"NONE", "NULL"}:
        return ""
    s = re.sub(r"^0+(\d)", r"\1", s)
    return s.replace("&", "Y")


def _canon_altura(raw: Any) -> str:
    """
    Normaliza `ALTURA` para comparar viviendas aunque difieran en espacios, acentos u
    ordinales (ej. 'ÁTICO (4)', 'ÁTICO(4)', '4 (ÁTICO)' -> 'ATICO(4)'; 'BAJO ', 'BJ' -> 'BAJO';
    '1º', '01', '1' -> '1').
    """
    raw_str = str(raw or "").strip()
    if not raw_str:
        return ""
    # Quitar símbolos ordinales antes de NFKD (NFKD convierte 'º'/'ª' en 'o'/'a')
    m_ord = re.fullmatch(r"0*(\d+)\s*[ºª°]", raw_str)
    if m_ord:
        return str(int(m_ord.group(1)))
    s = re.sub(r"\s+", " ", _norm_key(raw_str)).strip()
    if not s or s in {"NONE", "NULL"}:
        return ""
    if s in {"BAJO", "BAJA", "PB", "BJ"}:
        return "BAJO"
    if "ATICO" in s:
        if re.fullmatch(r"ATICO[A-Z]", s):
            return s
        m = re.search(r"\d+", s)
        return f"ATICO({int(m.group(0))})" if m else "ATICO"
    m = re.fullmatch(r"0*(\d+)", s)
    if m:
        return str(int(m.group(1)))
    return s.replace(" ", "")


def _canon_letra(raw: Any) -> str:
    """Normaliza `LETRA` (sin espacios, mayúsculas, sin acentos)."""
    s = re.sub(r"\s+", "", _norm_key(str(raw or "")))
    if not s or s in {"NONE", "NULL"}:
        return ""
    return s


def _canon_apt(raw: Any) -> str:
    """Normaliza `APT` (ej. '1-ÁTICO (4)A' y '1-ÁTICO(4)A' -> '1-ATICO(4)A')."""
    text = str(raw or "").strip()
    if not text or text == "-":
        return ""
    text = re.sub(r"(\d+)\s*[ºª°]", r"\1", text)
    if "-" in text:
        p_part, rest = text.split("-", 1)
        p_norm = _canon_portal(p_part)
        rest_norm = re.sub(r"\s+", "", _norm_key(rest))
        rest_norm = re.sub(r"ATICO\(?(\d+)\)?", r"ATICO(\1)", rest_norm)
        return f"{p_norm}-{rest_norm}"
    return re.sub(r"\s+", "", _norm_key(text))


def _canon_cod_vivienda(raw: Any) -> str:
    """Normaliza `CÓDIGO VIVIENDA` (`<CÓDIGO PROMOCIÓN>.<APT>`)."""
    text = str(raw or "").strip()
    if not text or text in {".-", "."}:
        return ""
    # El código de promoción suele tener formato NN.NN.<APT>
    m = re.match(r"^(\d+\.\d+)\.(.*)$", text)
    if m:
        promo_part = _canon_promo_code(m.group(1))
        apt_part = _canon_apt(m.group(2))
        return f"{promo_part}.{apt_part}" if apt_part else ""
    if "." in text:
        promo_part, apt_part = text.split(".", 1)
        c_apt = _canon_apt(apt_part)
        return f"{_canon_promo_code(promo_part)}.{c_apt}" if c_apt else ""
    return re.sub(r"\s+", "", _norm_key(text))


@dataclass
class ExistingAptRecord:
    row_num: int
    cod_promo: str
    promocion: str
    apt_code: str
    cod_vivienda: str
    portal: str
    altura: str
    letra: str


def _register_apt_in_index(
    index: dict[tuple[Any, ...], ExistingAptRecord],
    rec: ExistingAptRecord,
) -> None:
    c_promo = _canon_promo_code(rec.cod_promo)
    c_promo_name = _norm_key(rec.promocion)
    c_portal = _canon_portal(rec.portal)
    c_altura = _canon_altura(rec.altura)
    c_letra = _canon_letra(rec.letra)
    c_apt = _canon_apt(rec.apt_code or build_apt_code(rec.portal, rec.altura, rec.letra))
    c_viv = _canon_cod_vivienda(
        rec.cod_vivienda or (f"{rec.cod_promo}.{rec.apt_code}" if rec.cod_promo and rec.apt_code else "")
    )

    has_unit_parts = bool(c_portal or c_altura or c_letra)
    if c_promo and has_unit_parts:
        index.setdefault(("CODE_TUPLE", c_promo, c_portal, c_altura, c_letra), rec)
    if c_promo_name and not c_promo_name.startswith("#") and has_unit_parts:
        index.setdefault(("NAME_TUPLE", c_promo_name, c_portal, c_altura, c_letra), rec)
    if c_viv:
        index.setdefault(("COD_VIV", c_viv), rec)
    if c_promo and c_apt:
        index.setdefault(("CODE_APT", c_promo, c_apt), rec)


def _lookup_existing_apt(
    index: dict[tuple[Any, ...], ExistingAptRecord],
    cod_promo: str,
    promocion_nombre: str,
    portal: Any,
    altura: Any,
    letra: Any,
    apt_code: str,
    cod_vivienda: str,
) -> Optional[ExistingAptRecord]:
    c_promo = _canon_promo_code(cod_promo)
    c_promo_name = _norm_key(promocion_nombre)
    c_portal = _canon_portal(portal)
    c_altura = _canon_altura(altura)
    c_letra = _canon_letra(letra)
    c_apt = _canon_apt(apt_code)
    c_viv = _canon_cod_vivienda(cod_vivienda)
    has_unit_parts = bool(c_portal or c_altura or c_letra)

    candidates: list[tuple[Any, ...]] = []
    if c_promo and has_unit_parts:
        candidates.append(("CODE_TUPLE", c_promo, c_portal, c_altura, c_letra))
    if c_promo_name and has_unit_parts:
        candidates.append(("NAME_TUPLE", c_promo_name, c_portal, c_altura, c_letra))
    if c_viv:
        candidates.append(("COD_VIV", c_viv))
    if c_promo and c_apt:
        candidates.append(("CODE_APT", c_promo, c_apt))

    for key in candidates:
        found = index.get(key)
        if found is not None:
            return found
    return None


def _index_existing_apts(
    sheet_xml: str,
    shared_strings: list[str],
    data_start_row: int,
    data_end_row: int,
) -> dict[tuple[Any, ...], ExistingAptRecord]:
    """
    Construye un índice robusto de todas las viviendas ya presentes en `APT INFO`,
    comprobando promoción (código y nombre), portal, altura, letra, `APT` y `CÓDIGO VIVIENDA`.
    """
    ns = {"m": MAIN_NS}
    root = ET.fromstring(sheet_xml.encode("utf-8"))
    index: dict[tuple[Any, ...], ExistingAptRecord] = {}

    for row_el in root.findall(".//m:sheetData/m:row", ns):
        r_num = int(row_el.attrib["r"])
        if r_num < data_start_row or r_num > data_end_row:
            continue

        cod_promo = ""
        promocion = ""
        apt = ""
        portal = ""
        altura = ""
        letra = ""
        cod_viv = ""

        for c in row_el.findall("m:c", ns):
            col = re.sub(r"\d+", "", c.attrib.get("r", ""))
            if col == "B":
                cod_promo = _read_cell_text(c, shared_strings).strip()
            elif col == "D":
                promocion = _read_cell_text(c, shared_strings).strip()
            elif col == "E":
                apt = _read_cell_text(c, shared_strings).strip()
            elif col == "F":
                portal = _read_cell_text(c, shared_strings).strip()
            elif col == "G":
                altura = _read_cell_text(c, shared_strings).strip()
            elif col == "H":
                letra = _read_cell_text(c, shared_strings).strip()
            elif col == "K":
                cod_viv = _read_cell_text(c, shared_strings).strip()

        if not cod_promo and not (portal or altura or letra) and not cod_viv:
            continue

        apt_resolved = apt if (apt and apt != "-") else build_apt_code(portal, altura, letra)
        viv_resolved = (
            cod_viv
            if (cod_viv and cod_viv not in {".-", "."})
            else (f"{cod_promo}.{apt_resolved}" if cod_promo and apt_resolved != "-" else "")
        )
        rec = ExistingAptRecord(
            row_num=r_num,
            cod_promo=cod_promo,
            promocion=promocion,
            apt_code=apt_resolved,
            cod_vivienda=viv_resolved,
            portal=portal,
            altura=altura,
            letra=letra,
        )
        _register_apt_in_index(index, rec)

    return index


def _collect_historial_index(
    sheet_xml: str,
    shared_strings: list[str],
    data_start_row: int,
    data_end_row: int,
) -> tuple[
    dict[str, list[tuple[int, int, Optional[float]]]],
    set[tuple[int, str, Optional[float]]],
    list[tuple[int, int]],
]:
    """
    Analiza `HISTORIAL PRECIOS` y devuelve:
      - `entries_by_viv`: mapa `cod_viv_canon -> [(fecha_serial, row_num, precio_redondeado), ...]`
      - `exact_keys`: conjunto `(fecha_serial, cod_viv_canon, precio_redondeado)`
      - `row_dates`: lista `[(row_num, fecha_serial), ...]` en orden de aparición de filas
    """
    ns = {"m": MAIN_NS}
    root = ET.fromstring(sheet_xml.encode("utf-8"))
    entries_by_viv: dict[str, list[tuple[int, int, Optional[float]]]] = {}
    exact_keys: set[tuple[int, str, Optional[float]]] = set()
    row_dates: list[tuple[int, int]] = []

    for row_el in root.findall(".//m:sheetData/m:row", ns):
        r_num = int(row_el.attrib["r"])
        if r_num < data_start_row or r_num > data_end_row:
            continue

        fecha_num: Optional[int] = None
        cod_viv = ""
        cod_promo = ""
        apt = ""
        precio_val: Optional[float] = None

        for c in row_el.findall("m:c", ns):
            col = re.sub(r"\d+", "", c.attrib.get("r", ""))
            if col == "B":
                fv = _as_int(_read_cell_text(c, shared_strings))
                if fv is not None:
                    fecha_num = fv
            elif col == "G":
                cod_promo = _read_cell_text(c, shared_strings).strip()
            elif col == "J":
                apt = _read_cell_text(c, shared_strings).strip()
            elif col == "K":
                cod_viv = _read_cell_text(c, shared_strings).strip()
            elif col == "L":
                pv = _as_float(_read_cell_text(c, shared_strings))
                precio_val = round(pv, 2) if pv is not None else None

        if fecha_num is not None:
            row_dates.append((r_num, fecha_num))

        key_viv = cod_viv or (f"{cod_promo}.{apt}" if cod_promo and apt else "")
        canon_viv = _canon_cod_vivienda(key_viv)
        if canon_viv:
            f_val = fecha_num if fecha_num is not None else 0
            entries_by_viv.setdefault(canon_viv, []).append((f_val, r_num, precio_val))
            if fecha_num is not None:
                exact_keys.add((fecha_num, canon_viv, precio_val))

    return entries_by_viv, exact_keys, row_dates


def _find_hist_insert_row(
    row_dates: list[tuple[int, int]],
    fecha_serial: int,
    fallback_insert_row: int,
) -> int:
    """
    Calcula la fila de inserción en `HISTORIAL PRECIOS` manteniendo orden descendente
    por `FECHA` (más recientes arriba), para que `VLOOKUP` en `APT INFO` devuelva siempre
    el precio más reciente de la vivienda.
    """
    for r_num, r_fecha in row_dates:
        if r_fecha <= fecha_serial:
            return r_num
    return fallback_insert_row


def _latest_recorded_price_for_date(
    entries: list[tuple[int, int, Optional[float]]],
    fecha_serial: int,
) -> Optional[float]:
    """
    Devuelve el último precio registrado aplicable para la vivienda en `fecha_serial`.
    Prioriza la fecha más reciente (`-fecha_serial`) y, en caso de empate de fecha,
    la fila superior (`row_num` menor, coincidiendo con `VLOOKUP`).
    """
    valid = [e for e in entries if e[2] is not None]
    if not valid:
        return None
    valid.sort(key=lambda e: (-e[0], e[1]))
    latest_fecha, _, latest_price = valid[0]
    if fecha_serial >= latest_fecha:
        return latest_price
    earlier_or_same = [e for e in valid if e[0] <= fecha_serial]
    if earlier_or_same:
        return earlier_or_same[0][2]
    return latest_price


def _set_full_calc_on_load(workbook_xml: str) -> str:
    """Asegura `fullCalcOnLoad="1"` en `<calcPr .../>` para que Excel recalcule al abrir."""
    if re.search(r"<calcPr\b[^>]*/>", workbook_xml):
        def _repl(m: re.Match[str]) -> str:
            tag = m.group(0)
            if "fullCalcOnLoad=" in tag:
                return re.sub(r'fullCalcOnLoad="[^"]*"', 'fullCalcOnLoad="1"', tag)
            return tag[:-2] + ' fullCalcOnLoad="1"/>'

        return re.sub(r"<calcPr\b[^>]*/>", _repl, workbook_xml, count=1)
    return workbook_xml


def _xml_style_attr(styles: dict[str, str], col: str) -> str:
    return f' s="{styles[col]}"' if col in styles else ""


def _build_value_cell(
    col: str,
    row_num: int,
    value: Any,
    styles: dict[str, str],
    ss_alloc: dict[str, int],
    use_shared_strings: bool,
) -> str:
    s_attr = _xml_style_attr(styles, col)
    ref = f"{col}{row_num}"
    if value is None:
        return f'<c r="{ref}"{s_attr}/>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{s_attr}><v>{_format_num_xml(value)}</v></c>'
    text = str(value)
    if use_shared_strings:
        idx = ss_alloc[text]
        return f'<c r="{ref}"{s_attr} t="s"><v>{idx}</v></c>'
    return f'<c r="{ref}"{s_attr} t="inlineStr"><is><t>{xml_escape(text)}</t></is></c>'


def _build_formula_cell(
    col: str,
    row_num: int,
    formula: str,
    styles: dict[str, str],
    cached_value: Any = None,
) -> str:
    s_attr = _xml_style_attr(styles, col)
    ref = f"{col}{row_num}"
    f_xml = f"<f>{xml_escape(formula)}</f>"
    if cached_value is None:
        return f'<c r="{ref}"{s_attr}>{f_xml}</c>'
    if isinstance(cached_value, (int, float)) and not isinstance(cached_value, bool):
        return f'<c r="{ref}"{s_attr}>{f_xml}<v>{_format_num_xml(cached_value)}</v></c>'
    return f'<c r="{ref}"{s_attr} t="str">{f_xml}<v>{xml_escape(str(cached_value))}</v></c>'


def export_viviendas_to_estudio_mercado(
    gemini_json_files: list[Path],
    codigo_promocion: str,
    zona_nombre: str,
    promocion_nombre: str,
    html_download_date: Optional[date],
    excel_path: Path,
    logger: Optional[logging.Logger] = None,
    skip_historial: bool = False,
) -> dict[str, int]:
    """
    Inserta en `PLURIFAMILIARES - ESTUDIO DE MERCADO 2025.xlsx` las viviendas extraídas
    por Gemini:
      - En `APT INFO` (penúltima fila, antes de totales): datos de vivienda + fórmulas
        (sin sobrescribir `PRECIO BRUTO`, cuya fórmula lo toma de `HISTORIAL PRECIOS`).
      - En `HISTORIAL PRECIOS` (penúltima fila, antes de totales): fecha de descarga del HTML,
        `CÓDIGO PROMOCIÓN`, `APT` (`<PORTAL>-<ALTURA><LETRA>`), `PRECIO` (precio bruto en €)
        y todas las fórmulas de la fila anterior. Si `skip_historial=True` (modo `plano-solo`),
        no se modifica `HISTORIAL PRECIOS`.

    Devuelve `{"apt_added", "apt_skipped", "hist_added", "hist_skipped"}`.
    """
    log = logger or logging.getLogger("exportar_estudio_mercado")
    stats = {"apt_added": 0, "apt_skipped": 0, "hist_added": 0, "hist_skipped": 0}
    if not gemini_json_files:
        return stats

    if not excel_path.is_file():
        raise FileNotFoundError(f"No se encontró el archivo Excel destino: {excel_path}")

    # Cargar los registros válidos de los JSON de Gemini
    records: list[tuple[Path, dict[str, Any]]] = []
    for json_file in gemini_json_files:
        try:
            data = json.loads(json_file.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            log.error("No se pudo leer %s para volcar en %s: %s", json_file.name, excel_path.name, exc)
            continue
        if isinstance(data, dict):
            records.append((json_file, data))

    if not records:
        return stats

    # Comprobar antes de modificar que el Excel no esté bloqueado en modo exclusivo
    try:
        with open(excel_path, "r+b"):
            pass
    except PermissionError as exc:
        raise PermissionError(
            f"No se puede escribir en '{excel_path.name}' porque está abierto en otro programa. "
            "Ciérralo en Excel y vuelve a ejecutar."
        ) from exc

    effective_date = html_download_date or date.today()
    cod_promo = codigo_promocion.strip().upper()
    zona_upper = re.sub(r"\s+", " ", zona_nombre.strip()).upper()
    promo_upper = re.sub(r"\s+", " ", promocion_nombre.strip()).upper()
    fecha_serial = excel_date_serial(effective_date)
    cod_fecha = (
        effective_date.year * 10000
        + effective_date.month * 100
        + effective_date.day
    )

    with zipfile.ZipFile(excel_path, "r") as zin:
        apt_sheet_path, apt_table_path = _locate_sheet_and_table_paths(zin, APT_INFO_SHEET_NAME)
        hist_sheet_path, hist_table_path = _locate_sheet_and_table_paths(zin, HISTORIAL_SHEET_NAME)

        apt_sheet_xml = zin.read(apt_sheet_path).decode("utf-8")
        apt_table_xml = zin.read(apt_table_path).decode("utf-8")
        hist_sheet_xml = zin.read(hist_sheet_path).decode("utf-8")
        hist_table_xml = zin.read(hist_table_path).decode("utf-8")
        wb_xml = zin.read("xl/workbook.xml").decode("utf-8")

        ss_path = "xl/sharedStrings.xml"
        has_ss = ss_path in zin.namelist()
        ss_xml = zin.read(ss_path).decode("utf-8") if has_ss else ""
        ss_list = _read_shared_strings_list(ss_xml) if has_ss else []

        # Analizar límites de ambas tablas (penúltima fila = última fila de datos antes de totales)
        apt_sc, apt_sr, apt_ec, apt_er, apt_totals = _parse_table_bounds(apt_table_xml)
        apt_template_row = apt_er - apt_totals  # ej. 1509 (antes de totales 1510)
        apt_insert_row = apt_template_row + 1   # ej. 1510 (penúltima tras desplazar totales)
        apt_styles, apt_formulas = _extract_row_template(apt_sheet_xml, apt_template_row)

        hist_sc, hist_sr, hist_ec, hist_er, hist_totals = _parse_table_bounds(hist_table_xml)
        hist_template_row = hist_er - hist_totals  # ej. 1978 (antes de totales 1979)
        hist_fallback_insert_row = hist_template_row + 1
        hist_styles, hist_formulas = _extract_row_template(hist_sheet_xml, hist_template_row)

        existing_apt_index = _index_existing_apts(
            apt_sheet_xml, ss_list, apt_sr + 1, apt_template_row
        )
        hist_entries_by_viv, hist_exact_keys, hist_row_dates = _collect_historial_index(
            hist_sheet_xml, ss_list, hist_sr + 1, hist_template_row
        )
        hist_insert_row = _find_hist_insert_row(
            hist_row_dates, fecha_serial, hist_fallback_insert_row
        )

        # Preparar filas a insertar y recolectar todas las cadenas para sharedStrings
        apt_pending: list[dict[str, Any]] = []
        hist_pending: list[dict[str, Any]] = []
        strings_needed: list[str] = []

        for json_file, data in records:
            portal_raw = _clean_val(data.get("PORTAL"))
            altura_raw = _clean_val(data.get("ALTURA"))
            letra_raw = _clean_val(data.get("LETRA"))

            portal_val = _as_int_if_pure_digits(portal_raw)
            altura_val = _as_int_if_pure_digits(altura_raw)
            letra_val = str(letra_raw).upper() if letra_raw is not None else None
            if isinstance(portal_val, str):
                portal_val = portal_val.upper()
            if isinstance(altura_val, str):
                altura_val = altura_val.upper()

            apt_code = build_apt_code(portal_val, altura_val, letra_val)
            cod_vivienda = f"{cod_promo}.{apt_code}"

            hab_val = _as_int(_clean_val(data.get("HAB")))
            garajes_val = _as_int(_clean_val(data.get("GARAJES")))
            sup_const_comunes_val = _as_float(_clean_val(data.get("SUP_CONST_COMUNES")))
            sup_const_val = _as_float(_clean_val(data.get("SUP_CONST")))
            sup_util_val = _as_float(_clean_val(data.get("SUP_ÚTIL_VIV")))
            sup_terr_val = _as_float(_clean_val(data.get("SUP_ÚTIL_TERR_JARD")))
            precio_bruto_val = _as_float(_clean_val(data.get("PRECIO BRUTO")))
            duplex_val = _as_int(_clean_val(data.get("DUPLEX")))

            # 1. Revisar promoción, portal, altura, letra y código en APT INFO para no duplicar
            existing_rec = _lookup_existing_apt(
                index=existing_apt_index,
                cod_promo=cod_promo,
                promocion_nombre=promo_upper,
                portal=portal_val,
                altura=altura_val,
                letra=letra_val,
                apt_code=apt_code,
                cod_vivienda=cod_vivienda,
            )

            if existing_rec is not None:
                log.info(
                    "  APT INFO: vivienda ya existente %s (promoción=%s, portal=%s, altura=%s, letra=%s, fila %d); no se repite.",
                    existing_rec.cod_vivienda or cod_vivienda,
                    existing_rec.promocion or promo_upper,
                    existing_rec.portal or portal_val,
                    existing_rec.altura or altura_val,
                    existing_rec.letra or letra_val,
                    existing_rec.row_num,
                )
                stats["apt_skipped"] += 1
                # Usar los códigos exactos ya presentes en APT INFO para que VLOOKUP enlace correctamente
                hist_cod_promo = existing_rec.cod_promo or cod_promo
                hist_apt_code = (
                    existing_rec.apt_code
                    if (existing_rec.apt_code and existing_rec.apt_code != "-")
                    else apt_code
                )
                hist_cod_vivienda = (
                    existing_rec.cod_vivienda
                    if (existing_rec.cod_vivienda and existing_rec.cod_vivienda not in {".-", "."})
                    else f"{hist_cod_promo}.{hist_apt_code}"
                )
            else:
                new_rec = ExistingAptRecord(
                    row_num=apt_insert_row + len(apt_pending),
                    cod_promo=cod_promo,
                    promocion=promo_upper,
                    apt_code=apt_code,
                    cod_vivienda=cod_vivienda,
                    portal="" if portal_val is None else str(portal_val),
                    altura="" if altura_val is None else str(altura_val),
                    letra="" if letra_val is None else str(letra_val),
                )
                _register_apt_in_index(existing_apt_index, new_rec)
                apt_pending.append(
                    {
                        "json_name": json_file.name,
                        "cod_promo": cod_promo,
                        "apt_code": apt_code,
                        "cod_vivienda": cod_vivienda,
                        "portal": portal_val,
                        "altura": altura_val,
                        "letra": letra_val,
                        "hab": hab_val,
                        "garajes": garajes_val,
                        "sup_const_comunes": sup_const_comunes_val,
                        "sup_const": sup_const_val,
                        "sup_util": sup_util_val,
                        "sup_terr": sup_terr_val,
                        "precio_bruto": precio_bruto_val,
                        "duplex": duplex_val,
                    }
                )
                strings_needed.append(cod_promo)
                if isinstance(portal_val, str):
                    strings_needed.append(portal_val)
                if isinstance(altura_val, str):
                    strings_needed.append(altura_val)
                if isinstance(letra_val, str):
                    strings_needed.append(letra_val)
                hist_cod_promo = cod_promo
                hist_apt_code = apt_code
                hist_cod_vivienda = cod_vivienda

            # 2. Decidir inserción en HISTORIAL PRECIOS:
            #    - Si `skip_historial=True` (modo plano-solo sin precio) -> se omite siempre.
            #    - Si la vivienda es nueva (o sin historial previo) y tiene precio -> se añade.
            #    - Si la vivienda ya existía -> SOLO se añade si el precio ha cambiado.
            if skip_historial:
                stats["hist_skipped"] += 1
                continue

            precio_cmp = round(precio_bruto_val, 2) if precio_bruto_val is not None else None
            hist_viv_canon = _canon_cod_vivienda(hist_cod_vivienda)
            hist_exact_key = (fecha_serial, hist_viv_canon, precio_cmp)

            if precio_cmp is None:
                log.info(
                    "  HISTORIAL PRECIOS: %s sin precio en el anuncio (%s); omitido.",
                    hist_cod_vivienda,
                    json_file.name,
                )
                stats["hist_skipped"] += 1
            elif hist_exact_key in hist_exact_keys:
                log.info(
                    "  HISTORIAL PRECIOS: registro ya existente (%s, %s, %s €); omitido.",
                    effective_date.isoformat(),
                    hist_cod_vivienda,
                    precio_cmp,
                )
                stats["hist_skipped"] += 1
            else:
                prev_entries = hist_entries_by_viv.get(hist_viv_canon, [])
                prev_price = _latest_recorded_price_for_date(prev_entries, fecha_serial)

                if prev_price is not None and prev_price == precio_cmp:
                    log.info(
                        "  HISTORIAL PRECIOS: %s mantiene el mismo precio (%s €); sin cambios.",
                        hist_cod_vivienda,
                        precio_cmp,
                    )
                    stats["hist_skipped"] += 1
                else:
                    if prev_price is not None:
                        log.info(
                            "  HISTORIAL PRECIOS: cambio de precio detectado en %s (%s € -> %s €); se registra nueva entrada.",
                            hist_cod_vivienda,
                            prev_price,
                            precio_cmp,
                        )
                    hist_exact_keys.add(hist_exact_key)
                    hist_entries_by_viv.setdefault(hist_viv_canon, []).insert(
                        0, (fecha_serial, hist_insert_row + len(hist_pending), precio_cmp)
                    )
                    hist_pending.append(
                        {
                            "json_name": json_file.name,
                            "cod_promo": hist_cod_promo,
                            "apt_code": hist_apt_code,
                            "cod_vivienda": hist_cod_vivienda,
                            "precio_bruto": precio_bruto_val,
                        }
                    )
                    strings_needed.append(hist_cod_promo)
                    strings_needed.append(hist_apt_code)

        if not apt_pending and not hist_pending:
            log.info(
                "Estudio de mercado sin cambios (%s): APT INFO omitidas=%d | HISTORIAL PRECIOS omitidas=%d.",
                excel_path.name,
                stats["apt_skipped"],
                stats["hist_skipped"],
            )
            return stats

        # Reservar índices en sharedStrings de una sola vez
        new_ss_xml = ss_xml
        ss_alloc: dict[str, int] = {}
        if has_ss and strings_needed:
            new_ss_xml, allocated_indices = _append_shared_strings(ss_xml, strings_needed)
            for s_val, idx in zip(strings_needed, allocated_indices):
                ss_alloc[s_val] = idx

        # Construir filas XML para APT INFO
        apt_new_rows_xml: list[str] = []
        for offset, item in enumerate(apt_pending):
            r = apt_insert_row + offset
            f_c = _adapt_formula_row(
                apt_formulas.get(
                    "C",
                    "VLOOKUP(APARTAMENTOS_INFO[[#This Row],[CÓDIGO PROMOCIÓN]],PROMOCIONES[],3,FALSE)",
                ),
                apt_template_row,
                r,
            )
            f_d = _adapt_formula_row(
                apt_formulas.get(
                    "D",
                    "VLOOKUP(APARTAMENTOS_INFO[[#This Row],[CÓDIGO PROMOCIÓN]],PROMOCIONES[],5,FALSE)",
                ),
                apt_template_row,
                r,
            )
            f_e = _adapt_formula_row(
                apt_formulas.get("E", f'CONCATENATE(F{apt_template_row},"-",G{apt_template_row},H{apt_template_row})'),
                apt_template_row,
                r,
            )
            f_k = _adapt_formula_row(
                apt_formulas.get(
                    "K",
                    'CONCATENATE(APARTAMENTOS_INFO[[#This Row],[CÓDIGO PROMOCIÓN]],".",APARTAMENTOS_INFO[[#This Row],[APT]])',
                ),
                apt_template_row,
                r,
            )

            # SUP_CONST_COMUNES: si aparece el dato concreto en el JSON, escribirlo directamente;
            # en caso contrario, usar la fórmula SUP_ÚTIL_VIV * 1,38.
            if item["sup_const_comunes"] is not None:
                cell_l = _build_value_cell(
                    "L", r, item["sup_const_comunes"], apt_styles, ss_alloc, has_ss
                )
            else:
                f_l = "APARTAMENTOS_INFO[[#This Row],[SUP_ÚTIL_VIV]]*1.38"
                sup_const_comunes_cached = (
                    round(item["sup_util"] * 1.38, 4) if item["sup_util"] is not None else None
                )
                cell_l = _build_formula_cell("L", r, f_l, apt_styles, cached_value=sup_const_comunes_cached)

            cells = [
                _build_value_cell("B", r, item["cod_promo"], apt_styles, ss_alloc, has_ss),
                _build_formula_cell("C", r, f_c, apt_styles, cached_value=zona_upper),
                _build_formula_cell("D", r, f_d, apt_styles, cached_value=promo_upper),
                _build_formula_cell("E", r, f_e, apt_styles, cached_value=item["apt_code"]),
                _build_value_cell("F", r, item["portal"], apt_styles, ss_alloc, has_ss),
                _build_value_cell("G", r, item["altura"], apt_styles, ss_alloc, has_ss),
                _build_value_cell("H", r, item["letra"], apt_styles, ss_alloc, has_ss),
                _build_value_cell("I", r, item["hab"], apt_styles, ss_alloc, has_ss),
                _build_value_cell("J", r, item["garajes"], apt_styles, ss_alloc, has_ss),
                _build_formula_cell("K", r, f_k, apt_styles, cached_value=item["cod_vivienda"]),
                cell_l,
                _build_value_cell("M", r, item["sup_const"], apt_styles, ss_alloc, has_ss),
                _build_value_cell("N", r, item["sup_util"], apt_styles, ss_alloc, has_ss),
                _build_value_cell("O", r, item["sup_terr"], apt_styles, ss_alloc, has_ss),
            ]

            # Columnas de fórmulas P..W (se mantienen TODAS, incluido Q PRECIO BRUTO que lee de HISTORIAL PRECIOS)
            terr_est = _calc_precio_est_terr_jard(item["sup_terr"])
            cached_map: dict[str, Any] = {
                "P": terr_est,
                "Q": None if skip_historial else item["precio_bruto"],
            }
            for col in ("P", "Q", "R", "S", "T", "U", "V", "W"):
                if col in apt_formulas:
                    f_col = _adapt_formula_row(apt_formulas[col], apt_template_row, r)
                    cells.append(
                        _build_formula_cell(
                            col, r, f_col, apt_styles, cached_value=cached_map.get(col)
                        )
                    )
                else:
                    cells.append(_build_value_cell(col, r, None, apt_styles, ss_alloc, has_ss))

            cells.append(_build_value_cell("X", r, item["duplex"], apt_styles, ss_alloc, has_ss))
            apt_new_rows_xml.append(f'<row r="{r}">{"".join(cells)}</row>')
            log.info(
                "  APT INFO: fila %d preparada para %s (%s).",
                r,
                item["cod_vivienda"],
                item["json_name"],
            )

        # Construir filas XML para HISTORIAL PRECIOS
        hist_new_rows_xml: list[str] = []
        for offset, item in enumerate(hist_pending):
            r = hist_insert_row + offset
            f_c = _adapt_formula_row(
                hist_formulas.get("C", "YEAR(HISTORIAL_PRECIOS[[#This Row],[FECHA]])"),
                hist_template_row,
                r,
            )
            f_d = _adapt_formula_row(
                hist_formulas.get("D", "MONTH(HISTORIAL_PRECIOS[[#This Row],[FECHA]])"),
                hist_template_row,
                r,
            )
            f_e = _adapt_formula_row(
                hist_formulas.get("E", "DAY(HISTORIAL_PRECIOS[[#This Row],[FECHA]])"),
                hist_template_row,
                r,
            )
            f_f = _adapt_formula_row(
                hist_formulas.get(
                    "F",
                    "HISTORIAL_PRECIOS[[#This Row],[AÑO]]*10000+HISTORIAL_PRECIOS[[#This Row],[MES]]*100+HISTORIAL_PRECIOS[[#This Row],[DÍA]]",
                ),
                hist_template_row,
                r,
            )
            f_h = _adapt_formula_row(
                hist_formulas.get(
                    "H",
                    "VLOOKUP(HISTORIAL_PRECIOS[[#This Row],[CÓDIGO PROMOCIÓN]],PROMOCIONES[],3,FALSE)",
                ),
                hist_template_row,
                r,
            )
            f_i = _adapt_formula_row(
                hist_formulas.get("I", f"VLOOKUP(G{hist_template_row},PROMOCIONES[],5,FALSE)"),
                hist_template_row,
                r,
            )
            f_k = _adapt_formula_row(
                hist_formulas.get(
                    "K",
                    'CONCATENATE(HISTORIAL_PRECIOS[[#This Row],[CÓDIGO PROMOCIÓN]],".",HISTORIAL_PRECIOS[[#This Row],[APT]])',
                ),
                hist_template_row,
                r,
            )

            cells = [
                _build_value_cell("B", r, fecha_serial, hist_styles, ss_alloc, has_ss),
                _build_formula_cell("C", r, f_c, hist_styles, cached_value=effective_date.year),
                _build_formula_cell("D", r, f_d, hist_styles, cached_value=effective_date.month),
                _build_formula_cell("E", r, f_e, hist_styles, cached_value=effective_date.day),
                _build_formula_cell("F", r, f_f, hist_styles, cached_value=cod_fecha),
                _build_value_cell("G", r, item["cod_promo"], hist_styles, ss_alloc, has_ss),
                _build_formula_cell("H", r, f_h, hist_styles, cached_value=zona_upper),
                _build_formula_cell("I", r, f_i, hist_styles, cached_value=promo_upper),
                _build_value_cell("J", r, item["apt_code"], hist_styles, ss_alloc, has_ss),
                _build_formula_cell("K", r, f_k, hist_styles, cached_value=item["cod_vivienda"]),
                _build_value_cell("L", r, item["precio_bruto"], hist_styles, ss_alloc, has_ss),
            ]

            for col in ("M", "N", "O", "P", "Q", "R", "S", "T", "U"):
                if col in hist_formulas:
                    f_col = _adapt_formula_row(hist_formulas[col], hist_template_row, r)
                    cells.append(_build_formula_cell(col, r, f_col, hist_styles))
                else:
                    cells.append(_build_value_cell(col, r, None, hist_styles, ss_alloc, has_ss))

            hist_new_rows_xml.append(f'<row r="{r}">{"".join(cells)}</row>')
            log.info(
                "  HISTORIAL PRECIOS: fila %d preparada (%s | %s | %s €).",
                r,
                effective_date.isoformat(),
                item["cod_vivienda"],
                item["precio_bruto"],
            )

        # Aplicar inserciones y actualizar rangos de tablas
        new_apt_sheet_xml = _insert_rows_in_sheet_xml(apt_sheet_xml, apt_insert_row, apt_new_rows_xml)
        new_apt_table_xml = (
            _update_table_xml_ranges(
                apt_table_xml,
                apt_sc,
                apt_sr,
                apt_ec,
                apt_er,
                apt_er + len(apt_new_rows_xml),
                apt_totals,
            )
            if apt_new_rows_xml
            else apt_table_xml
        )

        new_hist_sheet_xml = _insert_rows_in_sheet_xml(hist_sheet_xml, hist_insert_row, hist_new_rows_xml)
        new_hist_table_xml = (
            _update_table_xml_ranges(
                hist_table_xml,
                hist_sc,
                hist_sr,
                hist_ec,
                hist_er,
                hist_er + len(hist_new_rows_xml),
                hist_totals,
            )
            if hist_new_rows_xml
            else hist_table_xml
        )

        new_wb_xml = _set_full_calc_on_load(wb_xml)

        # Escritura atómica del ZIP preservando el resto de ficheros byte a byte
        tmp_fd, tmp_name = tempfile.mkstemp(
            dir=str(excel_path.parent),
            prefix=f".{excel_path.stem}_",
            suffix=".tmp.xlsx",
        )
        os.close(tmp_fd)
        tmp_path = Path(tmp_name)

        replacements: dict[str, bytes] = {
            "xl/workbook.xml": new_wb_xml.encode("utf-8"),
        }
        if apt_new_rows_xml:
            replacements[apt_sheet_path] = new_apt_sheet_xml.encode("utf-8")
            replacements[apt_table_path] = new_apt_table_xml.encode("utf-8")
        if hist_new_rows_xml:
            replacements[hist_sheet_path] = new_hist_sheet_xml.encode("utf-8")
            replacements[hist_table_path] = new_hist_table_xml.encode("utf-8")
        if has_ss:
            replacements[ss_path] = new_ss_xml.encode("utf-8")

        try:
            with zipfile.ZipFile(tmp_path, "w") as zout:
                for info in zin.infolist():
                    data_bytes = replacements.get(info.filename)
                    if data_bytes is None:
                        data_bytes = zin.read(info.filename)
                    zout.writestr(info, data_bytes, compress_type=info.compress_type)
        except Exception:
            if tmp_path.exists():
                try:
                    tmp_path.unlink()
                except OSError:
                    pass
            raise

    # En Windows, reemplazar una vez cerrado el ZIP de lectura `zin`
    try:
        os.replace(tmp_path, excel_path)
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise

    stats["apt_added"] = len(apt_new_rows_xml)
    stats["hist_added"] = len(hist_new_rows_xml)
    log.info(
        "Estudio de mercado actualizado (%s): APT INFO +%d (existentes=%d) | HISTORIAL PRECIOS +%d (existentes=%d).",
        excel_path.name,
        stats["apt_added"],
        stats["apt_skipped"],
        stats["hist_added"],
        stats["hist_skipped"],
    )
    return stats
