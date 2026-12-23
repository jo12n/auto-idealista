"""
Interfaz gráfica de selección de Zonas y Promociones (Tkinter) y utilidades de
lectura/escritura segura sobre la hoja `PROMOCIONES` del Excel de estudio de mercado.

Características principales:
  - Lee las zonas y promociones desde `PLURIFAMILIARES - ESTUDIO DE MERCADO 2025.xlsx`.
  - Permite seleccionar con ratón una o varias zonas de `html_entrada/` y, dentro de
    ellas, una o varias promociones (mostrando cuántos archivos `.html`/`.htm` tiene cada una).
  - Incluye botón "+ Añadir promoción" que añade la nueva fila a la tabla estructurada
    `PROMOCIONES` del Excel (preservando intactos Dashboard, Slicers, fórmulas y validaciones)
    y crea su carpeta en `html_entrada/<ZONA>/<PROMOCIÓN>/`.
"""

from __future__ import annotations

import ctypes
import logging
import os
import queue
import re
import subprocess
import sys
import tempfile
import threading
import unicodedata
import webbrowser
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Optional
from xml.sax.saxutils import escape as xml_escape

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from openpyxl import load_workbook

from actualizador_git import apply_github_update, check_for_updates
from app_paths import (
    BASE_DIR,
    DEFAULT_ESTUDIO_EXCEL,
    ENV_FILE,
    GUIDE_PDF_PATH,
    LOGS_DIR,
    PLANO_IMAGE_EXTENSIONS,
    PLANO_SOLO_FOLDER_NAME,
    create_default_excel_copy,
    get_configured_excel_path,
    has_promociones_content,
    mask_api_key,
    move_promociones_contents,
    read_gemini_api_key,
    save_gemini_api_key,
    set_configured_excel_path,
    set_configured_input_dir,
    validate_estudio_excel,
    validate_input_dir_change,
)
from estructurar_vivienda_gemini import (
    GOOGLE_MODELS_DOCS_URL,
    get_current_model_name,
    update_model_name_in_code,
)

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

ZONAS_SHEET_NAME = "ZONAS"
PROMOCIONES_SHEET_NAME = "PROMOCIONES"


def clean_folder_name(raw_value: Any) -> str:
    if raw_value is None:
        return ""
    text = re.sub(r'[<>:"/\\|?*]+', "-", str(raw_value).strip())
    return text.rstrip(" .")


def _norm_key(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text.strip().upper())
    no_acc = "".join(ch for ch in nfkd if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", no_acc)


def list_html_files_in_dir(folder: Path) -> list[Path]:
    if not folder.is_dir():
        return []
    return sorted(
        [
            p
            for p in folder.iterdir()
            if p.is_file() and p.suffix.lower() in {".html", ".htm"}
        ],
        key=lambda p: p.name.lower(),
    )


def list_plano_solo_files_in_dir(promo_folder: Path) -> list[Path]:
    plano_dir = promo_folder / PLANO_SOLO_FOLDER_NAME
    if not plano_dir.is_dir():
        return []
    return sorted(
        [
            p
            for p in plano_dir.iterdir()
            if p.is_file() and p.suffix.lower() in PLANO_IMAGE_EXTENSIONS
        ],
        key=lambda p: p.name.lower(),
    )


@dataclass
class ZonaInfo:
    codigo: str
    nombre: str
    carpeta: Path


@dataclass
class PromocionInfo:
    codigo: str
    codigo_zona: str
    zona: str
    numero: str
    nombre: str
    carpeta: Path
    html_files: list[Path] = field(default_factory=list)
    plano_solo_files: list[Path] = field(default_factory=list)

    @property
    def key(self) -> tuple[str, str]:
        return (self.codigo_zona, _norm_key(self.nombre))

    @property
    def has_files(self) -> bool:
        return bool(self.html_files or self.plano_solo_files)


def _zona_sort_key(codigo: str) -> tuple[int, str]:
    """Ordena 01, 02, ..., 08 primero y deja 00 (OTROS) al final."""
    clean = codigo.strip()
    if clean.isdigit():
        num = int(clean)
        return (999 if num == 0 else num, clean)
    return (998, clean)


def _promo_num_sort_key(numero: str) -> tuple[int, str]:
    clean = numero.strip()
    if clean.isdigit():
        return (int(clean), clean)
    return (9999, clean)


def load_catalog_from_excel(
    excel_path: Path,
    input_dir: Path,
    logger: Optional[logging.Logger] = None,
) -> tuple[list[ZonaInfo], list[PromocionInfo]]:
    """
    Lee las hojas `ZONAS` y `PROMOCIONES` del Excel indicado y enlaza cada entrada
    con su carpeta correspondiente dentro de `input_dir`.
    """
    if not excel_path.is_file():
        raise FileNotFoundError(f"No se encontró el archivo Excel de promociones: {excel_path}")

    wb = load_workbook(excel_path, data_only=True, read_only=True)
    zonas_by_code: dict[str, ZonaInfo] = {}
    zonas_by_norm_name: dict[str, str] = {}
    promociones: list[PromocionInfo] = []

    try:
        # 1. Leer hoja ZONAS si existe
        if ZONAS_SHEET_NAME in wb.sheetnames:
            ws_z = wb[ZONAS_SHEET_NAME]
            z_code_col: Optional[int] = None
            z_name_col: Optional[int] = None
            z_hdr_row: Optional[int] = None

            for r_idx, row in enumerate(ws_z.iter_rows(values_only=True), start=1):
                if r_idx > 15:
                    break
                norm_cells = [_norm_key(str(c)) if c is not None else "" for c in row]
                if "ZONA" in norm_cells and "CODIGO ZONA" in norm_cells:
                    z_code_col = norm_cells.index("CODIGO ZONA")
                    z_name_col = norm_cells.index("ZONA")
                    z_hdr_row = r_idx
                    break

            if z_code_col is not None and z_name_col is not None and z_hdr_row is not None:
                for r_idx, row in enumerate(ws_z.iter_rows(values_only=True), start=1):
                    if r_idx <= z_hdr_row:
                        continue
                    raw_code = row[z_code_col] if len(row) > z_code_col else None
                    raw_name = row[z_name_col] if len(row) > z_name_col else None
                    if raw_code is None or raw_name is None:
                        continue
                    code_str = str(raw_code).strip()
                    if code_str.isdigit():
                        code_str = code_str.zfill(2)
                    name_str = str(raw_name).strip()
                    folder_name = clean_folder_name(name_str)
                    if not code_str or not folder_name or folder_name.startswith("#"):
                        continue
                    zonas_by_code[code_str] = ZonaInfo(
                        codigo=code_str,
                        nombre=name_str,
                        carpeta=input_dir / folder_name,
                    )
                    zonas_by_norm_name[_norm_key(name_str)] = code_str

        # 2. Leer hoja PROMOCIONES
        if PROMOCIONES_SHEET_NAME not in wb.sheetnames:
            raise ValueError(f"La hoja '{PROMOCIONES_SHEET_NAME}' no existe en {excel_path.name}.")

        ws_p = wb[PROMOCIONES_SHEET_NAME]
        col_cod_promo: Optional[int] = None
        col_cod_zona: Optional[int] = None
        col_zona: Optional[int] = None
        col_num_promo: Optional[int] = None
        col_promo: Optional[int] = None
        p_hdr_row: Optional[int] = None

        for r_idx, row in enumerate(ws_p.iter_rows(values_only=True), start=1):
            if r_idx > 15:
                break
            norm_cells = [_norm_key(str(c)) if c is not None else "" for c in row]
            if "ZONA" in norm_cells and "PROMOCION" in norm_cells:
                col_zona = norm_cells.index("ZONA")
                col_promo = norm_cells.index("PROMOCION")
                if "CODIGO PROMOCION" in norm_cells:
                    col_cod_promo = norm_cells.index("CODIGO PROMOCION")
                if "CODIGO ZONA" in norm_cells:
                    col_cod_zona = norm_cells.index("CODIGO ZONA")
                if "N° PROMOCION" in norm_cells:
                    col_num_promo = norm_cells.index("N° PROMOCION")
                elif "Nº PROMOCION" in norm_cells:
                    col_num_promo = norm_cells.index("Nº PROMOCION")
                else:
                    for i, c_txt in enumerate(norm_cells):
                        if "PROMOCION" in c_txt and i not in {col_cod_promo, col_promo}:
                            col_num_promo = i
                            break
                p_hdr_row = r_idx
                break

        if col_zona is None or col_promo is None or p_hdr_row is None:
            raise ValueError(
                f"No se encontraron las columnas ZONA y PROMOCIÓN en la hoja '{PROMOCIONES_SHEET_NAME}'."
            )

        for r_idx, row in enumerate(ws_p.iter_rows(values_only=True), start=1):
            if r_idx <= p_hdr_row:
                continue
            raw_zona = row[col_zona] if len(row) > col_zona else None
            raw_promo = row[col_promo] if len(row) > col_promo else None
            raw_cod_zona = (
                row[col_cod_zona] if col_cod_zona is not None and len(row) > col_cod_zona else None
            )
            raw_num = (
                row[col_num_promo] if col_num_promo is not None and len(row) > col_num_promo else None
            )
            raw_cod_promo = (
                row[col_cod_promo] if col_cod_promo is not None and len(row) > col_cod_promo else None
            )

            promo_name = str(raw_promo).strip() if raw_promo is not None else ""
            promo_folder_name = clean_folder_name(promo_name)
            if not promo_folder_name or promo_folder_name.startswith("#"):
                continue

            cod_zona = str(raw_cod_zona).strip() if raw_cod_zona is not None else ""
            if cod_zona.isdigit():
                cod_zona = cod_zona.zfill(2)

            zona_name = str(raw_zona).strip() if raw_zona is not None else ""
            if (not zona_name or zona_name.startswith("#")) and cod_zona in zonas_by_code:
                zona_name = zonas_by_code[cod_zona].nombre
            if not cod_zona and zona_name:
                cod_zona = zonas_by_norm_name.get(_norm_key(zona_name), "")

            zona_folder_name = clean_folder_name(zona_name)
            if not zona_folder_name or zona_folder_name.startswith("#"):
                continue

            if cod_zona and cod_zona not in zonas_by_code:
                zonas_by_code[cod_zona] = ZonaInfo(
                    codigo=cod_zona,
                    nombre=zona_name,
                    carpeta=input_dir / zona_folder_name,
                )

            num_str = str(raw_num).strip() if raw_num is not None else ""
            if num_str.isdigit():
                num_str = num_str.zfill(2)

            cod_promo = str(raw_cod_promo).strip() if raw_cod_promo is not None else ""
            if not cod_promo and cod_zona and num_str:
                cod_promo = f"{cod_zona}.{num_str}"

            promo_dir = input_dir / zona_folder_name / promo_folder_name
            html_files = list_html_files_in_dir(promo_dir)
            plano_solo_files = list_plano_solo_files_in_dir(promo_dir)

            promociones.append(
                PromocionInfo(
                    codigo=cod_promo,
                    codigo_zona=cod_zona,
                    zona=zona_name,
                    numero=num_str,
                    nombre=promo_name,
                    carpeta=promo_dir,
                    html_files=html_files,
                    plano_solo_files=plano_solo_files,
                )
            )
    finally:
        wb.close()

    zonas = sorted(zonas_by_code.values(), key=lambda z: _zona_sort_key(z.codigo))
    promociones.sort(
        key=lambda p: (
            _zona_sort_key(p.codigo_zona),
            _promo_num_sort_key(p.numero),
            p.nombre.upper(),
        )
    )
    if logger:
        logger.info(
            "Catálogo cargado desde %s: %d zona(s), %d promoción(es).",
            excel_path.name,
            len(zonas),
            len(promociones),
        )
    return zonas, promociones


def next_promocion_number(codigo_zona: str, promociones: list[PromocionInfo]) -> str:
    """Calcula el siguiente `Nº PROMOCIÓN` (dos dígitos, p. ej. '11') dentro de una zona."""
    max_num = 0
    for p in promociones:
        if p.codigo_zona == codigo_zona and p.numero.isdigit():
            max_num = max(max_num, int(p.numero))
    return f"{max_num + 1:02d}"


def _locate_promociones_xml_paths(zf: zipfile.ZipFile) -> tuple[str, Optional[str]]:
    """Devuelve `(sheet_xml_path, table_xml_path)` para la hoja `PROMOCIONES`."""
    ns = {"m": MAIN_NS}
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rid_to_target = {el.attrib["Id"]: el.attrib["Target"] for el in rels_root}

    sheet_path: Optional[str] = None
    for sh in wb_root.findall(".//m:sheet", ns):
        if sh.attrib.get("name") == PROMOCIONES_SHEET_NAME:
            rid = sh.attrib.get(f"{{{REL_NS}}}id", "")
            target = rid_to_target.get(rid, "")
            if target:
                sheet_path = "xl/" + target.lstrip("/")
            break

    if not sheet_path or sheet_path not in zf.namelist():
        raise ValueError(f"No se pudo localizar el XML de la hoja '{PROMOCIONES_SHEET_NAME}'.")

    table_path: Optional[str] = None
    sheet_rels = f"xl/worksheets/_rels/{Path(sheet_path).name}.rels"
    if sheet_rels in zf.namelist():
        srels_root = ET.fromstring(zf.read(sheet_rels))
        for rel in srels_root:
            if rel.attrib.get("Type", "").endswith("/table"):
                tgt = rel.attrib.get("Target", "")
                if tgt.startswith("../"):
                    candidate = "xl/" + tgt[3:]
                else:
                    candidate = "xl/worksheets/" + tgt.lstrip("/")
                if candidate in zf.namelist():
                    table_path = candidate
                    break

    return sheet_path, table_path


def _append_shared_strings(ss_xml: str, values: list[str]) -> tuple[str, list[int]]:
    """
    Obtiene índices en `xl/sharedStrings.xml` para cada texto en `values`,
    reutilizando entradas existentes o añadiendo nuevas sin alterar el resto del XML.
    """
    root = ET.fromstring(ss_xml.encode("utf-8"))
    ns = {"m": MAIN_NS}
    existing_map: dict[str, int] = {}
    all_si = root.findall("m:si", ns)

    for idx, si in enumerate(all_si):
        children = list(si)
        if len(children) == 1 and children[0].tag == f"{{{MAIN_NS}}}t":
            txt = children[0].text or ""
            existing_map.setdefault(txt, idx)

    next_idx = len(all_si)
    indices: list[int] = []
    added_fragments: list[str] = []
    total_uses_added = len(values)

    for val in values:
        if val in existing_map:
            indices.append(existing_map[val])
        else:
            idx = next_idx
            next_idx += 1
            existing_map[val] = idx
            indices.append(idx)
            escaped = xml_escape(val)
            preserve = ' xml:space="preserve"' if (val.startswith(" ") or val.endswith(" ")) else ""
            added_fragments.append(f"<si><t{preserve}>{escaped}</t></si>")

    new_ss_xml = ss_xml
    if added_fragments:
        close_pos = new_ss_xml.rfind("</sst>")
        if close_pos == -1:
            raise ValueError("Formato inesperado en xl/sharedStrings.xml (falta </sst>).")
        new_ss_xml = new_ss_xml[:close_pos] + "".join(added_fragments) + new_ss_xml[close_pos:]

    # Actualizar atributos count y uniqueCount en <sst ...>
    def _update_sst_tag(match: re.Match[str]) -> str:
        tag = match.group(0)
        m_cnt = re.search(r'\bcount="(\d+)"', tag)
        if m_cnt:
            new_cnt = int(m_cnt.group(1)) + total_uses_added
            tag = re.sub(r'\bcount="\d+"', f'count="{new_cnt}"', tag, count=1)
        m_uniq = re.search(r'\buniqueCount="(\d+)"', tag)
        if m_uniq:
            tag = re.sub(r'\buniqueCount="\d+"', f'uniqueCount="{next_idx}"', tag, count=1)
        return tag

    new_ss_xml = re.sub(r"<sst\b[^>]*>", _update_sst_tag, new_ss_xml, count=1)
    return new_ss_xml, indices


def _read_shared_strings_list(ss_xml: str) -> list[str]:
    if not ss_xml:
        return []
    root = ET.fromstring(ss_xml.encode("utf-8"))
    ns = {"m": MAIN_NS}
    out: list[str] = []
    for si in root.findall("m:si", ns):
        parts = [t.text or "" for t in si.findall(".//m:t", ns)]
        out.append("".join(parts))
    return out


def _read_cell_text(cell: ET.Element, shared_strings: list[str]) -> str:
    ns = {"m": MAIN_NS}
    ctype = cell.attrib.get("t", "")
    if ctype == "s":
        v_el = cell.find("m:v", ns)
        if v_el is not None and v_el.text and v_el.text.isdigit():
            idx = int(v_el.text)
            if 0 <= idx < len(shared_strings):
                return shared_strings[idx]
        return ""
    if ctype == "inlineStr":
        parts = [t.text or "" for t in cell.findall(".//m:t", ns)]
        return "".join(parts)
    v_el = cell.find("m:v", ns)
    return v_el.text if (v_el is not None and v_el.text) else ""


def _analyze_promociones_sheet_for_zone(
    sheet_xml: str,
    shared_strings: list[str],
    target_cod_zona: str,
) -> tuple[int, int, str, dict[str, str], dict[str, str]]:
    """
    Analiza la hoja `PROMOCIONES` para encontrar:
      - `last_row_num`: último número de fila de la tabla/hoja
      - `insert_row`: fila exacta donde insertar (justo detrás de la última fila de su zona)
      - `next_num_promo`: número de promoción siguiente al último de esa zona (2 dígitos)
      - `styles`: estilos `s` por columna ('B'..'F') tomados de la fila inmediatamente anterior
      - `formulas`: fórmulas `<f>` por columna ('B', 'D')
    """
    ns = {"m": MAIN_NS}
    root = ET.fromstring(sheet_xml.encode("utf-8"))
    rows = root.findall(".//m:sheetData/m:row", ns)
    if not rows:
        raise ValueError("La hoja PROMOCIONES no contiene filas de datos.")

    last_row_el = rows[-1]
    last_row_num = int(last_row_el.attrib["r"])

    norm_target = target_cod_zona.strip().zfill(2) if target_cod_zona.strip().isdigit() else target_cod_zona.strip().upper()
    last_zone_row: Optional[int] = None
    last_zone_el: Optional[ET.Element] = None
    last_zone_num = 0
    max_zone_num = 0

    for row_el in rows:
        r_num = int(row_el.attrib["r"])
        if r_num <= 2:
            continue
        row_cod_zona = ""
        row_num_promo = ""
        for cell in row_el.findall("m:c", ns):
            col = re.sub(r"\d+", "", cell.attrib.get("r", ""))
            if col == "C":
                raw_cz = _read_cell_text(cell, shared_strings).strip()
                row_cod_zona = raw_cz.zfill(2) if raw_cz.isdigit() else raw_cz.upper()
            elif col == "E":
                row_num_promo = _read_cell_text(cell, shared_strings).strip()
        if row_cod_zona == norm_target:
            last_zone_row = r_num
            last_zone_el = row_el
            if row_num_promo.isdigit():
                val_num = int(row_num_promo)
                last_zone_num = val_num
                max_zone_num = max(max_zone_num, val_num)

    if last_zone_row is not None and last_zone_el is not None:
        insert_row = last_zone_row + 1
        next_num = f"{max(last_zone_num, max_zone_num) + 1:02d}"
        template_el = last_zone_el
    else:
        insert_row = last_row_num + 1
        next_num = "01"
        template_el = last_row_el

    styles: dict[str, str] = {}
    formulas: dict[str, str] = {}
    for cell in template_el.findall("m:c", ns):
        col = re.sub(r"\d+", "", cell.attrib.get("r", ""))
        if "s" in cell.attrib:
            styles[col] = cell.attrib["s"]
        f_el = cell.find("m:f", ns)
        if f_el is not None and f_el.text:
            formulas[col] = f_el.text

    return last_row_num, insert_row, next_num, styles, formulas


def _shift_row_xml_down(row_chunk: str) -> str:
    """Incrementa en +1 el atributo `r` de `<row>` y de todas sus celdas `<c>`."""
    shifted = re.sub(
        r'^(<row\b[^>]*?\br=")(\d+)(")',
        lambda m: f"{m.group(1)}{int(m.group(2)) + 1}{m.group(3)}",
        row_chunk,
        count=1,
    )
    shifted = re.sub(
        r'(<c\b[^>]*?\br=")([A-Z]+)(\d+)(")',
        lambda m: f"{m.group(1)}{m.group(2)}{int(m.group(3)) + 1}{m.group(4)}",
        shifted,
    )
    return shifted


def _insert_row_in_sheet_xml(sheet_xml: str, insert_row: int, row_xml: str) -> str:
    """
    Inserta `row_xml` en la posición `insert_row` dentro de `<sheetData>`,
    desplazando en +1 todas las filas con `r >= insert_row`.
    """
    sd_match = re.search(r"(<sheetData\b[^>]*>)(.*?)(</sheetData>)", sheet_xml, flags=re.DOTALL)
    if not sd_match:
        raise ValueError("Formato inesperado en la hoja PROMOCIONES (falta <sheetData>).")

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
                out_parts.append(row_xml)
                inserted = True
            out_parts.append(_shift_row_xml_down(chunk))
        else:
            out_parts.append(chunk)
        pos = m.end()

    out_parts.append(sd_body[pos:])
    if not inserted:
        out_parts.append(row_xml)

    new_sd = sd_open + "".join(out_parts) + sd_close
    return sheet_xml[: sd_match.start()] + new_sd + sheet_xml[sd_match.end() :]


def add_promocion_to_excel(
    excel_path: Path,
    input_dir: Path,
    zona: ZonaInfo,
    nombre_promocion: str,
    existing_promociones: list[PromocionInfo],
    logger: Optional[logging.Logger] = None,
) -> PromocionInfo:
    """
    Añade una nueva promoción a la pestaña `PROMOCIONES` del Excel **al final de su zona**,
    desplazando las filas posteriores y asignando el `Nº PROMOCIÓN` siguiente al último de
    esa zona. Todo el texto añadido se guarda en MAYÚSCULAS.

    Modifica únicamente los XML afectados (`sheet`, `table`, `sharedStrings`) dentro del
    `.xlsx` para preservar intactos Dashboard, Slicers, validaciones y estilos.
    También crea la carpeta `html_entrada/<ZONA>/<PROMOCIÓN>/`.
    """
    clean_name = re.sub(r"\s+", " ", nombre_promocion.strip()).upper()
    zona_upper = re.sub(r"\s+", " ", zona.nombre.strip()).upper()
    cod_zona = zona.codigo.strip().zfill(2) if zona.codigo.strip().isdigit() else zona.codigo.strip().upper()
    folder_promo = clean_folder_name(clean_name)
    if not folder_promo:
        raise ValueError("El nombre de la promoción no puede estar vacío.")

    norm_new = _norm_key(clean_name)
    for existing in existing_promociones:
        if existing.codigo_zona == cod_zona and _norm_key(existing.nombre) == norm_new:
            raise ValueError(
                f"La promoción '{clean_name}' ya existe en la zona '{zona_upper}'."
            )

    # Comprobar antes de editar que el Excel no está bloqueado en modo exclusivo
    try:
        with open(excel_path, "r+b"):
            pass
    except PermissionError as exc:
        raise PermissionError(
            f"No se puede escribir en '{excel_path.name}' porque está abierto en otro programa.\n"
            "Ciérralo en Excel y vuelve a intentarlo."
        ) from exc

    with zipfile.ZipFile(excel_path, "r") as zin:
        sheet_path, table_path = _locate_promociones_xml_paths(zin)
        sheet_xml = zin.read(sheet_path).decode("utf-8")
        ss_path = "xl/sharedStrings.xml"
        has_shared_strings = ss_path in zin.namelist()
        ss_xml = zin.read(ss_path).decode("utf-8") if has_shared_strings else ""
        table_xml = zin.read(table_path).decode("utf-8") if table_path else ""

        shared_strings_list = _read_shared_strings_list(ss_xml) if has_shared_strings else []
        last_row, insert_row, num_promo, styles, formulas = _analyze_promociones_sheet_for_zone(
            sheet_xml=sheet_xml,
            shared_strings=shared_strings_list,
            target_cod_zona=cod_zona,
        )
        new_last_row = last_row + 1
        cod_promo = f"{cod_zona}.{num_promo}".upper()

        f_b = formulas.get(
            "B",
            'CONCATENATE(PROMOCIONES[[#This Row],[CÓDIGO ZONA]],".",PROMOCIONES[[#This Row],[Nº PROMOCIÓN]])',
        )
        f_d = formulas.get(
            "D",
            "VLOOKUP(PROMOCIONES[[#This Row],[CÓDIGO ZONA]],ZONAS[],2,FALSE)",
        )

        s_b = f' s="{styles["B"]}"' if "B" in styles else ""
        s_c = f' s="{styles["C"]}"' if "C" in styles else ""
        s_d = f' s="{styles["D"]}"' if "D" in styles else ""
        s_e = f' s="{styles["E"]}"' if "E" in styles else ""
        s_f = f' s="{styles["F"]}"' if "F" in styles else ""

        if has_shared_strings:
            new_ss_xml, (idx_cz, idx_np, idx_pr) = _append_shared_strings(
                ss_xml, [cod_zona, num_promo, clean_name]
            )
            cell_c = f'<c r="C{insert_row}"{s_c} t="s"><v>{idx_cz}</v></c>'
            cell_e = f'<c r="E{insert_row}"{s_e} t="s"><v>{idx_np}</v></c>'
            cell_f = f'<c r="F{insert_row}"{s_f} t="s"><v>{idx_pr}</v></c>'
        else:
            new_ss_xml = ""
            cell_c = f'<c r="C{insert_row}"{s_c} t="inlineStr"><is><t>{xml_escape(cod_zona)}</t></is></c>'
            cell_e = f'<c r="E{insert_row}"{s_e} t="inlineStr"><is><t>{xml_escape(num_promo)}</t></is></c>'
            cell_f = f'<c r="F{insert_row}"{s_f} t="inlineStr"><is><t>{xml_escape(clean_name)}</t></is></c>'

        row_xml = (
            f'<row r="{insert_row}">'
            f'<c r="B{insert_row}"{s_b} t="str"><f>{xml_escape(f_b)}</f><v>{xml_escape(cod_promo)}</v></c>'
            f"{cell_c}"
            f'<c r="D{insert_row}"{s_d} t="str"><f>{xml_escape(f_d)}</f><v>{xml_escape(zona_upper)}</v></c>'
            f"{cell_e}"
            f"{cell_f}"
            f"</row>"
        )

        new_sheet_xml = _insert_row_in_sheet_xml(sheet_xml, insert_row, row_xml)

        # Actualizar <dimension ref="..."/> si existe
        new_sheet_xml = re.sub(
            rf'(<dimension\s+ref="[A-Z]+\d+:[A-Z]+){last_row}("\s*/>)',
            rf"\g<1>{new_last_row}\g<2>",
            new_sheet_xml,
            count=1,
        )

        # Actualizar rango de la tabla PROMOCIONES y su autoFilter
        new_table_xml = table_xml
        if table_path and table_xml:
            new_table_xml = re.sub(
                rf'(ref="B2:F){last_row}(")',
                rf"\g<1>{new_last_row}\g<2>",
                new_table_xml,
            )

        # Escritura atómica del ZIP manteniendo el resto de archivos byte a byte
        tmp_fd, tmp_name = tempfile.mkstemp(
            dir=str(excel_path.parent),
            prefix=f".{excel_path.stem}_",
            suffix=".tmp.xlsx",
        )
        os.close(tmp_fd)
        tmp_path = Path(tmp_name)

        try:
            with zipfile.ZipFile(tmp_path, "w") as zout:
                for info in zin.infolist():
                    if info.filename == sheet_path:
                        data = new_sheet_xml.encode("utf-8")
                    elif table_path and info.filename == table_path:
                        data = new_table_xml.encode("utf-8")
                    elif has_shared_strings and info.filename == ss_path:
                        data = new_ss_xml.encode("utf-8")
                    else:
                        data = zin.read(info.filename)
                    zout.writestr(info, data, compress_type=info.compress_type)
        except Exception:
            if tmp_path.exists():
                try:
                    tmp_path.unlink()
                except OSError:
                    pass
            raise

    # En Windows, reemplazar una vez cerrado el handle de lectura `zin`
    try:
        os.replace(tmp_path, excel_path)
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise

    # Crear carpeta física en html_entrada/<ZONA>/<PROMOCIÓN>/ y su subcarpeta plano-solo/
    zona_dir = input_dir / clean_folder_name(zona_upper)
    promo_dir = zona_dir / folder_promo
    promo_dir.mkdir(parents=True, exist_ok=True)
    (promo_dir / PLANO_SOLO_FOLDER_NAME).mkdir(parents=True, exist_ok=True)

    new_promo = PromocionInfo(
        codigo=cod_promo,
        codigo_zona=cod_zona,
        zona=zona_upper,
        numero=num_promo,
        nombre=clean_name,
        carpeta=promo_dir,
        html_files=list_html_files_in_dir(promo_dir),
        plano_solo_files=list_plano_solo_files_in_dir(promo_dir),
    )
    if logger:
        logger.info(
            "Nueva promoción insertada en fila %d de %s (%s): %s | %s -> %s",
            insert_row,
            excel_path.name,
            PROMOCIONES_SHEET_NAME,
            cod_promo,
            zona_upper,
            clean_name,
        )
    return new_promo


# =============================================================================
# INTERFAZ GRÁFICA (TKINTER)
# =============================================================================

BG_APP = "#F3F5F8"
BG_CARD = "#FFFFFF"
BG_HEADER = "#1B365D"
BG_GROUP = "#EAF0F7"
BG_ROW_HOVER = "#F0F5FC"
BG_ROW_SEL = "#E3EEFF"
BORDER_COLOR = "#D6DCE5"
TEXT_PRIMARY = "#1A2433"
TEXT_MUTED = "#5E6C84"
ACCENT_BLUE = "#1F6FEB"
ACCENT_BLUE_HOVER = "#185BC4"
ACCENT_GREEN = "#1D7F4E"
ACCENT_GREEN_HOVER = "#16663E"
BADGE_OK_BG = "#E6F4EA"
BADGE_OK_FG = "#137333"
BADGE_EMPTY_BG = "#EEF1F5"
BADGE_EMPTY_FG = "#6B778C"


def _enable_windows_dpi_awareness() -> None:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _open_folder_in_explorer(folder: Path) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    if os.name == "nt":
        os.startfile(str(folder))  # type: ignore[attr-defined]
    else:
        subprocess.Popen(["xdg-open", str(folder)])


def _open_file_in_os(file_path: Path) -> None:
    target = file_path if file_path.is_file() else file_path.parent
    if target.is_dir():
        target.mkdir(parents=True, exist_ok=True)
    if os.name == "nt":
        os.startfile(str(target))  # type: ignore[attr-defined]
    else:
        subprocess.Popen(["xdg-open", str(target)])


class ScrollableFrame(tk.Frame):
    """Contenedor vertical con barra de desplazamiento y soporte de rueda del ratón."""

    def __init__(self, parent: tk.Widget, bg: str = BG_CARD, **kwargs: Any) -> None:
        super().__init__(parent, bg=bg, **kwargs)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        self.scrollbar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas, bg=bg)

        self._window_id = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")

        self.inner.bind("<Configure>", self._on_inner_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self.canvas.bind("<Enter>", self._bind_wheel)
        self.canvas.bind("<Leave>", self._unbind_wheel)

    def _on_inner_configure(self, _event: tk.Event[Any]) -> None:
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas_configure(self, event: tk.Event[Any]) -> None:
        self.canvas.itemconfigure(self._window_id, width=event.width)

    def _on_mousewheel(self, event: tk.Event[Any]) -> None:
        bbox = self.canvas.bbox("all")
        if not bbox:
            return
        content_h = bbox[3] - bbox[1]
        if content_h <= self.canvas.winfo_height():
            return
        delta = -1 * int(event.delta / 120) if event.delta else 0
        if delta:
            self.canvas.yview_scroll(delta, "units")

    def _bind_wheel(self, _event: tk.Event[Any]) -> None:
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)

    def _unbind_wheel(self, _event: tk.Event[Any]) -> None:
        self.canvas.unbind_all("<MouseWheel>")

    def scroll_to_top(self) -> None:
        self.canvas.yview_moveto(0.0)


class AddPromocionDialog(tk.Toplevel):
    """Diálogo modal para dar de alta una promoción en el Excel y crear su carpeta."""

    def __init__(
        self,
        parent: tk.Tk,
        zonas: list[ZonaInfo],
        promociones: list[PromocionInfo],
        input_dir: Path,
        default_zona_code: Optional[str],
        on_save: Callable[[ZonaInfo, str], PromocionInfo],
    ) -> None:
        super().__init__(parent)
        self.title("Añadir nueva promoción")
        self.configure(bg=BG_APP)
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.zonas = zonas
        self.promociones = promociones
        self.input_dir = input_dir
        self.on_save = on_save
        self.created_promo: Optional[PromocionInfo] = None

        self._zona_labels = [f"{z.codigo} · {z.nombre}" for z in zonas]
        self.zona_var = tk.StringVar()
        self.name_var = tk.StringVar()

        default_idx = 0
        if default_zona_code:
            for idx, z in enumerate(zonas):
                if z.codigo == default_zona_code:
                    default_idx = idx
                    break
        if self._zona_labels:
            self.zona_var.set(self._zona_labels[default_idx])

        self._build_ui()
        self._update_preview()

        self.zona_var.trace_add("write", lambda *_: self._update_preview())
        self.name_var.trace_add("write", lambda *_: self._update_preview())

        # Centrar respecto a la ventana principal
        self.update_idletasks()
        px = parent.winfo_rootx() + (parent.winfo_width() - self.winfo_width()) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{max(40, px)}+{max(40, py)}")
        self.name_entry.focus_set()

        self.bind("<Return>", lambda _e: self._handle_save())
        self.bind("<Escape>", lambda _e: self.destroy())

    def _selected_zona(self) -> ZonaInfo:
        label = self.zona_var.get()
        if label in self._zona_labels:
            return self.zonas[self._zona_labels.index(label)]
        return self.zonas[0]

    def _build_ui(self) -> None:
        container = tk.Frame(self, bg=BG_APP, padx=22, pady=18)
        container.pack(fill="both", expand=True)

        tk.Label(
            container,
            text="Nueva promoción",
            font=("Segoe UI", 13, "bold"),
            fg=TEXT_PRIMARY,
            bg=BG_APP,
        ).pack(anchor="w")

        tk.Label(
            container,
            text=f"Se añadirá a la hoja PROMOCIONES del Excel y se creará su carpeta en {self.input_dir.name}.",
            font=("Segoe UI", 9),
            fg=TEXT_MUTED,
            bg=BG_APP,
        ).pack(anchor="w", pady=(2, 14))

        tk.Label(
            container,
            text="Zona:",
            font=("Segoe UI", 9, "bold"),
            fg=TEXT_PRIMARY,
            bg=BG_APP,
        ).pack(anchor="w")

        zona_combo = ttk.Combobox(
            container,
            textvariable=self.zona_var,
            values=self._zona_labels,
            state="readonly",
            width=48,
            font=("Segoe UI", 10),
        )
        zona_combo.pack(fill="x", pady=(4, 12))

        tk.Label(
            container,
            text="Nombre de la promoción:",
            font=("Segoe UI", 9, "bold"),
            fg=TEXT_PRIMARY,
            bg=BG_APP,
        ).pack(anchor="w")

        self.name_entry = ttk.Entry(
            container,
            textvariable=self.name_var,
            width=50,
            font=("Segoe UI", 10),
        )
        self.name_entry.pack(fill="x", pady=(4, 12))

        # Caja de vista previa
        preview_card = tk.Frame(
            container,
            bg=BG_CARD,
            highlightbackground=BORDER_COLOR,
            highlightthickness=1,
            padx=12,
            pady=10,
        )
        preview_card.pack(fill="x", pady=(0, 16))

        self.preview_code_lbl = tk.Label(
            preview_card,
            text="",
            font=("Segoe UI", 9, "bold"),
            fg=ACCENT_BLUE,
            bg=BG_CARD,
            anchor="w",
        )
        self.preview_code_lbl.pack(fill="x")

        self.preview_path_lbl = tk.Label(
            preview_card,
            text="",
            font=("Segoe UI", 8),
            fg=TEXT_MUTED,
            bg=BG_CARD,
            anchor="w",
            wraplength=420,
            justify="left",
        )
        self.preview_path_lbl.pack(fill="x", pady=(3, 0))

        # Botones
        btn_bar = tk.Frame(container, bg=BG_APP)
        btn_bar.pack(fill="x")

        cancel_btn = tk.Button(
            btn_bar,
            text="Cancelar",
            font=("Segoe UI", 9),
            bg="#E4E8EE",
            fg=TEXT_PRIMARY,
            activebackground="#D5DCE6",
            relief="flat",
            padx=14,
            pady=7,
            cursor="hand2",
            command=self.destroy,
        )
        cancel_btn.pack(side="right", padx=(8, 0))

        self.save_btn = tk.Button(
            btn_bar,
            text="Guardar en Excel y crear carpeta",
            font=("Segoe UI", 9, "bold"),
            bg=ACCENT_GREEN,
            fg="white",
            activebackground=ACCENT_GREEN_HOVER,
            activeforeground="white",
            relief="flat",
            padx=16,
            pady=7,
            cursor="hand2",
            command=self._handle_save,
        )
        self.save_btn.pack(side="right")

    def _update_preview(self) -> None:
        zona = self._selected_zona()
        next_num = next_promocion_number(zona.codigo, self.promociones)
        code = f"{zona.codigo}.{next_num}"
        clean_name = re.sub(r"\s+", " ", self.name_var.get().strip()).upper()
        zona_upper = zona.nombre.strip().upper()
        folder_name = clean_folder_name(clean_name) or "<NOMBRE PROMOCIÓN>"
        self.preview_code_lbl.configure(
            text=f"Excel (al final de {zona_upper}):  {code}  ·  Nº {next_num}  ·  {clean_name or '...'}"
        )
        self.preview_path_lbl.configure(
            text=f"Carpeta: {self.input_dir.name}\\{clean_folder_name(zona_upper)}\\{folder_name}"
        )

    def _handle_save(self) -> None:
        raw_name = self.name_var.get().strip()
        if not raw_name:
            messagebox.showwarning(
                "Nombre obligatorio",
                "Escribe el nombre de la nueva promoción.",
                parent=self,
            )
            self.name_entry.focus_set()
            return

        zona = self._selected_zona()
        self.save_btn.configure(state="disabled", text="Guardando...")
        self.update_idletasks()
        try:
            self.created_promo = self.on_save(zona, raw_name)
        except Exception as exc:
            self.save_btn.configure(state="normal", text="Guardar en Excel y crear carpeta")
            messagebox.showerror("No se pudo añadir la promoción", str(exc), parent=self)
            return

        self.destroy()


class ConfigDialog(tk.Toplevel):
    """
    Diálogo modal unificado de Configuración:
      1. Archivo Excel de Estudio de Mercado (`Buscar Excel...` o `Crear copia por defecto`).
      2. Carpeta de promociones (Zonas y Promociones) en el equipo (`Cambiar carpeta...`).
      3. Clave API de Google Gemini (`GEMINI_API_KEY` en `.env`).
      4. Nombre del modelo de Google Gemini (con enlace a la página oficial de Google).
    """

    def __init__(
        self,
        parent: tk.Tk,
        current_excel_path: Path,
        current_input_dir: Path,
        env_file: Path = ENV_FILE,
        first_run: bool = False,
    ) -> None:
        super().__init__(parent)
        self.title("Configuración — Auto-Idealista")
        self.configure(bg=BG_APP)
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.env_file = env_file
        self.saved = False
        self.selected_excel_path: Path = current_excel_path
        self.current_input_dir: Path = current_input_dir
        self.selected_input_dir: Path = current_input_dir

        self.excel_var = tk.StringVar(
            value=str(current_excel_path) if current_excel_path.is_file() else ""
        )
        self.input_dir_var = tk.StringVar(value=str(current_input_dir))
        self.move_dir_var = tk.BooleanVar(value=True)
        self.key_var = tk.StringVar(value=read_gemini_api_key(env_file))
        self.show_var = tk.BooleanVar(value=False)
        self.model_var = tk.StringVar(value=get_current_model_name())

        container = tk.Frame(self, bg=BG_APP, padx=20, pady=14)
        container.pack(fill="both", expand=True)

        title_txt = (
            "Configuración inicial de Auto-Idealista"
            if first_run
            else "Configuración de Auto-Idealista"
        )
        tk.Label(
            container,
            text=title_txt,
            font=("Segoe UI", 12, "bold"),
            fg=TEXT_PRIMARY,
            bg=BG_APP,
        ).pack(anchor="w")

        tk.Label(
            container,
            text="Configura el archivo Excel, la carpeta de promociones, tu clave API y el modelo de Google Gemini.",
            font=("Segoe UI", 9),
            fg=TEXT_MUTED,
            bg=BG_APP,
        ).pack(anchor="w", pady=(2, 10))

        # --- SECCIÓN 1: EXCEL ---
        excel_card = tk.Frame(
            container,
            bg=BG_CARD,
            highlightbackground=BORDER_COLOR,
            highlightthickness=1,
            padx=12,
            pady=9,
        )
        excel_card.pack(fill="x", pady=(0, 9))

        tk.Label(
            excel_card,
            text="1. Archivo Excel de Estudio de Mercado (.xlsx)",
            font=("Segoe UI", 9, "bold"),
            fg=TEXT_PRIMARY,
            bg=BG_CARD,
        ).pack(anchor="w")

        tk.Label(
            excel_card,
            text="Selecciona tu Excel existente (con pestañas PROMOCIONES, APT INFO e HISTORIAL PRECIOS) o crea una copia.",
            font=("Segoe UI", 8),
            fg=TEXT_MUTED,
            bg=BG_CARD,
            justify="left",
        ).pack(anchor="w", pady=(1, 6))

        excel_row = tk.Frame(excel_card, bg=BG_CARD)
        excel_row.pack(fill="x")

        self.excel_entry = ttk.Entry(
            excel_row,
            textvariable=self.excel_var,
            width=54,
            font=("Segoe UI", 9),
        )
        self.excel_entry.pack(side="left", fill="x", expand=True)

        tk.Button(
            excel_row,
            text="Buscar Excel...",
            font=("Segoe UI", 9, "bold"),
            bg=ACCENT_BLUE,
            fg="white",
            activebackground=ACCENT_BLUE_HOVER,
            activeforeground="white",
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=self._browse_excel,
        ).pack(side="left", padx=(8, 0))

        excel_btns = tk.Frame(excel_card, bg=BG_CARD)
        excel_btns.pack(fill="x", pady=(6, 0))

        tk.Button(
            excel_btns,
            text="Crear copia por defecto aquí",
            font=("Segoe UI", 8, "bold"),
            bg="#E9EEF5",
            fg=TEXT_PRIMARY,
            activebackground="#DCE4F0",
            relief="flat",
            padx=10,
            pady=3,
            cursor="hand2",
            command=self._create_default_copy,
        ).pack(side="left")

        self.excel_status_lbl = tk.Label(
            excel_btns,
            text="",
            font=("Segoe UI", 8),
            fg=TEXT_MUTED,
            bg=BG_CARD,
        )
        self.excel_status_lbl.pack(side="left", padx=(10, 0))

        # --- SECCIÓN 2: CARPETA DE PROMOCIONES ---
        dir_card = tk.Frame(
            container,
            bg=BG_CARD,
            highlightbackground=BORDER_COLOR,
            highlightthickness=1,
            padx=12,
            pady=9,
        )
        dir_card.pack(fill="x", pady=(0, 9))

        tk.Label(
            dir_card,
            text="2. Carpeta de promociones en este equipo (Zonas y Promociones)",
            font=("Segoe UI", 9, "bold"),
            fg=TEXT_PRIMARY,
            bg=BG_CARD,
        ).pack(anchor="w")

        tk.Label(
            dir_card,
            text="Ubicación donde se guardan las carpetas de zonas, promociones y los archivos .html descargados.",
            font=("Segoe UI", 8),
            fg=TEXT_MUTED,
            bg=BG_CARD,
            justify="left",
        ).pack(anchor="w", pady=(1, 6))

        dir_row = tk.Frame(dir_card, bg=BG_CARD)
        dir_row.pack(fill="x")

        self.input_dir_entry = ttk.Entry(
            dir_row,
            textvariable=self.input_dir_var,
            width=54,
            font=("Segoe UI", 9),
        )
        self.input_dir_entry.pack(side="left", fill="x", expand=True)

        tk.Button(
            dir_row,
            text="Cambiar carpeta...",
            font=("Segoe UI", 9, "bold"),
            bg=ACCENT_BLUE,
            fg="white",
            activebackground=ACCENT_BLUE_HOVER,
            activeforeground="white",
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=self._browse_input_dir,
        ).pack(side="left", padx=(8, 0))

        dir_opts = tk.Frame(dir_card, bg=BG_CARD)
        dir_opts.pack(fill="x", pady=(5, 0))

        tk.Checkbutton(
            dir_opts,
            text="Mover las carpetas y HTML actuales a la nueva ubicación (si cambia la ruta)",
            variable=self.move_dir_var,
            bg=BG_CARD,
            activebackground=BG_CARD,
            font=("Segoe UI", 8),
            fg=TEXT_MUTED,
        ).pack(side="left")

        tk.Button(
            dir_opts,
            text="📂 Abrir",
            font=("Segoe UI", 8),
            bg="#E9EEF5",
            fg=TEXT_PRIMARY,
            activebackground="#DCE4F0",
            relief="flat",
            padx=8,
            pady=2,
            cursor="hand2",
            command=self._open_selected_input_dir,
        ).pack(side="right")

        # --- SECCIÓN 3: GEMINI API KEY ---
        key_card = tk.Frame(
            container,
            bg=BG_CARD,
            highlightbackground=BORDER_COLOR,
            highlightthickness=1,
            padx=12,
            pady=9,
        )
        key_card.pack(fill="x", pady=(0, 9))

        tk.Label(
            key_card,
            text="3. Clave API de Google Gemini (GEMINI_API_KEY)",
            font=("Segoe UI", 9, "bold"),
            fg=TEXT_PRIMARY,
            bg=BG_CARD,
        ).pack(anchor="w")

        key_link = tk.Label(
            key_card,
            text="Obtener clave en Google AI Studio (https://aistudio.google.com/apikey)",
            font=("Segoe UI", 8, "underline"),
            fg=ACCENT_BLUE,
            bg=BG_CARD,
            cursor="hand2",
        )
        key_link.pack(anchor="w", pady=(1, 4))
        key_link.bind("<Button-1>", lambda _e: webbrowser.open("https://aistudio.google.com/apikey"))

        self.entry = ttk.Entry(
            key_card,
            textvariable=self.key_var,
            width=58,
            font=("Consolas", 10),
            show="•",
        )
        self.entry.pack(fill="x", pady=(1, 2))

        tk.Checkbutton(
            key_card,
            text="Mostrar clave",
            variable=self.show_var,
            bg=BG_CARD,
            activebackground=BG_CARD,
            font=("Segoe UI", 8),
            fg=TEXT_MUTED,
            command=self._toggle_show,
        ).pack(anchor="w")

        # --- SECCIÓN 4: MODELO DE GOOGLE GEMINI ---
        model_card = tk.Frame(
            container,
            bg=BG_CARD,
            highlightbackground=BORDER_COLOR,
            highlightthickness=1,
            padx=12,
            pady=9,
        )
        model_card.pack(fill="x", pady=(0, 12))

        tk.Label(
            model_card,
            text="4. Modelo de Google Gemini (guardado en el código del programa)",
            font=("Segoe UI", 9, "bold"),
            fg=TEXT_PRIMARY,
            bg=BG_CARD,
        ).pack(anchor="w")

        model_link = tk.Label(
            model_card,
            text=f"Ver modelos oficiales disponibles: {GOOGLE_MODELS_DOCS_URL}",
            font=("Segoe UI", 8, "underline"),
            fg=ACCENT_BLUE,
            bg=BG_CARD,
            cursor="hand2",
        )
        model_link.pack(anchor="w", pady=(1, 4))
        model_link.bind("<Button-1>", lambda _e: webbrowser.open(GOOGLE_MODELS_DOCS_URL))

        self.model_entry = ttk.Entry(
            model_card,
            textvariable=self.model_var,
            width=45,
            font=("Consolas", 10),
        )
        self.model_entry.pack(fill="x")

        # --- BOTONES ---
        btn_bar = tk.Frame(container, bg=BG_APP)
        btn_bar.pack(fill="x")

        tk.Button(
            btn_bar,
            text="Cancelar",
            font=("Segoe UI", 9),
            bg="#E4E8EE",
            fg=TEXT_PRIMARY,
            activebackground="#D5DCE6",
            relief="flat",
            padx=14,
            pady=7,
            cursor="hand2",
            command=self.destroy,
        ).pack(side="right", padx=(8, 0))

        tk.Button(
            btn_bar,
            text="Guardar configuración",
            font=("Segoe UI", 9, "bold"),
            bg=ACCENT_GREEN,
            fg="white",
            activebackground=ACCENT_GREEN_HOVER,
            activeforeground="white",
            relief="flat",
            padx=16,
            pady=7,
            cursor="hand2",
            command=self._handle_save,
        ).pack(side="right")

        self._refresh_excel_status()
        self.update_idletasks()
        px = parent.winfo_rootx() + (parent.winfo_width() - self.winfo_width()) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{max(20, px)}+{max(20, py)}")

        self.bind("<Escape>", lambda _e: self.destroy())

    def _toggle_show(self) -> None:
        self.entry.configure(show="" if self.show_var.get() else "•")

    def _browse_input_dir(self) -> None:
        cur_raw = self.input_dir_var.get().strip()
        init_dir = cur_raw if (cur_raw and Path(cur_raw).is_dir()) else str(Path.home())
        chosen = filedialog.askdirectory(
            parent=self,
            title="Seleccionar carpeta para las promociones",
            initialdir=init_dir,
        )
        if chosen:
            self.input_dir_var.set(str(Path(chosen)))

    def _open_selected_input_dir(self) -> None:
        raw = self.input_dir_var.get().strip()
        target = Path(raw) if raw else self.current_input_dir
        try:
            _open_folder_in_explorer(target)
        except Exception as exc:
            messagebox.showerror("Error abriendo carpeta", str(exc), parent=self)

    def _refresh_excel_status(self) -> None:
        raw = self.excel_var.get().strip()
        if not raw:
            self.excel_status_lbl.configure(
                text="Si lo dejas vacío, se creará una copia automáticamente al guardar.",
                fg=TEXT_MUTED,
            )
            return
        ok, err = validate_estudio_excel(Path(raw))
        if ok:
            self.excel_status_lbl.configure(text="✓ Excel válido", fg=BADGE_OK_FG)
        else:
            self.excel_status_lbl.configure(text=f"⚠ {err}", fg="#B45309")

    def _browse_excel(self) -> None:
        chosen = filedialog.askopenfilename(
            parent=self,
            title="Seleccionar Excel de Estudio de Mercado (.xlsx)",
            filetypes=[("Archivos de Excel", "*.xlsx"), ("Todos los archivos", "*.*")],
        )
        if not chosen:
            return
        ok, err = validate_estudio_excel(Path(chosen))
        if not ok:
            messagebox.showerror(
                "Excel no válido",
                f"El archivo seleccionado no parece ser un Excel de Estudio de Mercado válido:\n\n{err}",
                parent=self,
            )
            return
        self.excel_var.set(chosen)
        self._refresh_excel_status()

    def _create_default_copy(self) -> None:
        try:
            copied = create_default_excel_copy(DEFAULT_ESTUDIO_EXCEL)
        except Exception as exc:
            messagebox.showerror("Error creando copia del Excel", str(exc), parent=self)
            return
        self.excel_var.set(str(copied))
        self._refresh_excel_status()
        messagebox.showinfo(
            "Copia creada",
            f"Se ha creado y seleccionado una copia del Excel base en:\n\n{copied}",
            parent=self,
        )

    def _handle_save(self) -> None:
        # 1. Resolver Excel (buscar/validar o crear copia por defecto si está vacío)
        raw_excel = self.excel_var.get().strip()
        if not raw_excel:
            try:
                chosen_excel = create_default_excel_copy(DEFAULT_ESTUDIO_EXCEL)
            except Exception as exc:
                messagebox.showerror(
                    "Falta archivo Excel",
                    f"No has seleccionado ningún Excel y no se pudo crear una copia automática:\n\n{exc}",
                    parent=self,
                )
                return
        else:
            chosen_excel = Path(raw_excel)
            ok, err = validate_estudio_excel(chosen_excel)
            if not ok:
                messagebox.showerror("Excel no válido", err, parent=self)
                return
            set_configured_excel_path(chosen_excel)

        # 2. Resolver carpeta de promociones (mover si procede y guardar en config.json)
        raw_dir = self.input_dir_var.get().strip()
        chosen_dir = Path(raw_dir) if raw_dir else self.current_input_dir
        want_move = bool(self.move_dir_var.get())
        ok_dir, err_dir = validate_input_dir_change(
            chosen_dir,
            old_dir=self.current_input_dir,
            move_contents=want_move,
        )
        if not ok_dir:
            messagebox.showerror("Carpeta de promociones no válida", err_dir, parent=self)
            return

        old_res = self.current_input_dir.resolve()
        new_res = chosen_dir.resolve()
        if new_res != old_res:
            try:
                if want_move and has_promociones_content(old_res):
                    move_promociones_contents(old_res, new_res)
                new_res = set_configured_input_dir(new_res)
            except Exception as exc:
                messagebox.showerror(
                    "Error cambiando carpeta de promociones",
                    f"No se pudo cambiar la ubicación de las carpetas de promociones:\n\n{exc}",
                    parent=self,
                )
                return

        # 3. Guardar GEMINI_API_KEY si se proporcionó
        api_key = self.key_var.get().strip()
        if api_key:
            try:
                save_gemini_api_key(api_key, self.env_file)
            except Exception as exc:
                messagebox.showerror("Error guardando .env", str(exc), parent=self)
                return

        # 4. Actualizar modelo de Google en el código si cambió
        new_model = self.model_var.get().strip()
        if not new_model:
            messagebox.showwarning(
                "Modelo obligatorio",
                "Escribe el nombre del modelo de Google Gemini.",
                parent=self,
            )
            self.model_entry.focus_set()
            return
        if new_model != get_current_model_name():
            try:
                update_model_name_in_code(new_model)
            except Exception as exc:
                messagebox.showerror("Error actualizando modelo en el código", str(exc), parent=self)
                return

        self.selected_excel_path = chosen_excel
        self.selected_input_dir = new_res
        self.saved = True
        self.destroy()


class ModelNotFoundDialog(tk.Toplevel):
    """
    Pantalla de alerta que aparece cuando falla el modelo de Google Gemini porque ya no
    existe o dejó de estar disponible. Incluye un enlace directo a la página oficial de
    modelos de Google y permite escribir el nuevo nombre para cambiarlo en el código.
    """

    def __init__(
        self,
        parent: tk.Misc,
        failed_model: str,
        error_detail: str = "",
    ) -> None:
        super().__init__(parent)
        self.title("Modelo de Google Gemini no disponible")
        self.configure(bg=BG_APP)
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.new_model: Optional[str] = None
        self.model_var = tk.StringVar(value="")

        container = tk.Frame(self, bg=BG_APP, padx=24, pady=20)
        container.pack(fill="both", expand=True)

        tk.Label(
            container,
            text="⚠  El modelo de Google ya no existe o no está disponible",
            font=("Segoe UI", 12, "bold"),
            fg="#991B1B",
            bg=BG_APP,
            anchor="w",
        ).pack(fill="x")

        tk.Label(
            container,
            text=(
                f"Se produjo un fallo al consultar el modelo '{failed_model}' en Google AI Studio.\n"
                "Es posible que Google haya retirado o cambiado el nombre de este modelo."
            ),
            font=("Segoe UI", 9),
            fg=TEXT_PRIMARY,
            bg=BG_APP,
            justify="left",
            wraplength=500,
        ).pack(anchor="w", pady=(8, 10))

        if error_detail:
            short_err = error_detail.strip().replace("\n", " ")
            if len(short_err) > 260:
                short_err = short_err[:257] + "..."
            err_box = tk.Frame(
                container,
                bg="#FEF2F2",
                highlightbackground="#FECACA",
                highlightthickness=1,
                padx=10,
                pady=8,
            )
            err_box.pack(fill="x", pady=(0, 12))
            tk.Label(
                err_box,
                text=short_err,
                font=("Consolas", 8),
                fg="#7F1D1D",
                bg="#FEF2F2",
                justify="left",
                wraplength=480,
                anchor="w",
            ).pack(fill="x")

        # Caja con enlace oficial de Google
        link_card = tk.Frame(
            container,
            bg=BG_CARD,
            highlightbackground=BORDER_COLOR,
            highlightthickness=1,
            padx=12,
            pady=10,
        )
        link_card.pack(fill="x", pady=(0, 14))

        tk.Label(
            link_card,
            text="1. Consulta el nombre vigente de los modelos en la página oficial de Google:",
            font=("Segoe UI", 9, "bold"),
            fg=TEXT_PRIMARY,
            bg=BG_CARD,
            anchor="w",
        ).pack(fill="x")

        link_lbl = tk.Label(
            link_card,
            text=f"🔗  {GOOGLE_MODELS_DOCS_URL}",
            font=("Segoe UI", 9, "underline"),
            fg=ACCENT_BLUE,
            bg=BG_CARD,
            cursor="hand2",
            anchor="w",
        )
        link_lbl.pack(fill="x", pady=(4, 0))
        link_lbl.bind("<Button-1>", lambda _e: webbrowser.open(GOOGLE_MODELS_DOCS_URL))

        tk.Label(
            container,
            text="2. Escribe el nuevo nombre del modelo (se actualizará directamente en el código del programa):",
            font=("Segoe UI", 9, "bold"),
            fg=TEXT_PRIMARY,
            bg=BG_APP,
            anchor="w",
        ).pack(fill="x")

        self.entry = ttk.Entry(
            container,
            textvariable=self.model_var,
            width=54,
            font=("Consolas", 10),
        )
        self.entry.pack(fill="x", pady=(6, 4))

        tk.Label(
            container,
            text="Ejemplos habituales: gemini-2.5-flash, gemini-2.5-pro, gemini-3-flash-preview",
            font=("Segoe UI", 8),
            fg=TEXT_MUTED,
            bg=BG_APP,
            anchor="w",
        ).pack(fill="x", pady=(0, 16))

        btn_bar = tk.Frame(container, bg=BG_APP)
        btn_bar.pack(fill="x")

        tk.Button(
            btn_bar,
            text="Cancelar",
            font=("Segoe UI", 9),
            bg="#E4E8EE",
            fg=TEXT_PRIMARY,
            activebackground="#D5DCE6",
            relief="flat",
            padx=14,
            pady=7,
            cursor="hand2",
            command=self.destroy,
        ).pack(side="right", padx=(8, 0))

        tk.Button(
            btn_bar,
            text="Cambiar modelo y reintentar",
            font=("Segoe UI", 9, "bold"),
            bg=ACCENT_GREEN,
            fg="white",
            activebackground=ACCENT_GREEN_HOVER,
            activeforeground="white",
            relief="flat",
            padx=16,
            pady=7,
            cursor="hand2",
            command=self._handle_save,
        ).pack(side="right")

        self.update_idletasks()
        try:
            px = parent.winfo_rootx() + (parent.winfo_width() - self.winfo_width()) // 2
            py = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_height()) // 2
            self.geometry(f"+{max(40, px)}+{max(40, py)}")
        except Exception:
            pass
        self.entry.focus_set()

        self.bind("<Return>", lambda _e: self._handle_save())
        self.bind("<Escape>", lambda _e: self.destroy())

    def _handle_save(self) -> None:
        val = self.model_var.get().strip()
        if not val:
            messagebox.showwarning(
                "Nombre obligatorio",
                "Introduce el nuevo nombre del modelo de Google antes de continuar.",
                parent=self,
            )
            self.entry.focus_set()
            return
        self.new_model = val
        self.destroy()


def prompt_model_not_found_standalone(failed_model: str, error_detail: str = "") -> Optional[str]:
    """Abre `ModelNotFoundDialog` en una ventana independiente (útil para ejecuciones CLI `--file`)."""
    _enable_windows_dpi_awareness()
    root = tk.Tk()
    root.withdraw()
    dlg = ModelNotFoundDialog(root, failed_model=failed_model, error_detail=error_detail)
    root.wait_window(dlg)
    result = dlg.new_model
    root.destroy()
    return result


class PromocionesSelectorApp:
    """Ventana principal de bienvenida para elegir zonas y promociones con el ratón."""

    def __init__(
        self,
        input_dir: Path,
        excel_path: Path,
        logger: Optional[logging.Logger] = None,
        on_excel_changed: Optional[Callable[[Path], None]] = None,
        on_folders_sync: Optional[Callable[[Path, Path], None]] = None,
    ) -> None:
        self.input_dir = input_dir
        self.excel_path = excel_path
        self.logger = logger
        self.on_excel_changed = on_excel_changed
        self.on_folders_sync = on_folders_sync

        self.zonas: list[ZonaInfo] = []
        self.promociones: list[PromocionInfo] = []
        self.selected_zonas: set[str] = set()
        self.selected_promos: set[tuple[str, str]] = set()
        self.confirmed_result: Optional[list[PromocionInfo]] = None

        self._zona_vars: dict[str, tk.BooleanVar] = {}
        self._promo_vars: dict[tuple[str, str], tk.BooleanVar] = {}
        self._promo_row_widgets: dict[tuple[str, str], tuple[tk.Frame, tk.Checkbutton, tk.Label, tk.Button]] = {}
        self._group_toggle_btns: dict[str, tuple[tk.Button, list[PromocionInfo]]] = {}

        _enable_windows_dpi_awareness()
        self.root = tk.Tk()
        self.root.title("Auto-Idealista — Selector de Zonas y Promociones")
        self.root.configure(bg=BG_APP)
        self.root.minsize(860, 560)

        style = ttk.Style(self.root)
        if "clam" in style.theme_names():
            style.theme_use("clam")

        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *_: self._render_promociones())

        self._build_layout()

        # Si el Excel configurado no existe aún, intentar crear copia o pedirlo en configuración
        needs_initial_config = not read_gemini_api_key(ENV_FILE) or not self.excel_path.is_file()
        if self.excel_path.is_file():
            self._reload_catalog(auto_select_zones_with_html=True)
        else:
            self._render_zonas()
            self._render_promociones()
            self._update_summary()
        self._refresh_config_button()

        # Centrar ventana
        width, height = 1060, 680
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = max(20, (sw - width) // 2)
        y = max(20, (sh - height) // 2)
        self.root.geometry(f"{width}x{height}+{x}+{y}")

        self.root.protocol("WM_DELETE_WINDOW", self._on_cancel)

        if needs_initial_config:
            self.root.after(200, lambda: self._on_configure(first_run=True))

    def _build_layout(self) -> None:
        # 1. Cabecera superior
        header = tk.Frame(self.root, bg=BG_HEADER, padx=20, pady=14)
        header.pack(fill="x")

        header_left = tk.Frame(header, bg=BG_HEADER)
        header_left.pack(side="left", fill="x", expand=True)

        tk.Label(
            header_left,
            text="Auto-Idealista · Selector de Zonas y Promociones",
            font=("Segoe UI", 14, "bold"),
            fg="white",
            bg=BG_HEADER,
            anchor="w",
        ).pack(fill="x")

        self.subtitle_lbl = tk.Label(
            header_left,
            text="Marca una o varias zonas de html_entrada y selecciona las promociones cuyos HTML quieres procesar.",
            font=("Segoe UI", 9),
            fg="#CBD5E1",
            bg=BG_HEADER,
            anchor="w",
        )
        self.subtitle_lbl.pack(fill="x", pady=(2, 0))

        header_right = tk.Frame(header, bg=BG_HEADER)
        header_right.pack(side="right")

        tk.Button(
            header_right,
            text="📖 Guía (PDF)",
            font=("Segoe UI", 9, "bold"),
            bg="#475569",
            fg="white",
            activebackground="#64748B",
            activeforeground="white",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2",
            command=self._on_open_guide,
        ).pack(side="left", padx=(0, 8))

        self.update_app_btn = tk.Button(
            header_right,
            text="⬇ Actualizar app",
            font=("Segoe UI", 9, "bold"),
            bg="#3B5998",
            fg="white",
            activebackground="#4A6BB3",
            activeforeground="white",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2",
            command=self._on_check_app_update,
        )
        self.update_app_btn.pack(side="left", padx=(0, 8))

        self.config_btn = tk.Button(
            header_right,
            text="⚙ Configuración",
            font=("Segoe UI", 9, "bold"),
            bg="#2B4C7E",
            fg="white",
            activebackground="#375F9C",
            activeforeground="white",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2",
            command=lambda: self._on_configure(first_run=False),
        )
        self.config_btn.pack(side="left", padx=(0, 8))

        tk.Button(
            header_right,
            text="↻ Actualizar",
            font=("Segoe UI", 9, "bold"),
            bg="#2B4C7E",
            fg="white",
            activebackground="#375F9C",
            activeforeground="white",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2",
            command=self._on_refresh,
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            header_right,
            text="+ Añadir promoción",
            font=("Segoe UI", 9, "bold"),
            bg=ACCENT_GREEN,
            fg="white",
            activebackground=ACCENT_GREEN_HOVER,
            activeforeground="white",
            relief="flat",
            padx=14,
            pady=6,
            cursor="hand2",
            command=self._on_add_promocion,
        ).pack(side="left")

        # 2. Cuerpo en 2 columnas
        body = tk.Frame(self.root, bg=BG_APP, padx=16, pady=14)
        body.pack(fill="both", expand=True)
        body.grid_columnconfigure(0, weight=4, uniform="cols")
        body.grid_columnconfigure(1, weight=6, uniform="cols")
        body.grid_rowconfigure(0, weight=1)

        # --- Panel izquierdo: ZONAS ---
        left_card = tk.Frame(
            body,
            bg=BG_CARD,
            highlightbackground=BORDER_COLOR,
            highlightthickness=1,
        )
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        left_top = tk.Frame(left_card, bg="#F8FAFC", padx=12, pady=10)
        left_top.pack(fill="x")

        self.zonas_title_lbl = tk.Label(
            left_top,
            text=f"1. ZONAS ({self.input_dir.name})",
            font=("Segoe UI", 10, "bold"),
            fg=TEXT_PRIMARY,
            bg="#F8FAFC",
        )
        self.zonas_title_lbl.pack(side="left")

        tk.Button(
            left_top,
            text="Ninguna",
            font=("Segoe UI", 8),
            bg="#E9EEF5",
            fg=TEXT_PRIMARY,
            activebackground="#DCE4F0",
            relief="flat",
            padx=8,
            pady=3,
            cursor="hand2",
            command=self._unselect_all_zonas,
        ).pack(side="right")

        tk.Button(
            left_top,
            text="Todas",
            font=("Segoe UI", 8),
            bg="#E9EEF5",
            fg=TEXT_PRIMARY,
            activebackground="#DCE4F0",
            relief="flat",
            padx=8,
            pady=3,
            cursor="hand2",
            command=self._select_all_zonas,
        ).pack(side="right", padx=(0, 6))

        # Barra de ubicación de la carpeta de promociones (abrir o cambiar en 1 clic)
        folder_bar = tk.Frame(left_card, bg="#F1F5F9", padx=12, pady=6)
        folder_bar.pack(fill="x")

        self.input_dir_lbl = tk.Label(
            folder_bar,
            text="",
            font=("Segoe UI", 8),
            fg=TEXT_MUTED,
            bg="#F1F5F9",
            anchor="w",
        )
        self.input_dir_lbl.pack(side="left", fill="x", expand=True, padx=(0, 6))

        tk.Button(
            folder_bar,
            text="Cambiar ubicación...",
            font=("Segoe UI", 8, "bold"),
            bg="#DCE6F5",
            fg=BG_HEADER,
            activebackground="#C9DAF2",
            relief="flat",
            padx=8,
            pady=2,
            cursor="hand2",
            command=self._on_change_input_dir,
        ).pack(side="right")

        tk.Button(
            folder_bar,
            text="📂 Abrir",
            font=("Segoe UI", 8),
            bg="#E9EEF5",
            fg=TEXT_PRIMARY,
            activebackground="#DCE4F0",
            relief="flat",
            padx=7,
            pady=2,
            cursor="hand2",
            command=lambda: _open_folder_in_explorer(self.input_dir),
        ).pack(side="right", padx=(0, 6))

        self._refresh_input_dir_labels()

        tk.Frame(left_card, bg=BORDER_COLOR, height=1).pack(fill="x")

        self.zonas_scroll = ScrollableFrame(left_card, bg=BG_CARD)
        self.zonas_scroll.pack(fill="both", expand=True, padx=2, pady=2)

        # --- Panel derecho: PROMOCIONES ---
        right_card = tk.Frame(
            body,
            bg=BG_CARD,
            highlightbackground=BORDER_COLOR,
            highlightthickness=1,
        )
        right_card.grid(row=0, column=1, sticky="nsew")

        right_top = tk.Frame(right_card, bg="#F8FAFC", padx=12, pady=10)
        right_top.pack(fill="x")

        tk.Label(
            right_top,
            text="2. PROMOCIONES",
            font=("Segoe UI", 10, "bold"),
            fg=TEXT_PRIMARY,
            bg="#F8FAFC",
        ).pack(side="left")

        tk.Button(
            right_top,
            text="Ninguna",
            font=("Segoe UI", 8),
            bg="#E9EEF5",
            fg=TEXT_PRIMARY,
            activebackground="#DCE4F0",
            relief="flat",
            padx=8,
            pady=3,
            cursor="hand2",
            command=self._unselect_visible_promos,
        ).pack(side="right")

        tk.Button(
            right_top,
            text="Solo con archivos",
            font=("Segoe UI", 8, "bold"),
            bg=BADGE_OK_BG,
            fg=BADGE_OK_FG,
            activebackground="#D2EBD9",
            relief="flat",
            padx=8,
            pady=3,
            cursor="hand2",
            command=self._select_visible_with_html,
        ).pack(side="right", padx=(0, 6))

        tk.Button(
            right_top,
            text="Todas visibles",
            font=("Segoe UI", 8),
            bg="#E9EEF5",
            fg=TEXT_PRIMARY,
            activebackground="#DCE4F0",
            relief="flat",
            padx=8,
            pady=3,
            cursor="hand2",
            command=self._select_all_visible_promos,
        ).pack(side="right", padx=(0, 6))

        # Barra de búsqueda
        search_bar = tk.Frame(right_card, bg=BG_CARD, padx=12, pady=8)
        search_bar.pack(fill="x")

        tk.Label(
            search_bar,
            text="Filtrar:",
            font=("Segoe UI", 9),
            fg=TEXT_MUTED,
            bg=BG_CARD,
        ).pack(side="left", padx=(0, 6))

        search_entry = ttk.Entry(search_bar, textvariable=self.search_var, font=("Segoe UI", 9))
        search_entry.pack(side="left", fill="x", expand=True)

        tk.Button(
            search_bar,
            text="✕",
            font=("Segoe UI", 8),
            bg="#EEF1F5",
            fg=TEXT_MUTED,
            relief="flat",
            padx=6,
            pady=2,
            cursor="hand2",
            command=lambda: self.search_var.set(""),
        ).pack(side="left", padx=(6, 0))

        tk.Frame(right_card, bg=BORDER_COLOR, height=1).pack(fill="x")

        self.promos_scroll = ScrollableFrame(right_card, bg=BG_CARD)
        self.promos_scroll.pack(fill="both", expand=True, padx=2, pady=2)

        # 3. Barra inferior (resumen + botones)
        footer = tk.Frame(
            self.root,
            bg=BG_CARD,
            highlightbackground=BORDER_COLOR,
            highlightthickness=1,
            padx=20,
            pady=12,
        )
        footer.pack(fill="x")

        self.summary_lbl = tk.Label(
            footer,
            text="",
            font=("Segoe UI", 10, "bold"),
            fg=TEXT_PRIMARY,
            bg=BG_CARD,
        )
        self.summary_lbl.pack(side="left")

        tk.Button(
            footer,
            text="Cancelar",
            font=("Segoe UI", 9),
            bg="#E4E8EE",
            fg=TEXT_PRIMARY,
            activebackground="#D5DCE6",
            relief="flat",
            padx=16,
            pady=8,
            cursor="hand2",
            command=self._on_cancel,
        ).pack(side="right", padx=(10, 0))

        self.process_btn = tk.Button(
            footer,
            text="Procesar seleccionadas ▶",
            font=("Segoe UI", 10, "bold"),
            bg=ACCENT_BLUE,
            fg="white",
            activebackground=ACCENT_BLUE_HOVER,
            activeforeground="white",
            disabledforeground="#CBD5E1",
            relief="flat",
            padx=20,
            pady=8,
            cursor="hand2",
            command=self._on_confirm,
        )
        self.process_btn.pack(side="right")

    def _reload_catalog(self, auto_select_zones_with_html: bool = False) -> None:
        self.zonas, self.promociones = load_catalog_from_excel(
            self.excel_path, self.input_dir, logger=self.logger
        )

        valid_zona_codes = {z.codigo for z in self.zonas}
        valid_promo_keys = {p.key for p in self.promociones}
        self.selected_zonas &= valid_zona_codes
        self.selected_promos &= valid_promo_keys

        if auto_select_zones_with_html and not self.selected_zonas:
            for p in self.promociones:
                if p.has_files:
                    self.selected_zonas.add(p.codigo_zona)

        self._render_zonas()
        self._render_promociones()
        self._update_summary()

    def _promos_for_zona(self, codigo_zona: str) -> list[PromocionInfo]:
        return [p for p in self.promociones if p.codigo_zona == codigo_zona]

    def _visible_promos(self) -> list[PromocionInfo]:
        query = _norm_key(self.search_var.get())
        result: list[PromocionInfo] = []
        for p in self.promociones:
            if p.codigo_zona not in self.selected_zonas:
                continue
            if query:
                haystack = _norm_key(f"{p.codigo} {p.nombre} {p.zona}")
                if query not in haystack:
                    continue
            result.append(p)
        return result

    def _render_zonas(self) -> None:
        for child in self.zonas_scroll.inner.winfo_children():
            child.destroy()
        self._zona_vars.clear()

        for z in self.zonas:
            promos_z = self._promos_for_zona(z.codigo)
            html_count = sum(len(p.html_files) for p in promos_z)
            planos_count = sum(len(p.plano_solo_files) for p in promos_z)
            has_any = (html_count + planos_count) > 0
            is_sel = z.codigo in self.selected_zonas

            var = tk.BooleanVar(value=is_sel)
            self._zona_vars[z.codigo] = var

            row_bg = BG_ROW_SEL if is_sel else BG_CARD
            row = tk.Frame(
                self.zonas_scroll.inner,
                bg=row_bg,
                padx=10,
                pady=7,
                cursor="hand2",
            )
            row.pack(fill="x", padx=4, pady=2)

            cb = tk.Checkbutton(
                row,
                variable=var,
                bg=row_bg,
                activebackground=row_bg,
                cursor="hand2",
                command=lambda code=z.codigo: self._toggle_zona(code, from_checkbutton=True),
            )
            cb.pack(side="left")

            lbl_text = f"{z.codigo} · {z.nombre}"
            name_lbl = tk.Label(
                row,
                text=lbl_text,
                font=("Segoe UI", 9, "bold" if is_sel else "normal"),
                fg=TEXT_PRIMARY,
                bg=row_bg,
                anchor="w",
                cursor="hand2",
            )
            name_lbl.pack(side="left", fill="x", expand=True, padx=(4, 6))

            badge_bg = BADGE_OK_BG if has_any else BADGE_EMPTY_BG
            badge_fg = BADGE_OK_FG if has_any else BADGE_EMPTY_FG
            if planos_count > 0:
                badge_txt = f"{len(promos_z)} prom. · {html_count} HTML · {planos_count} pl."
            else:
                badge_txt = f"{len(promos_z)} prom. · {html_count} HTML"
            badge = tk.Label(
                row,
                text=badge_txt,
                font=("Segoe UI", 8, "bold" if has_any else "normal"),
                bg=badge_bg,
                fg=badge_fg,
                padx=7,
                pady=2,
                cursor="hand2",
            )
            badge.pack(side="right")

            for widget in (row, name_lbl, badge):
                widget.bind("<Button-1>", lambda _e, code=z.codigo: self._toggle_zona(code))

    def _toggle_zona(self, codigo_zona: str, from_checkbutton: bool = False) -> None:
        if from_checkbutton:
            is_checked = self._zona_vars[codigo_zona].get()
        else:
            is_checked = codigo_zona not in self.selected_zonas
            if codigo_zona in self._zona_vars:
                self._zona_vars[codigo_zona].set(is_checked)

        if is_checked:
            self.selected_zonas.add(codigo_zona)
        else:
            self.selected_zonas.discard(codigo_zona)
            # Desmarcar promociones de esta zona para que no queden ocultas y seleccionadas
            self.selected_promos = {
                k for k in self.selected_promos if k[0] != codigo_zona
            }

        self._render_zonas()
        self._render_promociones()
        self._update_summary()

    def _select_all_zonas(self) -> None:
        self.selected_zonas = {z.codigo for z in self.zonas}
        self._render_zonas()
        self._render_promociones()
        self._update_summary()

    def _unselect_all_zonas(self) -> None:
        self.selected_zonas.clear()
        self.selected_promos.clear()
        self._render_zonas()
        self._render_promociones()
        self._update_summary()

    def _render_promociones(self) -> None:
        for child in self.promos_scroll.inner.winfo_children():
            child.destroy()
        self._promo_vars.clear()
        self._promo_row_widgets.clear()
        self._group_toggle_btns.clear()

        if not self.selected_zonas:
            empty = tk.Label(
                self.promos_scroll.inner,
                text="← Haz clic en una o varias zonas a la izquierda\npara ver y seleccionar sus promociones.",
                font=("Segoe UI", 10),
                fg=TEXT_MUTED,
                bg=BG_CARD,
                justify="center",
                pady=60,
            )
            empty.pack(fill="both", expand=True)
            return

        visible = self._visible_promos()
        if not visible:
            empty = tk.Label(
                self.promos_scroll.inner,
                text="No hay promociones que coincidan con el filtro actual.",
                font=("Segoe UI", 10),
                fg=TEXT_MUTED,
                bg=BG_CARD,
                pady=50,
            )
            empty.pack(fill="both", expand=True)
            return

        # Agrupar visibles por zona manteniendo el orden de zonas
        grouped: dict[str, list[PromocionInfo]] = {}
        for p in visible:
            grouped.setdefault(p.codigo_zona, []).append(p)

        for z in self.zonas:
            if z.codigo not in grouped:
                continue
            promos_z = grouped[z.codigo]

            # Cabecera de grupo de zona
            grp = tk.Frame(self.promos_scroll.inner, bg=BG_GROUP, padx=10, pady=5)
            grp.pack(fill="x", padx=4, pady=(8, 2))

            tk.Label(
                grp,
                text=f"{z.codigo} · {z.nombre}",
                font=("Segoe UI", 9, "bold"),
                fg=BG_HEADER,
                bg=BG_GROUP,
            ).pack(side="left")

            all_in_group_selected = all(p.key in self.selected_promos for p in promos_z)
            toggle_txt = "Desmarcar grupo" if all_in_group_selected else "Marcar grupo"
            grp_btn = tk.Button(
                grp,
                text=toggle_txt,
                font=("Segoe UI", 8),
                bg="#DCE6F5",
                fg=BG_HEADER,
                activebackground="#C9DAF2",
                relief="flat",
                padx=8,
                pady=2,
                cursor="hand2",
                command=lambda zcode=z.codigo: self._toggle_group_by_code(zcode),
            )
            grp_btn.pack(side="right")
            self._group_toggle_btns[z.codigo] = (grp_btn, promos_z)

            for p in promos_z:
                is_sel = p.key in self.selected_promos
                var = tk.BooleanVar(value=is_sel)
                self._promo_vars[p.key] = var

                row_bg = BG_ROW_SEL if is_sel else BG_CARD
                row = tk.Frame(
                    self.promos_scroll.inner,
                    bg=row_bg,
                    padx=10,
                    pady=5,
                    cursor="hand2",
                )
                row.pack(fill="x", padx=6, pady=1)

                cb = tk.Checkbutton(
                    row,
                    variable=var,
                    bg=row_bg,
                    activebackground=row_bg,
                    cursor="hand2",
                    command=lambda key=p.key: self._toggle_promo(key, from_checkbutton=True),
                )
                cb.pack(side="left")

                label_txt = f"{p.codigo} · {p.nombre}" if p.codigo else p.nombre
                lbl = tk.Label(
                    row,
                    text=label_txt,
                    font=("Segoe UI", 9, "bold" if is_sel else "normal"),
                    fg=TEXT_PRIMARY,
                    bg=row_bg,
                    anchor="w",
                    cursor="hand2",
                )
                lbl.pack(side="left", fill="x", expand=True, padx=(4, 8))

                # Botón abrir carpeta en Explorador
                open_btn = tk.Button(
                    row,
                    text="📂",
                    font=("Segoe UI", 9),
                    bg=row_bg,
                    fg=TEXT_MUTED,
                    activebackground="#DCE4F0",
                    relief="flat",
                    padx=4,
                    pady=0,
                    cursor="hand2",
                    command=lambda folder=p.carpeta: _open_folder_in_explorer(folder),
                )
                open_btn.pack(side="right", padx=(4, 0))

                n_html = len(p.html_files)
                n_planos = len(p.plano_solo_files)
                has_any = (n_html + n_planos) > 0
                b_bg = BADGE_OK_BG if has_any else BADGE_EMPTY_BG
                b_fg = BADGE_OK_FG if has_any else BADGE_EMPTY_FG
                if n_html > 0 and n_planos > 0:
                    badge_text = f"{n_html} HTML · {n_planos} plano" if n_planos == 1 else f"{n_html} HTML · {n_planos} planos"
                elif n_planos > 0:
                    badge_text = f"{n_planos} plano-solo" if n_planos == 1 else f"{n_planos} planos-solo"
                else:
                    badge_text = f"{n_html} HTML"
                badge = tk.Label(
                    row,
                    text=badge_text,
                    font=("Segoe UI", 8, "bold" if has_any else "normal"),
                    bg=b_bg,
                    fg=b_fg,
                    padx=8,
                    pady=2,
                    cursor="hand2",
                )
                badge.pack(side="right")

                for widget in (row, lbl, badge):
                    widget.bind("<Button-1>", lambda _e, key=p.key: self._toggle_promo(key))
                self._promo_row_widgets[p.key] = (row, cb, lbl, open_btn)

    def _style_promo_row(self, key: tuple[str, str], is_sel: bool) -> None:
        widgets = self._promo_row_widgets.get(key)
        if not widgets:
            return
        row, cb, lbl, open_btn = widgets
        row_bg = BG_ROW_SEL if is_sel else BG_CARD
        row.configure(bg=row_bg)
        cb.configure(bg=row_bg, activebackground=row_bg)
        lbl.configure(bg=row_bg, font=("Segoe UI", 9, "bold" if is_sel else "normal"))
        open_btn.configure(bg=row_bg)

    def _refresh_group_button(self, codigo_zona: str) -> None:
        entry = self._group_toggle_btns.get(codigo_zona)
        if not entry:
            return
        btn, plist = entry
        all_sel = all(p.key in self.selected_promos for p in plist)
        btn.configure(text="Desmarcar grupo" if all_sel else "Marcar grupo")

    def _toggle_promo(self, key: tuple[str, str], from_checkbutton: bool = False) -> None:
        if from_checkbutton:
            is_checked = self._promo_vars[key].get()
        else:
            is_checked = key not in self.selected_promos
            if key in self._promo_vars:
                self._promo_vars[key].set(is_checked)

        if is_checked:
            self.selected_promos.add(key)
        else:
            self.selected_promos.discard(key)

        self._style_promo_row(key, is_checked)
        self._refresh_group_button(key[0])
        self._update_summary()

    def _toggle_group_by_code(self, codigo_zona: str) -> None:
        entry = self._group_toggle_btns.get(codigo_zona)
        if not entry:
            return
        _, promos_list = entry
        deselect = all(p.key in self.selected_promos for p in promos_list)
        for p in promos_list:
            if deselect:
                self.selected_promos.discard(p.key)
            else:
                self.selected_promos.add(p.key)
            if p.key in self._promo_vars:
                self._promo_vars[p.key].set(not deselect)
            self._style_promo_row(p.key, not deselect)
        self._refresh_group_button(codigo_zona)
        self._update_summary()

    def _select_all_visible_promos(self) -> None:
        for p in self._visible_promos():
            self.selected_promos.add(p.key)
        self._render_promociones()
        self._update_summary()

    def _select_visible_with_html(self) -> None:
        for p in self._visible_promos():
            if p.has_files:
                self.selected_promos.add(p.key)
            else:
                self.selected_promos.discard(p.key)
        self._render_promociones()
        self._update_summary()

    def _unselect_visible_promos(self) -> None:
        for p in self._visible_promos():
            self.selected_promos.discard(p.key)
        self._render_promociones()
        self._update_summary()

    def _get_selected_promocion_objects(self) -> list[PromocionInfo]:
        return [p for p in self.promociones if p.key in self.selected_promos]

    def _update_summary(self) -> None:
        selected = self._get_selected_promocion_objects()
        n_promos = len(selected)
        n_html = sum(len(p.html_files) for p in selected)
        n_planos = sum(len(p.plano_solo_files) for p in selected)
        n_zonas = len(self.selected_zonas)

        self.summary_lbl.configure(
            text=(
                f"Zonas: {n_zonas}  ·  Promociones: {n_promos}  ·  "
                f"HTML: {n_html}  ·  Planos solos: {n_planos}"
            )
        )
        if n_promos > 0:
            self.process_btn.configure(state="normal", bg=ACCENT_BLUE)
        else:
            self.process_btn.configure(state="disabled", bg="#9BB8E3")

    def _on_open_guide(self) -> None:
        if not GUIDE_PDF_PATH.is_file():
            messagebox.showwarning(
                "Guía no encontrada",
                f"No se encontró el archivo de la guía en:\n\n{GUIDE_PDF_PATH}",
                parent=self.root,
            )
            return
        try:
            _open_file_in_os(GUIDE_PDF_PATH)
        except Exception as exc:
            messagebox.showerror("Error abriendo guía PDF", str(exc), parent=self.root)

    def _on_refresh(self) -> None:
        try:
            self._reload_catalog(auto_select_zones_with_html=False)
        except Exception as exc:
            messagebox.showerror("Error al actualizar", str(exc), parent=self.root)

    def _on_add_promocion(self) -> None:
        if not self.zonas:
            messagebox.showerror(
                "Sin zonas",
                "No se encontraron zonas en el Excel de promociones.",
                parent=self.root,
            )
            return

        default_z = next(
            (z.codigo for z in self.zonas if z.codigo in self.selected_zonas),
            self.zonas[0].codigo,
        )

        def _do_save(zona: ZonaInfo, nombre: str) -> PromocionInfo:
            return add_promocion_to_excel(
                excel_path=self.excel_path,
                input_dir=self.input_dir,
                zona=zona,
                nombre_promocion=nombre,
                existing_promociones=self.promociones,
                logger=self.logger,
            )

        dlg = AddPromocionDialog(
            parent=self.root,
            zonas=self.zonas,
            promociones=self.promociones,
            input_dir=self.input_dir,
            default_zona_code=default_z,
            on_save=_do_save,
        )
        self.root.wait_window(dlg)

        if dlg.created_promo is not None:
            created = dlg.created_promo
            self.selected_zonas.add(created.codigo_zona)
            self.selected_promos.add(created.key)
            self._reload_catalog(auto_select_zones_with_html=False)
            open_now = messagebox.askyesno(
                "Promoción añadida",
                f"Se ha añadido correctamente:\n\n"
                f"• Código: {created.codigo}\n"
                f"• Zona: {created.zona}\n"
                f"• Promoción: {created.nombre}\n"
                f"• Carpeta: {created.carpeta}\n\n"
                "¿Quieres abrir la carpeta ahora para copiar sus archivos .html?",
                parent=self.root,
            )
            if open_now:
                _open_folder_in_explorer(created.carpeta)

    def _refresh_config_button(self) -> None:
        key = read_gemini_api_key(ENV_FILE)
        excel_ok = self.excel_path.is_file()
        if key and excel_ok:
            self.config_btn.configure(
                text="⚙ Configuración ✓",
                bg="#255D44",
                activebackground="#1E4D38",
            )
        else:
            self.config_btn.configure(
                text="⚙ Configuración (!)",
                bg="#B45309",
                activebackground="#92400E",
            )
        excel_name = self.excel_path.name if excel_ok else "(sin Excel seleccionado)"
        self.subtitle_lbl.configure(
            text=f"Excel activo: {excel_name}  ·  Modelo: {get_current_model_name()}  ·  API Key: {mask_api_key(key)}"
        )

    def _on_check_app_update(self) -> None:
        self.update_app_btn.configure(state="disabled", text="Comprobando...")
        self.root.update_idletasks()
        try:
            res = check_for_updates()
        except Exception as exc:
            self.update_app_btn.configure(state="normal", text="⬇ Actualizar app")
            messagebox.showerror(
                "Error buscando actualizaciones",
                f"No se pudo comprobar si hay actualizaciones en GitHub:\n\n{exc}",
                parent=self.root,
            )
            return
        finally:
            self.update_app_btn.configure(state="normal", text="⬇ Actualizar app")

        short_remote = res.remote_sha[:7] if res.remote_sha else "?"
        short_local = res.local_sha[:7] if res.local_sha else "(primera comprobación)"

        if not res.has_update:
            messagebox.showinfo(
                "Aplicación actualizada",
                f"Ya tienes instalada la última versión disponible.\n\n"
                f"• Repositorio: {res.repo} ({res.branch})\n"
                f"• Versión: {short_remote}\n"
                f"• Último cambio: {res.remote_message or '(sin mensaje)'}",
                parent=self.root,
            )
            return

        confirm = messagebox.askyesno(
            "Nueva actualización disponible",
            f"Hay una nueva versión disponible en GitHub ({res.repo}):\n\n"
            f"• Versión actual: {short_local}\n"
            f"• Nueva versión: {short_remote} ({res.remote_date})\n"
            f"• Cambios: {res.remote_message or '(sin mensaje)'}\n\n"
            "Se actualizará únicamente el código del programa.\n"
            "Tu clave API (.env), Excel, carpetas html_entrada y modelos NO se modificarán.\n\n"
            "¿Descargar e instalar esta actualización ahora?",
            parent=self.root,
        )
        if not confirm:
            return

        self.update_app_btn.configure(state="disabled", text="Actualizando...")
        self.root.update_idletasks()
        try:
            updated_files, req_changed = apply_github_update(res, app_dir=BASE_DIR)
        except Exception as exc:
            self.update_app_btn.configure(state="normal", text="⬇ Actualizar app")
            messagebox.showerror(
                "Error aplicando actualización",
                f"No se pudo aplicar la actualización:\n\n{exc}",
                parent=self.root,
            )
            return
        finally:
            self.update_app_btn.configure(state="normal", text="⬇ Actualizar app")

        files_summary = "\n".join(f"  • {f}" for f in updated_files) if updated_files else "  (Sin cambios en archivos locales)"
        extra_note = (
            "\n\n⚠ Nota: cambió requirements.txt; si falta alguna librería nueva, "
            "ejecuta el instalador completo."
            if req_changed
            else ""
        )
        restart_now = messagebox.askyesno(
            "Actualización completada",
            f"Actualización a {short_remote} instalada correctamente.\n\n"
            f"Archivos actualizados:\n{files_summary}{extra_note}\n\n"
            "¿Reiniciar Auto-Idealista ahora para cargar los cambios?",
            parent=self.root,
        )
        if restart_now:
            script_path = BASE_DIR / "procesar_html.py"
            subprocess.Popen([sys.executable, str(script_path)], cwd=str(BASE_DIR))
            self.confirmed_result = None
            self.root.destroy()

    def _refresh_input_dir_labels(self) -> None:
        self.zonas_title_lbl.configure(text=f"1. ZONAS ({self.input_dir.name})")
        full_str = str(self.input_dir)
        short_str = full_str if len(full_str) <= 44 else f"...{full_str[-41:]}"
        self.input_dir_lbl.configure(text=f"📁 {short_str}")

    def _sync_folders_now(self) -> None:
        if not self.excel_path.is_file():
            return
        try:
            if self.on_folders_sync is not None:
                self.on_folders_sync(self.input_dir, self.excel_path)
            elif self.on_excel_changed is not None:
                self.on_excel_changed(self.excel_path)
        except Exception as exc:
            if self.logger:
                self.logger.warning("Error sincronizando carpetas de zonas/promociones: %s", exc)

    def _on_change_input_dir(self) -> None:
        init_dir = str(self.input_dir.parent if self.input_dir.exists() else Path.home())
        chosen = filedialog.askdirectory(
            parent=self.root,
            title="Seleccionar nueva ubicación para las carpetas de promociones",
            initialdir=init_dir,
        )
        if not chosen:
            return

        new_dir = Path(chosen).resolve()
        old_dir = self.input_dir.resolve()
        if new_dir == old_dir:
            return

        move_now = False
        if has_promociones_content(old_dir):
            choice = messagebox.askyesnocancel(
                "Cambiar ubicación de promociones",
                f"Nueva ubicación elegida:\n{new_dir}\n\n"
                f"¿Quieres MOVER tus carpetas actuales de zonas, promociones y HTML "
                f"desde:\n{old_dir}\n\n"
                "• Sí: mueve todas las carpetas y archivos a la nueva ubicación.\n"
                "• No: usa la nueva carpeta sin mover los archivos anteriores (creará las carpetas vacías que falten).\n"
                "• Cancelar: mantiene la ubicación actual.",
                parent=self.root,
            )
            if choice is None:
                return
            move_now = bool(choice)

        ok, err = validate_input_dir_change(new_dir, old_dir=old_dir, move_contents=move_now)
        if not ok:
            messagebox.showerror("Ubicación no válida", err, parent=self.root)
            return

        moved_count = 0
        skipped_count = 0
        try:
            if move_now:
                moved_count, skipped_count = move_promociones_contents(old_dir, new_dir)
            self.input_dir = set_configured_input_dir(new_dir)
        except Exception as exc:
            messagebox.showerror(
                "Error cambiando ubicación",
                f"No se pudo cambiar la ubicación de las carpetas de promociones:\n\n{exc}",
                parent=self.root,
            )
            return

        self._sync_folders_now()
        self._refresh_input_dir_labels()
        if self.excel_path.is_file():
            self._reload_catalog(auto_select_zones_with_html=True)

        extra = ""
        if move_now:
            extra = f"\n\nElementos movidos: {moved_count}"
            if skipped_count:
                extra += f" (omitidos por ya existir: {skipped_count})"
        messagebox.showinfo(
            "Ubicación actualizada",
            f"La carpeta de promociones ahora es:\n\n{self.input_dir}{extra}",
            parent=self.root,
        )

    def _on_configure(self, first_run: bool = False) -> None:
        old_excel = self.excel_path
        old_input_dir = self.input_dir
        dlg = ConfigDialog(
            self.root,
            current_excel_path=self.excel_path,
            current_input_dir=self.input_dir,
            env_file=ENV_FILE,
            first_run=first_run,
        )
        self.root.wait_window(dlg)
        if dlg.saved:
            self.excel_path = dlg.selected_excel_path
            self.input_dir = dlg.selected_input_dir
            excel_changed = (
                not old_excel.exists() or old_excel.resolve() != self.excel_path.resolve()
            )
            dir_changed = old_input_dir.resolve() != self.input_dir.resolve()
            if excel_changed or dir_changed:
                self._sync_folders_now()
            self._refresh_input_dir_labels()
            if self.excel_path.is_file():
                self._reload_catalog(auto_select_zones_with_html=True)
        self._refresh_config_button()

    def _on_confirm(self) -> None:
        selected = self._get_selected_promocion_objects()
        if not selected:
            return

        if not self.excel_path.is_file() or not read_gemini_api_key(ENV_FILE):
            messagebox.showwarning(
                "Configuración incompleta",
                "Antes de procesar las promociones debes configurar el archivo Excel y tu clave GEMINI_API_KEY.",
                parent=self.root,
            )
            self._on_configure(first_run=True)
            if not self.excel_path.is_file() or not read_gemini_api_key(ENV_FILE):
                return

        # Re-escanear HTMLs y planos-solo justo antes de confirmar por si el usuario copió ficheros
        for p in selected:
            p.html_files = list_html_files_in_dir(p.carpeta)
            p.plano_solo_files = list_plano_solo_files_in_dir(p.carpeta)

        total_html = sum(len(p.html_files) for p in selected)
        total_planos = sum(len(p.plano_solo_files) for p in selected)
        if total_html == 0 and total_planos == 0:
            messagebox.showwarning(
                "Sin archivos para procesar",
                "Ninguna de las promociones seleccionadas contiene archivos .html/.htm ni "
                f"imágenes de planos en '{PLANO_SOLO_FOLDER_NAME}'.\n\n"
                "Usa el icono 📂 junto a una promoción para abrir su carpeta, guarda ahí "
                f"los HTML de Idealista o los planos en '{PLANO_SOLO_FOLDER_NAME}' y pulsa '↻ Actualizar'.",
                parent=self.root,
            )
            self._render_zonas()
            self._render_promociones()
            self._update_summary()
            return

        self.confirmed_result = selected
        self.root.destroy()

    def _on_cancel(self) -> None:
        self.confirmed_result = None
        self.root.destroy()

    def run(self) -> Optional[tuple[list[PromocionInfo], Path, Path]]:
        self.root.mainloop()
        if self.confirmed_result is None:
            return None
        return self.confirmed_result, self.excel_path, self.input_dir


class _QueueLogHandler(logging.Handler):
    def __init__(self, log_queue: "queue.Queue[str]") -> None:
        super().__init__()
        self.log_queue = log_queue

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self.log_queue.put_nowait(self.format(record))
        except Exception:
            pass


def run_processing_with_progress_gui(
    process_fn: Callable[[logging.Logger, Callable[[str, str], Optional[str]]], int],
    logger: logging.Logger,
    excel_path: Path,
    logs_dir: Path = LOGS_DIR,
) -> int:
    """
    Ejecuta `process_fn(logger, on_model_error)` en un hilo en segundo plano mostrando una
    ventana gráfica de progreso con el log en tiempo real. Si falla el modelo de Google
    Gemini porque ya no existe, muestra `ModelNotFoundDialog` en el hilo principal de UI
    para que el usuario consulte Google, escriba el nuevo nombre (actualizando el código)
    y reintente automáticamente.
    """
    _enable_windows_dpi_awareness()
    root = tk.Tk()
    root.title("Auto-Idealista — Procesando promociones")
    root.configure(bg=BG_APP)
    root.minsize(780, 480)

    style = ttk.Style(root)
    if "clam" in style.theme_names():
        style.theme_use("clam")

    # Cabecera
    header = tk.Frame(root, bg=BG_HEADER, padx=20, pady=12)
    header.pack(fill="x")

    status_var = tk.StringVar(value="Procesando planos, OCR local (GLM-OCR), Gemini y Excel...")
    tk.Label(
        header,
        text="Auto-Idealista · Progreso de ejecución",
        font=("Segoe UI", 13, "bold"),
        fg="white",
        bg=BG_HEADER,
        anchor="w",
    ).pack(fill="x")

    status_lbl = tk.Label(
        header,
        textvariable=status_var,
        font=("Segoe UI", 9),
        fg="#CBD5E1",
        bg=BG_HEADER,
        anchor="w",
    )
    status_lbl.pack(fill="x", pady=(2, 0))

    # Barra de progreso + área de log
    body = tk.Frame(root, bg=BG_APP, padx=16, pady=12)
    body.pack(fill="both", expand=True)

    pbar = ttk.Progressbar(body, mode="indeterminate")
    pbar.pack(fill="x", pady=(0, 10))
    pbar.start(12)

    log_frame = tk.Frame(body, bg="#0F172A", highlightbackground=BORDER_COLOR, highlightthickness=1)
    log_frame.pack(fill="both", expand=True)

    text_widget = tk.Text(
        log_frame,
        bg="#0F172A",
        fg="#E2E8F0",
        font=("Consolas", 9),
        wrap="word",
        state="disabled",
        relief="flat",
        padx=10,
        pady=8,
    )
    scroll = ttk.Scrollbar(log_frame, orient="vertical", command=text_widget.yview)
    text_widget.configure(yscrollcommand=scroll.set)
    text_widget.pack(side="left", fill="both", expand=True)
    scroll.pack(side="right", fill="y")

    # Pie con botones
    footer = tk.Frame(root, bg=BG_CARD, highlightbackground=BORDER_COLOR, highlightthickness=1, padx=16, pady=10)
    footer.pack(fill="x")

    open_excel_btn = tk.Button(
        footer,
        text="Abrir Excel",
        font=("Segoe UI", 9, "bold"),
        bg=ACCENT_GREEN,
        fg="white",
        activebackground=ACCENT_GREEN_HOVER,
        activeforeground="white",
        relief="flat",
        padx=14,
        pady=7,
        cursor="hand2",
        state="disabled",
        command=lambda: _open_file_in_os(excel_path),
    )
    open_excel_btn.pack(side="left")

    tk.Button(
        footer,
        text="Abrir carpeta logs",
        font=("Segoe UI", 9),
        bg="#E4E8EE",
        fg=TEXT_PRIMARY,
        activebackground="#D5DCE6",
        relief="flat",
        padx=12,
        pady=7,
        cursor="hand2",
        command=lambda: _open_folder_in_explorer(logs_dir),
    ).pack(side="left", padx=(8, 0))

    close_btn = tk.Button(
        footer,
        text="Cerrar",
        font=("Segoe UI", 9, "bold"),
        bg=ACCENT_BLUE,
        fg="white",
        activebackground=ACCENT_BLUE_HOVER,
        activeforeground="white",
        relief="flat",
        padx=18,
        pady=7,
        cursor="hand2",
        state="disabled",
        command=root.destroy,
    )
    close_btn.pack(side="right")

    # Centrar ventana
    width, height = 920, 560
    sw = root.winfo_screenwidth()
    sh = root.winfo_screenheight()
    root.geometry(f"{width}x{height}+{max(20, (sw - width) // 2)}+{max(20, (sh - height) // 2)}")

    log_queue: "queue.Queue[str]" = queue.Queue()
    q_handler = _QueueLogHandler(log_queue)
    q_handler.setFormatter(
        logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", datefmt="%H:%M:%S")
    )
    logger.addHandler(q_handler)

    result_box: dict[str, Any] = {"rc": 0, "done": False}

    def _on_model_error_from_worker(failed_model: str, error_detail: str) -> Optional[str]:
        """Puente seguro entre el hilo trabajador y el hilo principal de Tkinter."""
        evt = threading.Event()
        holder: dict[str, Optional[str]] = {"new_model": None}

        def _show_modal() -> None:
            try:
                dlg = ModelNotFoundDialog(
                    root,
                    failed_model=failed_model,
                    error_detail=error_detail,
                )
                root.wait_window(dlg)
                holder["new_model"] = dlg.new_model
            finally:
                evt.set()

        root.after(0, _show_modal)
        evt.wait()
        return holder["new_model"]

    def _worker() -> None:
        try:
            result_box["rc"] = process_fn(logger, _on_model_error_from_worker)
        except Exception:
            logger.exception("Error inesperado durante el procesamiento.")
            result_box["rc"] = 1
        finally:
            result_box["done"] = True

    def _on_close_attempt() -> None:
        if result_box["done"]:
            root.destroy()
        else:
            messagebox.showinfo(
                "Proceso en curso",
                "Espera a que finalice el procesamiento actual para evitar dañar el Excel.",
                parent=root,
            )

    root.protocol("WM_DELETE_WINDOW", _on_close_attempt)

    def _poll() -> None:
        lines: list[str] = []
        while True:
            try:
                lines.append(log_queue.get_nowait())
            except queue.Empty:
                break
        if lines:
            text_widget.configure(state="normal")
            text_widget.insert("end", "\n".join(lines) + "\n")
            text_widget.see("end")
            text_widget.configure(state="disabled")

        if result_box["done"]:
            pbar.stop()
            pbar.configure(mode="determinate", value=100)
            if result_box["rc"] == 0:
                status_var.set("Procesamiento completado correctamente.")
                status_lbl.configure(fg="#86EFAC")
            else:
                status_var.set("Procesamiento finalizado con algún aviso o error. Revisa el registro.")
                status_lbl.configure(fg="#FDE68A")
            open_excel_btn.configure(state="normal")
            close_btn.configure(state="normal")
            return

        root.after(120, _poll)

    worker_thread = threading.Thread(target=_worker, daemon=True)
    worker_thread.start()
    root.after(100, _poll)

    try:
        root.mainloop()
    finally:
        logger.removeHandler(q_handler)

    return int(result_box["rc"])


def select_promociones_gui(
    input_dir: Path,
    excel_path: Path,
    logger: Optional[logging.Logger] = None,
    on_excel_changed: Optional[Callable[[Path], None]] = None,
    on_folders_sync: Optional[Callable[[Path, Path], None]] = None,
) -> Optional[tuple[list[PromocionInfo], Path, Path]]:
    """
    Abre la ventana de bienvenida y devuelve `(promociones_seleccionadas, excel_activo, carpeta_promociones)`
    (o `None` si el usuario cancela).
    """
    app = PromocionesSelectorApp(
        input_dir=input_dir,
        excel_path=excel_path,
        logger=logger,
        on_excel_changed=on_excel_changed,
        on_folders_sync=on_folders_sync,
    )
    return app.run()
