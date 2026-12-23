"""
Selector interactivo de archivos HTML en `html_entrada/` para:
  1. Crear una subcarpeta `html_entrada/<nombre_del_archivo>/`.
  2. Generar/actualizar `<nombre_del_archivo>.txt` con el bloque resumen superior y la descripción
     del anuncio (corrigiendo entidades HTML y acentos en UTF-8).
  3. Descargar los planos de piso ("Imagen Plano de piso" en `title`) desde `imageDataService`.
  4. Ejecutar OCR local 100 % CPU (`extraer_planos_glm.py`) y renombrar planos/JSON por vivienda.
  5. Enviar el `.json` y el `.txt` de cada vivienda a Gemini (`estructurar_vivienda_gemini.py`).
  6. Volcar los datos obtenidos de cada JSON de Gemini en `obra_nueva.xlsx` (rellenando únicamente
     las columnas del JSON y dejando el resto vacías).

Uso:
    python procesar_html.py
    python procesar_html.py --file morelia.html
"""

from __future__ import annotations

import argparse
import html as html_lib
import json
import logging
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any, Callable, Optional

from openpyxl import Workbook, load_workbook

from app_paths import (
    PLANO_SOLO_FOLDER_NAME,
    get_app_dir,
    get_configured_excel_path,
    get_configured_input_dir,
)
from estructurar_vivienda_gemini import OUTPUT_KEYS as GEMINI_OUTPUT_KEYS
from estructurar_vivienda_gemini import procesar_carpeta_gemini
from exportar_estudio_mercado import (
    export_viviendas_to_estudio_mercado,
    get_html_download_date,
    resolve_promocion_for_html,
)
from extraer_planos_glm import load_manifest, procesar_planos_carpeta
from interfaz_promociones import (
    PromocionInfo,
    prompt_model_not_found_standalone,
    run_processing_with_progress_gui,
    select_promociones_gui,
)
from procesar_plano_solo import list_plano_solo_files, process_plano_solo_dir

BASE_DIR = get_app_dir()
INPUT_DIR = BASE_DIR / "html_entrada"
LOGS_DIR = BASE_DIR / "logs"
LOG_FILE = LOGS_DIR / "procesar_html.log"
EXCEL_PATH = BASE_DIR / "obra_nueva.xlsx"
EXCEL_SHEET_NAME = "APT INFO"
PROMOCIONES_EXCEL_PATH = BASE_DIR / "PLURIFAMILIARES - ESTUDIO DE MERCADO 2025.xlsx"
PROMOCIONES_EXCEL_CANDIDATES = (
    EXCEL_PATH,
    PROMOCIONES_EXCEL_PATH,
)
PROMOCIONES_SHEET_NAME = "PROMOCIONES"

TARGET_TITLE_PHRASE = "Imagen Plano de piso"

HTTP_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Referer": "https://www.idealista.com/",
    "Accept": "image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
}


def setup_logging() -> logging.Logger:
    LOGS_DIR.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("procesar_html")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    fmt = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S"
    )
    fh = logging.FileHandler(LOG_FILE, encoding="utf-8")
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    if sys.stdout is not None:
        ch = logging.StreamHandler(sys.stdout)
        ch.setFormatter(fmt)
        logger.addHandler(ch)
    return logger


def _clean_folder_name(raw_value: Any) -> str:
    if raw_value is None:
        return ""
    text = re.sub(r'[<>:"/\\|?*]+', "-", str(raw_value).strip())
    return text.rstrip(" .")


def sync_promociones_folders(
    input_dir: Path,
    logger: logging.Logger,
    excel_candidates: tuple[Path, ...] = PROMOCIONES_EXCEL_CANDIDATES,
    sheet_name: str = PROMOCIONES_SHEET_NAME,
) -> tuple[int, int]:
    """
    Revisa la hoja `PROMOCIONES` del Excel y crea dentro de `html_entrada/` las
    carpetas de `ZONA` y subcarpetas de `PROMOCIÓN` que sean nuevas.

    Devuelve (zonas_nuevas, promociones_nuevas).
    """
    source_excel: Optional[Path] = None
    wb = None
    for candidate in excel_candidates:
        if not candidate.is_file():
            continue
        try:
            tmp_wb = load_workbook(candidate, data_only=True, read_only=True)
            if sheet_name in tmp_wb.sheetnames:
                source_excel = candidate
                wb = tmp_wb
                break
            tmp_wb.close()
        except Exception as exc:
            logger.warning("No se pudo leer %s para revisar %s: %s", candidate.name, sheet_name, exc)

    if wb is None or source_excel is None:
        logger.info("No se encontró la hoja '%s' en los Excel del proyecto; se omite sincronización.", sheet_name)
        return 0, 0

    zonas_nuevas = 0
    promos_nuevas = 0
    planos_solo_nuevos = 0
    try:
        ws = wb[sheet_name]
        zona_col: Optional[int] = None
        promo_col: Optional[int] = None
        header_row_idx: Optional[int] = None

        for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if r_idx > 15:
                break
            norm_cells = [str(c).strip().upper() if c is not None else "" for c in row]
            if "ZONA" in norm_cells and ("PROMOCIÓN" in norm_cells or "PROMOCION" in norm_cells):
                zona_col = norm_cells.index("ZONA")
                promo_col = (
                    norm_cells.index("PROMOCIÓN")
                    if "PROMOCIÓN" in norm_cells
                    else norm_cells.index("PROMOCION")
                )
                header_row_idx = r_idx
                break

        if zona_col is None or promo_col is None or header_row_idx is None:
            logger.warning(
                "No se encontraron las columnas ZONA y PROMOCIÓN en la hoja '%s' de %s.",
                sheet_name,
                source_excel.name,
            )
            return 0, 0

        for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if r_idx <= header_row_idx:
                continue
            zona_val = row[zona_col] if len(row) > zona_col else None
            promo_val = row[promo_col] if len(row) > promo_col else None

            z_name = _clean_folder_name(zona_val)
            if not z_name or z_name.startswith("#"):
                continue

            z_dir = input_dir / z_name
            if not z_dir.exists():
                z_dir.mkdir(parents=True, exist_ok=True)
                zonas_nuevas += 1
                logger.info("  Nueva carpeta ZONA creada: %s", z_name)

            p_name = _clean_folder_name(promo_val)
            if p_name and not p_name.startswith("#"):
                p_dir = z_dir / p_name
                if not p_dir.exists():
                    p_dir.mkdir(parents=True, exist_ok=True)
                    promos_nuevas += 1
                    logger.info("  Nueva carpeta PROMOCIÓN creada: %s / %s", z_name, p_name)
                plano_solo_dir = p_dir / PLANO_SOLO_FOLDER_NAME
                if not plano_solo_dir.exists():
                    plano_solo_dir.mkdir(parents=True, exist_ok=True)
                    planos_solo_nuevos += 1
    finally:
        wb.close()

    if zonas_nuevas > 0 or promos_nuevas > 0 or planos_solo_nuevos > 0:
        logger.info(
            "Sincronización hoja '%s' (%s): +%d zona(s), +%d promoción(es) y +%d carpeta(s) '%s' nueva(s).",
            sheet_name,
            source_excel.name,
            zonas_nuevas,
            promos_nuevas,
            planos_solo_nuevos,
            PLANO_SOLO_FOLDER_NAME,
        )
    else:
        logger.info(
            "Carpetas de ZONA/PROMOCIÓN/%s al día (sin novedades en '%s' de %s).",
            PLANO_SOLO_FOLDER_NAME,
            sheet_name,
            source_excel.name,
        )
    return zonas_nuevas, promos_nuevas


def list_html_files(input_dir: Path) -> list[Path]:
    if not input_dir.exists():
        return []
    return sorted(
        [
            p
            for p in input_dir.iterdir()
            if p.is_file() and p.suffix.lower() in {".html", ".htm"}
        ],
        key=lambda p: p.name.lower(),
    )


def prompt_select_html(html_files: list[Path]) -> Optional[Path]:
    print("\nArchivos HTML disponibles en html_entrada:")
    print("-" * 50)
    for idx, path in enumerate(html_files, start=1):
        print(f"  {idx}. {path.name}")
    print("  0. Salir")
    print("-" * 50)

    while True:
        choice = input(f"Elige un archivo (1-{len(html_files)}, o 0 para salir): ").strip()
        if choice in {"0", "q", "Q", "salir"}:
            return None
        if choice.isdigit():
            num = int(choice)
            if 1 <= num <= len(html_files):
                return html_files[num - 1]
        print("Opción no válida. Introduce un número de la lista.")


def _extract_plans_from_chunk(chunk: str) -> list[dict[str, str]]:
    """
    Busca objetos JS `{...}` que contengan `imageDataService` y un `title`
    con el texto "Imagen Plano de piso".
    """
    results: list[dict[str, str]] = []
    obj_pattern = re.compile(r"\{[^{}]*\}")
    url_pattern = re.compile(r"""imageDataService\s*:\s*["']([^"']+)["']""")
    title_pattern = re.compile(r"""title\s*:\s*["']([^"']+)["']""")
    id_pattern = re.compile(r"""multimediaId\s*:\s*(\d+)""")

    for m in obj_pattern.finditer(chunk):
        obj_text = m.group(0)
        title_match = title_pattern.search(obj_text)
        if not title_match:
            continue
        title = title_match.group(1)
        if TARGET_TITLE_PHRASE.lower() not in title.lower():
            continue

        url_match = url_pattern.search(obj_text)
        if not url_match:
            continue

        id_match = id_pattern.search(obj_text)
        url = url_match.group(1).strip()
        results.append(
            {
                "url": url,
                "title": title,
                "multimedia_id": id_match.group(1) if id_match else "",
            }
        )
    return results


def extract_floor_plan_urls(html: str) -> list[dict[str, str]]:
    """
    Extrae las URLs únicas de planos de piso (`title` contiene "Imagen Plano de piso")
    tomando el campo `imageDataService`.

    Prioriza el bloque `plans: [...]` (resolución WEB_DETAIL) y usa el HTML completo
    como respaldo, deduplicando por `multimediaId` o nombre de archivo en la URL.
    """
    candidates: list[dict[str, str]] = []

    plans_match = re.search(r"plans\s*:\s*\[(.*?)\]", html, flags=re.DOTALL)
    if plans_match:
        candidates.extend(_extract_plans_from_chunk(plans_match.group(1)))

    candidates.extend(_extract_plans_from_chunk(html))

    seen_keys: set[str] = set()
    unique_plans: list[dict[str, str]] = []

    for item in candidates:
        url = item["url"]
        parsed_name = Path(urllib.parse.urlparse(url).path).name
        dedup_key = item["multimedia_id"] or parsed_name or url
        if dedup_key in seen_keys:
            continue
        seen_keys.add(dedup_key)
        unique_plans.append(item)

    return unique_plans


def extract_sticky_header_text(html: str) -> str:
    """
    Extrae el texto plano desde `<p class="sticky-bar-detail-heading txt-body ">`
    hasta el primer `<div class="close-fullbox-layer">` que aparece después.
    Inserta salto de línea cuando aparecen `</span>` y `<span>` seguidos
    (así como en separaciones de párrafo).
    """
    start_match = re.search(
        r'<p\s+class="[^"]*sticky-bar-detail-heading[^"]*"[^>]*>',
        html,
        flags=re.IGNORECASE,
    )
    if not start_match:
        return ""

    after_start = html[start_match.start() :]
    end_match = re.search(
        r'<div\s+class="[^"]*close-fullbox-layer[^"]*"[^>]*>',
        after_start,
        flags=re.IGNORECASE,
    )
    block = after_start[: end_match.start()] if end_match else after_start

    # Normalizar saltos originales del HTML para controlar explícitamente los saltos de fila
    text = re.sub(r"\r?\n", " ", block)
    # Cambiar de fila cuando aparecen </span> y <span> seguidos
    text = re.sub(r"</span\s*>\s*<span\b[^>]*>", "\n", text, flags=re.IGNORECASE)
    # Cambiar de fila en cierres/aperturas de <p> y saltos <br>
    text = re.sub(r"</p\s*>|<p\b[^>]*>|<br\s*/?>", "\n", text, flags=re.IGNORECASE)
    # Eliminar el resto de etiquetas HTML
    text = re.sub(r"<[^>]+>", "", text)
    # Decodificar entidades HTML (acentos, símbolos, etc.)
    text = html_lib.unescape(text)

    lines = [re.sub(r"\s+", " ", line).strip() for line in text.split("\n")]
    lines = [line for line in lines if line]
    return "\n".join(lines)


def extract_ad_comment_text(html: str) -> str:
    """
    Extrae el texto plano del comentario dentro de
    `<div class="adCommentsLanguage expandable is-expandable" data-compressed-max-length="1650"><p>...</p>`,
    corrigiendo entidades HTML para que los acentos aparezcan correctamente.
    """
    match = re.search(
        r'<div[^>]*class="[^"]*adCommentsLanguage[^"]*"[^>]*>\s*<p[^>]*>(.*?)</p>',
        html,
        flags=re.DOTALL | re.IGNORECASE,
    )
    if not match:
        return ""

    raw_comment = match.group(1)
    # Convertir <br> / <br/> en saltos de línea
    text = re.sub(r"<br\s*/?>", "\n", raw_comment, flags=re.IGNORECASE)
    # Eliminar cualquier otra etiqueta HTML residual
    text = re.sub(r"<[^>]+>", "", text)
    # Decodificar entidades HTML (&eacute;, &oacute;, &ntilde;, etc.)
    text = html_lib.unescape(text)

    # Limpiar espacios sobrantes por línea conservando párrafos (máximo 1 línea en blanco)
    cleaned_lines: list[str] = []
    prev_blank = False
    for raw_line in text.splitlines():
        line = re.sub(r"\s+", " ", raw_line).strip()
        if not line:
            if cleaned_lines and not prev_blank:
                cleaned_lines.append("")
            prev_blank = True
        else:
            cleaned_lines.append(line)
            prev_blank = False

    while cleaned_lines and cleaned_lines[-1] == "":
        cleaned_lines.pop()

    return "\n".join(cleaned_lines)


def build_summary_txt(html: str) -> str:
    """Combina el bloque resumen superior y la descripción del anuncio."""
    parts: list[str] = []

    header_text = extract_sticky_header_text(html)
    if header_text:
        parts.append(header_text)

    comment_text = extract_ad_comment_text(html)
    if comment_text:
        parts.append(comment_text)

    if not parts:
        return ""
    return "\n\n".join(parts) + "\n"


def sync_summary_txt(output_dir: Path, stem: str, new_content: str, logger: logging.Logger) -> str:
    """
    Crea o actualiza `<stem>.txt` en `output_dir`.
    Devuelve el estado: 'created', 'updated', 'unchanged' o 'empty'.
    """
    txt_path = output_dir / f"{stem}.txt"
    if not new_content:
        logger.warning("No se encontró texto para guardar en %s.", txt_path.name)
        return "empty"

    if txt_path.exists():
        existing_content = txt_path.read_text(encoding="utf-8", errors="replace")
        if existing_content == new_content:
            logger.info("Texto sin cambios (ya actualizado): %s", txt_path.name)
            return "unchanged"
        txt_path.write_text(new_content, encoding="utf-8")
        logger.info("Texto actualizado con cambios nuevos: %s", txt_path.name)
        return "updated"

    txt_path.write_text(new_content, encoding="utf-8")
    logger.info("Archivo de texto creado: %s", txt_path.name)
    return "created"


def _find_existing_plan_file(output_dir: Path, id_suffix: str, ext: str) -> Optional[Path]:
    """
    Comprueba si ya existe un plano descargado para este `id_suffix`, tanto por
    nombre original (`*_id.jpg`) como tras haber sido renombrado (`3-1A.jpg`)
    mediante `salida_ocr/.planos_manifest.json`.
    """
    manifest = load_manifest(output_dir / "salida_ocr")
    entry = manifest.get(id_suffix)
    if isinstance(entry, dict) and entry.get("imagen"):
        mapped_path = output_dir / entry["imagen"]
        if mapped_path.is_file() and mapped_path.stat().st_size > 0:
            return mapped_path

    target_ending = f"_{id_suffix}{ext}".lower()
    for path in output_dir.iterdir():
        if path.is_file() and path.stat().st_size > 0 and path.name.lower().endswith(target_ending):
            return path
    return None


def download_image(url: str, dest_path: Path, timeout: int = 30) -> None:
    req = urllib.request.Request(url, headers=HTTP_HEADERS)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        data = resp.read()
    dest_path.write_bytes(data)


def _excel_cell_value(raw_val: Any) -> Any:
    """Convierte 'NONE' o valores vacíos en None para dejar la celda vacía en Excel."""
    if raw_val is None:
        return None
    if isinstance(raw_val, str) and raw_val.strip().upper() in {"", "NONE", "NULL"}:
        return None
    return raw_val


def _norm_compare_val(val: Any) -> Any:
    if val is None:
        return None
    if isinstance(val, str):
        s = val.strip()
        return s.upper() if s else None
    if isinstance(val, float):
        return round(val, 2)
    return val


def export_gemini_jsons_to_excel(
    gemini_json_files: list[Path],
    excel_path: Path = EXCEL_PATH,
    sheet_name: str = EXCEL_SHEET_NAME,
    logger: Optional[logging.Logger] = None,
) -> tuple[int, int]:
    """
    Inserta en `obra_nueva.xlsx` (hoja `APT INFO`) una fila por cada JSON de Gemini,
    rellenando únicamente las columnas cuyos nombres coincidan con las claves del JSON
    y tengan dato (ignorando y dejando vacías todas las demás columnas).

    Devuelve (filas_añadidas, filas_omitidas_por_duplicado).
    """
    log = logger or logging.getLogger("procesar_html")
    if not gemini_json_files:
        return 0, 0

    if excel_path.is_file():
        wb = load_workbook(excel_path)
        ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name
        for col_idx, col_name in enumerate(GEMINI_OUTPUT_KEYS, start=1):
            ws.cell(1, col_idx, col_name)

    header_to_col: dict[str, int] = {}
    for col_idx in range(1, ws.max_column + 1):
        hdr = ws.cell(1, col_idx).value
        if hdr is not None and str(hdr).strip():
            header_to_col[str(hdr).strip()] = col_idx

    tracked_keys = [k for k in GEMINI_OUTPUT_KEYS if k in header_to_col]
    if not tracked_keys:
        log.warning("Ninguna columna del JSON de Gemini coincide con las cabeceras de %s.", excel_path.name)
        return 0, 0

    # Construir mapa de viviendas existentes por identidad (promoción + portal + altura + letra)
    # para no repetir nunca la misma vivienda aunque cambie el precio.
    id_keys = [
        k
        for k in ("CÓDIGO PROMOCIÓN", "PROMOCIÓN", "PORTAL", "ALTURA", "LETRA")
        if k in header_to_col
    ]
    existing_by_id: dict[tuple[Any, ...], int] = {}
    existing_signatures: set[tuple[Any, ...]] = set()
    for r in range(2, ws.max_row + 1):
        sig = tuple(_norm_compare_val(ws.cell(r, header_to_col[k]).value) for k in tracked_keys)
        if any(v is not None for v in sig):
            existing_signatures.add(sig)
        if id_keys:
            id_sig = tuple(_norm_compare_val(ws.cell(r, header_to_col[k]).value) for k in id_keys)
            if any(v is not None for v in id_sig):
                existing_by_id.setdefault(id_sig, r)

    added = 0
    updated = 0
    skipped = 0

    for json_file in gemini_json_files:
        try:
            data = json.loads(json_file.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            log.error("No se pudo leer %s para volcar en Excel: %s", json_file.name, exc)
            continue

        if not isinstance(data, dict):
            continue

        row_values = {k: _excel_cell_value(data.get(k)) for k in tracked_keys}
        sig = tuple(_norm_compare_val(row_values[k]) for k in tracked_keys)

        if not any(v is not None for v in sig):
            continue

        if sig in existing_signatures:
            log.info("  Excel: fila ya existente para %s (sin cambios).", json_file.name)
            skipped += 1
            continue

        id_sig = tuple(_norm_compare_val(row_values.get(k)) for k in id_keys) if id_keys else ()
        if id_keys and any(v is not None for v in id_sig) and id_sig in existing_by_id:
            existing_row = existing_by_id[id_sig]
            precio_col = header_to_col.get("PRECIO BRUTO")
            new_precio = row_values.get("PRECIO BRUTO")
            if precio_col is not None and new_precio is not None:
                old_precio = ws.cell(existing_row, precio_col).value
                if _norm_compare_val(old_precio) != _norm_compare_val(new_precio):
                    ws.cell(existing_row, precio_col, new_precio)
                    updated += 1
                    log.info(
                        "  Excel: vivienda ya existente en fila %d (%s); precio actualizado (%s -> %s) sin duplicar.",
                        existing_row,
                        json_file.name,
                        old_precio,
                        new_precio,
                    )
                    continue
            log.info("  Excel: vivienda ya existente en fila %d (%s); omitida.", existing_row, json_file.name)
            skipped += 1
            continue

        new_row = ws.max_row + 1
        for key, val in row_values.items():
            if val is not None:
                ws.cell(new_row, header_to_col[key], val)

        existing_signatures.add(sig)
        if id_keys and any(v is not None for v in id_sig):
            existing_by_id[id_sig] = new_row
        added += 1
        log.info("  Excel: fila %d añadida desde %s.", new_row, json_file.name)

    if added > 0 or updated > 0:
        wb.save(excel_path)
        log.info(
            "Excel actualizado (%s): %d fila(s) añadida(s), %d actualizada(s), %d omitida(s).",
            excel_path.name,
            added,
            updated,
            skipped,
        )
    else:
        log.info("Excel sin cambios (%s): %d fila(s) ya existente(s).", excel_path.name, skipped)

    return added, skipped


def process_html_file(
    html_path: Path,
    logger: logging.Logger,
    promocion: Optional[PromocionInfo] = None,
    estudio_excel_path: Path = PROMOCIONES_EXCEL_PATH,
    input_dir: Path = INPUT_DIR,
    on_model_error: Optional[Callable[[str, str], Optional[str]]] = None,
) -> int:
    logger.info("Procesando archivo: %s", html_path.name)

    if promocion is None:
        promocion = resolve_promocion_for_html(
            html_path=html_path,
            input_dir=input_dir,
            excel_path=estudio_excel_path,
            logger=logger,
        )

    html = html_path.read_text(encoding="utf-8", errors="replace")
    output_dir = html_path.parent / html_path.stem
    already_existed = output_dir.exists()
    output_dir.mkdir(parents=True, exist_ok=True)

    if already_existed:
        logger.info("Carpeta ya existente (%s): revisando si hay datos o planos nuevos...", output_dir)
    else:
        logger.info("Carpeta creada: %s", output_dir)

    # 1. Crear o actualizar archivo .txt
    txt_content = build_summary_txt(html)
    txt_status = sync_summary_txt(output_dir, html_path.stem, txt_content, logger)

    # 2. Revisar y descargar planos de piso nuevos
    plans = extract_floor_plan_urls(html)
    downloaded = 0
    skipped_existing = 0
    errors = 0

    if not plans:
        logger.warning(
            'No se encontraron planos con "%s" en title dentro de %s.',
            TARGET_TITLE_PHRASE,
            html_path.name,
        )
    else:
        logger.info("Se encontraron %d plano(s) de piso en el HTML.", len(plans))
        for idx, plan in enumerate(plans, start=1):
            url = plan["url"]
            parsed_path = Path(urllib.parse.urlparse(url).path)
            ext = parsed_path.suffix.lower() if parsed_path.suffix else ".jpg"
            id_suffix = plan["multimedia_id"] or parsed_path.stem

            existing_file = _find_existing_plan_file(output_dir, id_suffix, ext)
            if existing_file is not None:
                logger.info(
                    "  [%d/%d] Plano ya existente (sin cambios): %s",
                    idx,
                    len(plans),
                    existing_file.name,
                )
                skipped_existing += 1
                continue

            filename = f"plano_{idx:02d}_{id_suffix}{ext}"
            dest_path = output_dir / filename
            # Evitar colisión si el número de orden ya estuviera ocupado por otro plano previo
            counter = idx
            while dest_path.exists():
                counter += 1
                filename = f"plano_{counter:02d}_{id_suffix}{ext}"
                dest_path = output_dir / filename

            try:
                logger.info("  [%d/%d] Descargando nuevo plano %s -> %s", idx, len(plans), url, filename)
                download_image(url, dest_path)
                downloaded += 1
            except (urllib.error.URLError, urllib.error.HTTPError, TimeoutError, OSError) as exc:
                logger.error("  Error descargando %s: %s", url, exc)
                errors += 1

    # 3. Ejecutar OCR local (RapidOCR + GLM-OCR CPU) sobre cada plano y guardar JSON en salida_ocr/
    ocr_json_files: list[Path] = []
    ocr_failed = False
    try:
        ocr_json_files = procesar_planos_carpeta(output_dir, logger=logger)
    except Exception:
        logger.exception("Error ejecutando el pipeline OCR sobre los planos de %s", output_dir)
        ocr_failed = True

    # 4. Enviar cada .json (OCR) + .txt a Gemini (Google AI Studio)
    #    Si el .txt cambió (p. ej. anuncio actualizado con nuevo precio), forzamos re-extracción.
    gemini_json_files: list[Path] = []
    gemini_failed = False
    if ocr_json_files:
        try:
            gemini_json_files = procesar_carpeta_gemini(
                output_dir,
                logger=logger,
                force=(txt_status == "updated"),
                on_model_error=on_model_error,
            )
        except Exception:
            logger.exception("Error ejecutando el paso de Gemini para %s", output_dir)
            gemini_failed = True

    # 5. Volcar los JSON de Gemini en PLURIFAMILIARES - ESTUDIO DE MERCADO 2025.xlsx
    #    (APT INFO + HISTORIAL PRECIOS), o en obra_nueva.xlsx si es un HTML suelto sin promoción.
    apt_added = 0
    apt_skipped = 0
    hist_added = 0
    hist_skipped = 0
    excel_failed = False
    if gemini_json_files:
        if promocion is not None:
            try:
                html_date = get_html_download_date(html_path)
                est_stats = export_viviendas_to_estudio_mercado(
                    gemini_json_files=gemini_json_files,
                    codigo_promocion=promocion.codigo,
                    zona_nombre=promocion.zona,
                    promocion_nombre=promocion.nombre,
                    html_download_date=html_date,
                    excel_path=estudio_excel_path,
                    logger=logger,
                )
                apt_added = est_stats["apt_added"]
                apt_skipped = est_stats["apt_skipped"]
                hist_added = est_stats["hist_added"]
                hist_skipped = est_stats["hist_skipped"]
            except Exception:
                logger.exception("Error actualizando %s", estudio_excel_path)
                excel_failed = True
        else:
            logger.warning(
                "No se pudo determinar la promoción/CÓDIGO PROMOCIÓN para %s (archivo fuera de "
                "html_entrada/<ZONA>/<PROMOCIÓN>/). Se vuelca únicamente en %s.",
                html_path.name,
                EXCEL_PATH.name,
            )
            try:
                apt_added, apt_skipped = export_gemini_jsons_to_excel(
                    gemini_json_files,
                    excel_path=EXCEL_PATH,
                    sheet_name=EXCEL_SHEET_NAME,
                    logger=logger,
                )
            except Exception:
                logger.exception("Error actualizando %s", EXCEL_PATH)
                excel_failed = True

    logger.info(
        "Resumen: texto=%s | planos nuevos=%d, ya existentes=%d, errores=%d | OCR JSON=%d | Gemini JSON=%d | APT INFO +%d (existentes=%d) | HISTORIAL PRECIOS +%d (existentes=%d) | Carpeta: %s",
        txt_status,
        downloaded,
        skipped_existing,
        errors,
        len(ocr_json_files),
        len(gemini_json_files),
        apt_added,
        apt_skipped,
        hist_added,
        hist_skipped,
        output_dir,
    )
    return 1 if (errors and downloaded == 0) or ocr_failed or gemini_failed or excel_failed else 0


def process_selected_promociones(
    promociones: list[PromocionInfo],
    logger: logging.Logger,
    estudio_excel_path: Path = PROMOCIONES_EXCEL_PATH,
    input_dir: Path = INPUT_DIR,
    on_model_error: Optional[Callable[[str, str], Optional[str]]] = None,
) -> int:
    """
    Recorre todas las promociones seleccionadas y procesa:
      1. Todos los archivos `.html`/`.htm` en sus carpetas.
      2. Todas las carpetas `plano-solo/` que contengan imágenes de planos (mediante
         `procesar_plano_solo.py`, sin precio y dejando vacíos los campos faltantes).
    """
    html_tasks: list[tuple[PromocionInfo, Path]] = []
    plano_solo_tasks: list[tuple[PromocionInfo, Path, int]] = []
    empty_promos = 0

    for promo in promociones:
        html_files = list_html_files(promo.carpeta)
        plano_solo_files = list_plano_solo_files(promo.carpeta)
        if not html_files and not plano_solo_files:
            logger.warning(
                "La promoción '%s / %s' no contiene archivos .html/.htm ni planos en '%s' (%s); se omite.",
                promo.zona,
                promo.nombre,
                PLANO_SOLO_FOLDER_NAME,
                promo.carpeta,
            )
            empty_promos += 1
            continue
        for html_path in html_files:
            html_tasks.append((promo, html_path))
        if plano_solo_files:
            plano_solo_tasks.append((promo, promo.carpeta / PLANO_SOLO_FOLDER_NAME, len(plano_solo_files)))

    if not html_tasks and not plano_solo_tasks:
        logger.warning(
            "No hay archivos .html/.htm ni planos en '%s' para procesar en las promociones seleccionadas.",
            PLANO_SOLO_FOLDER_NAME,
        )
        return 0

    total_plano_imgs = sum(n for _, _, n in plano_solo_tasks)
    logger.info(
        "Iniciando procesamiento por lotes: %d promoción(es) seleccionada(s) | %d archivo(s) HTML | %d carpeta(s) %s (%d plano(s)).",
        len(promociones),
        len(html_tasks),
        len(plano_solo_tasks),
        PLANO_SOLO_FOLDER_NAME,
        total_plano_imgs,
    )

    ok_html = 0
    err_html = 0
    for idx, (promo, html_path) in enumerate(html_tasks, start=1):
        logger.info(
            "=== [HTML %d/%d] [%s] %s / %s -> %s ===",
            idx,
            len(html_tasks),
            promo.codigo,
            promo.zona,
            promo.nombre,
            html_path.name,
        )
        rc = process_html_file(
            html_path,
            logger,
            promocion=promo,
            estudio_excel_path=estudio_excel_path,
            input_dir=input_dir,
            on_model_error=on_model_error,
        )
        if rc == 0:
            ok_html += 1
        else:
            err_html += 1

    ok_plano_solo = 0
    err_plano_solo = 0
    for idx, (promo, plano_dir, n_imgs) in enumerate(plano_solo_tasks, start=1):
        logger.info(
            "=== [PLANO-SOLO %d/%d] [%s] %s / %s -> %s (%d plano(s)) ===",
            idx,
            len(plano_solo_tasks),
            promo.codigo,
            promo.zona,
            promo.nombre,
            PLANO_SOLO_FOLDER_NAME,
            n_imgs,
        )
        rc = process_plano_solo_dir(
            plano_solo_dir=plano_dir,
            logger=logger,
            promocion=promo,
            estudio_excel_path=estudio_excel_path,
            input_dir=input_dir,
            on_model_error=on_model_error,
        )
        if rc == 0:
            ok_plano_solo += 1
        else:
            err_plano_solo += 1

    logger.info(
        "Resumen global: promociones=%d (vacías=%d) | HTML=%d (OK=%d, errores=%d) | %s=%d (OK=%d, errores=%d).",
        len(promociones),
        empty_promos,
        len(html_tasks),
        ok_html,
        err_html,
        PLANO_SOLO_FOLDER_NAME,
        len(plano_solo_tasks),
        ok_plano_solo,
        err_plano_solo,
    )
    return 1 if (err_html > 0 or err_plano_solo > 0) else 0


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description='Extrae texto y descarga planos ("Imagen Plano de piso") de archivos HTML de promociones.'
    )
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=None,
        help="Carpeta raíz con zonas/promociones (por defecto usa la ruta configurada en config.json o html_entrada).",
    )
    parser.add_argument(
        "--file",
        type=str,
        default=None,
        help="Ruta o nombre de un archivo HTML concreto para procesar sin abrir la interfaz gráfica.",
    )
    parser.add_argument(
        "--promociones-excel",
        type=Path,
        default=None,
        help="Excel con la hoja PROMOCIONES (por defecto usa la ruta guardada en config.json).",
    )
    parser.add_argument(
        "--sync-only",
        action="store_true",
        help="Sincroniza las carpetas de zonas y promociones desde el Excel y sale sin abrir la interfaz.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    logger = setup_logging()

    input_dir: Path = args.input_dir or get_configured_input_dir()
    input_dir.mkdir(parents=True, exist_ok=True)
    promos_excel: Path = args.promociones_excel or get_configured_excel_path()

    # Revisar la hoja PROMOCIONES del Excel para crear carpetas nuevas de ZONA/PROMOCIÓN
    if promos_excel.is_file():
        try:
            sync_promociones_folders(
                input_dir,
                logger=logger,
                excel_candidates=(promos_excel, *PROMOCIONES_EXCEL_CANDIDATES),
            )
        except Exception:
            logger.exception("Error revisando nuevas zonas/promociones en el Excel.")

    if args.sync_only:
        return 0

    if args.file:
        raw_target = Path(args.file)
        selected = raw_target if raw_target.is_file() else (input_dir / args.file)
        if not selected.is_file():
            logger.error("No existe el archivo especificado: %s", selected)
            return 1
        return process_html_file(
            selected,
            logger,
            estudio_excel_path=promos_excel,
            input_dir=input_dir,
            on_model_error=prompt_model_not_found_standalone,
        )

    # Interfaz gráfica de bienvenida (selección de zonas/promociones, configuración de Excel/carpetas/API/modelo)
    logger.info("Abriendo selector gráfico de zonas y promociones...")
    gui_res = select_promociones_gui(
        input_dir=input_dir,
        excel_path=promos_excel,
        logger=logger,
        on_folders_sync=lambda active_dir, active_xl: sync_promociones_folders(
            active_dir,
            logger=logger,
            excel_candidates=(active_xl,),
        ),
    )
    if not gui_res:
        logger.info("Operación cancelada por el usuario.")
        return 0

    selected_promos, active_excel, active_input_dir = gui_res

    return run_processing_with_progress_gui(
        process_fn=lambda log, model_err_cb: process_selected_promociones(
            selected_promos,
            log,
            estudio_excel_path=active_excel,
            input_dir=active_input_dir,
            on_model_error=model_err_cb,
        ),
        logger=logger,
        excel_path=active_excel,
        logs_dir=LOGS_DIR,
    )


if __name__ == "__main__":
    sys.exit(main())
