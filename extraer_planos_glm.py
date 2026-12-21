"""
Pipeline local de OCR 100 % en CPU basado en RapidOCR (detección de cajas y recorte)
y GLM-OCR cuantizado (GGUF en CPU vía Ollama o llama-server local) para extraer
datos estructurados de planos inmobiliarios (.webp, .png, .jpg).

Uso independiente:
    python extraer_planos_glm.py ruta/al/plano.jpg
    python extraer_planos_glm.py ruta/plano1.jpg ruta/plano2.jpg

También expone `procesar_planos_carpeta(...)` para ser llamado desde `procesar_html.py`.
"""

from __future__ import annotations

import argparse
import base64
import io
import json
import logging
import math
import os
import re
import shutil
import socket
import subprocess
import sys
import time
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Optional

import numpy as np
import requests
from PIL import Image
from rapidocr_onnxruntime import RapidOCR

from app_paths import get_app_dir

BASE_DIR = get_app_dir()
MODELS_DIR = BASE_DIR / "models"
LLAMA_BIN_DIR = BASE_DIR / "llama_cpp_bin"
LOGS_DIR = BASE_DIR / "logs"
LLAMA_SERVER_LOG = LOGS_DIR / "llama_server.log"

DEFAULT_GGUF_MODEL = MODELS_DIR / "GLM-OCR-Q8_0.gguf"
DEFAULT_MMPROJ_MODEL = MODELS_DIR / "mmproj-GLM-OCR-Q8_0.gguf"
DEFAULT_OLLAMA_URL = "http://127.0.0.1:11434"
DEFAULT_OLLAMA_MODEL = "glm-ocr"

IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp"}
CROP_MARGIN_PX = 25

SUPERFICIES_KEYWORDS = (
    "total",
    "superficie",
    "cuadro",
    "util",
    "construida",
    "sup.",
    "sup ",
)
PORTAL_KEYWORDS = (
    "portal",
    "escalera",
    "esc",
    "planta",
    "puerta",
    "vivienda",
    "edicion",
    "fecha",
)

LEGAL_DISCLAIMER_PHRASES = (
    "documentacion grafica",
    "no constituye documento",
    "caracter meramente",
    "sujeto a modificaciones",
    "todas las superficies incluidas",
    "el presente plano es orientativo",
    "mobiliario, electrodomesticos",
)

INVALID_VIVIENDA_TOKENS = {
    "y", "e", "o", "u", "de", "del", "el", "la", "los", "las",
    "en", "con", "sin", "por", "para", "un", "una", "su", "al",
    "que", "es", "son", "no", "si", "ni", "se",
}

JSON_EXTRACTION_PROMPT = """Eres un extractor experto de planos inmobiliarios españoles.
Analiza las imágenes proporcionadas del plano y devuelve EXCLUSIVAMENTE un objeto JSON válido (sin bloques Markdown, sin ```json, sin explicaciones antes ni después) con exactamente estas claves:
{
  "promocion": "nombre de la promoción o promotora si aparece, o null",
  "portal": "código o número de portal si aparece, o null",
  "escalera": "escalera si aparece, o null",
  "planta": "planta o altura si aparece, o null",
  "vivienda": "letra o identificador de vivienda si aparece, o null",
  "fecha_edicion": "fecha o versión del plano si aparece, o null",
  "superficie_util_m2": 0.0,
  "superficie_construida_m2": 0.0,
  "superficie_terrazas_m2": 0.0,
  "estancias": {
    "nombre_estancia": 0.0
  },
  "notas_superficie": "indicar si hay terrazas computadas al 50% u observaciones relevantes, o null"
}
Reglas estrictas:
- Usa números flotantes con punto decimal (ej. 72.7) para todas las superficies en m². Si un dato numérico no aparece, usa null.
- No inventes ningún valor que no aparezca en el plano.
- Incluye en "estancias" cada estancia del cuadro de superficies con su superficie útil en m².
- Devuelve SOLO el JSON."""

REQUIRED_SCHEMA_DEFAULTS: dict[str, Any] = {
    "promocion": None,
    "portal": None,
    "escalera": None,
    "planta": None,
    "vivienda": None,
    "fecha_edicion": None,
    "superficie_util_m2": None,
    "superficie_construida_m2": None,
    "superficie_terrazas_m2": None,
    "estancias": {},
    "notas_superficie": None,
}

MANIFEST_FILENAME = ".planos_manifest.json"

ORDINALES_PLANTA: dict[str, int] = {
    "primera": 1,
    "primero": 1,
    "segunda": 2,
    "segundo": 2,
    "tercera": 3,
    "tercero": 3,
    "cuarta": 4,
    "cuarto": 4,
    "quinta": 5,
    "quinto": 5,
    "sexta": 6,
    "sexto": 6,
    "septima": 7,
    "septimo": 7,
    "octava": 8,
    "octavo": 8,
    "novena": 9,
    "noveno": 9,
    "decima": 10,
    "decimo": 10,
    "undecima": 11,
    "undecimo": 11,
    "duodecima": 12,
    "duodecimo": 12,
}


def format_planta_code(planta: Optional[str]) -> str:
    """
    Normaliza la planta al formato de nombre de archivo:
      - PRIMERA / PRIMERO / 1ª / 1° -> '1'
      - SEGUNDA / 2ª -> '2', ..., DÉCIMA -> '10'
      - BAJO / BAJA / PLANTA BAJA -> 'BAJO'
      - ÁTICO con número (ej. 'ÁTICO 4', '4ª ÁTICO', 'ÁTICO CUARTA') -> 'ÁTICO(4)'
      - ÁTICO sin número -> 'ÁTICO'
    """
    if not planta:
        return ""
    norm = _normalize_text(str(planta)).strip()
    if not norm:
        return ""

    # Buscar número de planta (en dígito o en ordinal escrito)
    floor_num: Optional[int] = None
    m_digit = re.search(r"\d+", norm)
    if m_digit:
        floor_num = int(m_digit.group(0))
    else:
        for word, num in ORDINALES_PLANTA.items():
            if re.search(rf"\b{word}\b", norm):
                floor_num = num
                break

    if "atico" in norm:
        return f"ÁTICO({floor_num})" if floor_num is not None else "ÁTICO"
    if "bajo" in norm or "baja" in norm or re.fullmatch(r"p\.?b\.?", norm):
        return "BAJO"
    if "entreplanta" in norm:
        return "ENTREPLANTA"
    if floor_num is not None:
        return str(floor_num)
    return str(planta).strip().upper()


def build_apartment_code(data: dict[str, Any]) -> str:
    """
    Construye el código de vivienda para renombrar archivos, p. ej.:
      portal='3', planta='PRIMERA', vivienda='A' -> '3-1A'
      portal='07', planta='2°', vivienda='E' -> '7-2E'
      portal='2', planta='ÁTICO 4', vivienda='B' -> '2-ÁTICO(4)B'
    """
    raw_portal = str(data.get("portal") or "").strip()
    portal = re.sub(r"^0+(\d+)$", r"\1", raw_portal).upper() if raw_portal else ""

    planta = format_planta_code(data.get("planta"))

    raw_viv = str(data.get("vivienda") or "").strip().upper()
    vivienda = re.sub(r"^VIVIENDA\s+", "", raw_viv).strip() if raw_viv else ""

    right_part = f"{planta}{vivienda}"
    if portal and right_part:
        code = f"{portal}-{right_part}"
    elif right_part:
        code = right_part
    elif portal:
        code = portal
    else:
        return ""

    # Eliminar caracteres no válidos en nombres de archivo de Windows
    code = re.sub(r'[<>:"/\\|?*]+', "", code).strip()
    return code


def load_manifest(output_dir: Path) -> dict[str, dict[str, str]]:
    manifest_path = output_dir / MANIFEST_FILENAME
    if not manifest_path.is_file():
        return {}
    try:
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, json.JSONDecodeError):
        return {}


def save_manifest(output_dir: Path, manifest: dict[str, dict[str, str]]) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    manifest_path = output_dir / MANIFEST_FILENAME
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )


def _extract_multimedia_id_from_stem(stem: str) -> str:
    m = re.search(r"(\d{6,})$", stem)
    return m.group(1) if m else ""


def _resolve_unique_base_name(
    base_code: str,
    image_path: Path,
    output_dir: Path,
) -> str:
    """Devuelve `base_code` o `base_code_2`, etc. si otro archivo distinto ya usa ese nombre."""
    ext = image_path.suffix.lower()
    candidate = base_code
    counter = 2
    while True:
        target_img = image_path.parent / f"{candidate}{ext}"
        target_json = output_dir / f"{candidate}_datos.json"
        img_conflict = target_img.exists() and target_img.resolve() != image_path.resolve()
        json_conflict = (
            target_json.exists()
            and target_json.resolve() != (output_dir / f"{image_path.stem}_datos.json").resolve()
        )
        if not img_conflict and not json_conflict:
            return candidate
        candidate = f"{base_code}_{counter}"
        counter += 1


def rename_plan_outputs(
    image_path: Path,
    output_dir: Path,
    json_path: Path,
    data: dict[str, Any],
    logger: logging.Logger,
) -> tuple[Path, Path]:
    """
    Renombra la imagen original del plano, los recortes (`_superficies.png`, `_portal.png`)
    y el `_datos.json` usando el código de vivienda (ej. `3-1A`).
    Registra el `multimediaId` original en `.planos_manifest.json` para evitar re-descargas.
    """
    orig_stem = image_path.stem
    multimedia_id = _extract_multimedia_id_from_stem(orig_stem)
    code = build_apartment_code(data)

    if not code:
        logger.warning("  No se pudo construir código portal-planta-vivienda para %s; se conserva el nombre.", image_path.name)
        return image_path, json_path

    if orig_stem == code:
        return image_path, json_path

    new_base = _resolve_unique_base_name(code, image_path, output_dir)
    new_image_path = image_path.parent / f"{new_base}{image_path.suffix.lower()}"
    new_json_path = output_dir / f"{new_base}_datos.json"

    # Renombrar recortes en salida_ocr/
    for suffix in ("_superficies.png", "_portal.png"):
        old_crop = output_dir / f"{orig_stem}{suffix}"
        if old_crop.is_file():
            new_crop = output_dir / f"{new_base}{suffix}"
            if old_crop.resolve() != new_crop.resolve():
                old_crop.replace(new_crop)

    # Renombrar JSON
    if json_path.is_file() and json_path.resolve() != new_json_path.resolve():
        json_path.replace(new_json_path)

    # Renombrar imagen original del plano
    if image_path.is_file() and image_path.resolve() != new_image_path.resolve():
        image_path.replace(new_image_path)

    logger.info(
        "  Archivos renombrados: %s -> %s (y %s)",
        image_path.name,
        new_image_path.name,
        new_json_path.name,
    )

    if multimedia_id:
        manifest = load_manifest(output_dir)
        manifest[multimedia_id] = {
            "imagen": new_image_path.name,
            "json": new_json_path.name,
            "codigo": new_base,
        }
        save_manifest(output_dir, manifest)

    return new_image_path, new_json_path


@dataclass
class TextBox:
    x1: float
    y1: float
    x2: float
    y2: float
    text: str
    conf: float

    @property
    def width(self) -> float:
        return max(1.0, self.x2 - self.x1)

    @property
    def height(self) -> float:
        return max(1.0, self.y2 - self.y1)

    @property
    def cx(self) -> float:
        return (self.x1 + self.x2) / 2.0

    @property
    def cy(self) -> float:
        return (self.y1 + self.y2) / 2.0


def _normalize_text(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text.lower())
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def _contains_any_keyword(text: str, keywords: tuple[str, ...]) -> bool:
    norm = _normalize_text(text)
    for kw in keywords:
        if kw == "esc":
            if re.search(r"\besc\.?\b|\besc\s*\d", norm):
                return True
        elif kw in norm:
            return True
    return False


def _box_gap(a: TextBox, b: TextBox) -> tuple[float, float]:
    dx = max(0.0, max(a.x1 - b.x2, b.x1 - a.x2))
    dy = max(0.0, max(a.y1 - b.y2, b.y1 - a.y2))
    return dx, dy


def _is_value_box(text: str) -> bool:
    norm = _normalize_text(text).strip()
    if re.search(r"\d+[.,]\d+|\bm[²2]\b", norm):
        return True
    # Solo cabeceras cortas de columna derecha ("Sup. Util", "Sup. construida"),
    # evitando absorber etiquetas izquierdas como "Sup. construida cerrada"
    return bool(re.fullmatch(r"(?:sup\.?|superficie)\s*(?:util|construida)", norm))


def _boxes_belong_together(a: TextBox, b: TextBox, img_w: int, img_h: int) -> bool:
    dx, dy = _box_gap(a, b)
    max_h = max(a.height, b.height)
    center_dist = math.hypot(a.cx - b.cx, a.cy - b.cy)

    # 1. Cajas muy cercanas por distancia entre centros (bloques compactos como portal/fecha)
    if center_dist <= 0.055 * min(img_w, img_h):
        return True

    # 2. Misma fila de tabla: solo cruzar hueco horizontal amplio si la caja derecha es un valor numérico/m²
    left_box, right_box = (a, b) if a.cx <= b.cx else (b, a)
    if dy <= max(14.0, 1.5 * max_h):
        if dx <= 0.045 * img_w:
            return True
        if dx <= 0.16 * img_w and _is_value_box(right_box.text) and not _is_value_box(left_box.text):
            return True

    # 3. Filas consecutivas de la misma columna/tabla
    if dx <= 0.03 * img_w and dy <= max(24.0, 2.2 * max_h):
        return True

    return False


def cluster_text_boxes(boxes: list[TextBox], img_w: int, img_h: int) -> list[list[TextBox]]:
    """Agrupa cajas delimitadoras por proximidad espacial (componentes conexas)."""
    n = len(boxes)
    if n == 0:
        return []

    parent = list(range(n))

    def find(i: int) -> int:
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    def union(i: int, j: int) -> None:
        ri, rj = find(i), find(j)
        if ri != rj:
            parent[ri] = rj

    for i in range(n):
        for j in range(i + 1, n):
            if _boxes_belong_together(boxes[i], boxes[j], img_w, img_h):
                union(i, j)

    groups: dict[int, list[TextBox]] = {}
    for idx, box in enumerate(boxes):
        groups.setdefault(find(idx), []).append(box)
    return list(groups.values())


def _cluster_bbox(cluster: list[TextBox]) -> tuple[float, float, float, float]:
    return (
        min(b.x1 for b in cluster),
        min(b.y1 for b in cluster),
        max(b.x2 for b in cluster),
        max(b.y2 for b in cluster),
    )


def _merge_contiguous_clusters(
    seed_indices: list[int],
    all_clusters: list[list[TextBox]],
    img_w: int,
    img_h: int,
) -> list[TextBox]:
    """
    Combina clústeres seleccionados con cualquier clúster contiguo verticalmente
    en la misma columna (útil cuando el total de superficies o las terrazas están
    separados por un pequeño espacio debajo de las estancias), evitando absorber
    cotas sueltas del dibujo del plano.
    """
    selected = set(seed_indices)
    changed = True
    while changed:
        changed = False
        sel_boxes = [b for idx in selected for b in all_clusters[idx]]
        sx1, sy1, sx2, sy2 = _cluster_bbox(sel_boxes)
        sel_w = max(1.0, sx2 - sx1)
        for idx, cl in enumerate(all_clusters):
            if idx in selected:
                continue
            cx1, cy1, cx2, cy2 = _cluster_bbox(cl)
            cl_w = max(1.0, cx2 - cx1)
            horiz_overlap = min(sx2, cx2) - max(sx1, cx1)
            vert_gap = max(0.0, max(sy1 - cy2, cy1 - sy2))
            if horiz_overlap >= 0.35 * min(sel_w, cl_w) and vert_gap <= 0.08 * img_h:
                cl_text = " ".join(b.text for b in cl)
                # Evitar absorber advertencias legales anchas al pie del plano
                if cl_w > 0.65 * img_w:
                    continue
                has_kw = _contains_any_keyword(cl_text, SUPERFICIES_KEYWORDS)
                is_table_row = len(cl) >= 2 and bool(re.search(r"\bm[²2]\b|\d+[.,]\d+", cl_text.lower()))
                if has_kw or is_table_row:
                    selected.add(idx)
                    changed = True
    return [b for idx in sorted(selected) for b in all_clusters[idx]]


def _bbox_containment_ratio(
    inner: tuple[float, float, float, float],
    outer: tuple[float, float, float, float],
) -> float:
    """Devuelve qué fracción del área de `inner` queda cubierta por `outer` (0.0 a 1.0)."""
    ix1, iy1, ix2, iy2 = inner
    ox1, oy1, ox2, oy2 = outer
    inner_area = max(1.0, (ix2 - ix1) * (iy2 - iy1))
    inter_w = max(0.0, min(ix2, ox2) - max(ix1, ox1))
    inter_h = max(0.0, min(iy2, oy2) - max(iy1, oy1))
    return (inter_w * inter_h) / inner_area


def _extract_portal_lines(cluster_boxes: list[TextBox]) -> list[TextBox]:
    """
    Si el portal está en el mismo clúster que la tabla de superficies, extrae solo
    las líneas de cabecera de portal/planta/escalera/puerta/fecha (y sus cajas en la misma fila).
    """
    strict_portal_kws = ("portal", "escalera", "esc", "planta", "puerta", "edicion", "fecha")
    seed_boxes = [b for b in cluster_boxes if _contains_any_keyword(b.text, strict_portal_kws)]
    if not seed_boxes:
        return cluster_boxes

    selected = list(seed_boxes)
    selected_ids = {id(b) for b in selected}
    for b in cluster_boxes:
        if id(b) in selected_ids:
            continue
        # Incluir cajas en la misma fila horizontal (ej. "VIVIENDA A", "PRIMERA")
        if any(
            max(0.0, max(b.y1 - sb.y2, sb.y1 - b.y2)) <= max(14.0, 1.5 * max(b.height, sb.height))
            for sb in seed_boxes
        ):
            selected.append(b)
            selected_ids.add(id(b))
    return selected


def _crop_boxes_2x(
    img_2x: Image.Image,
    boxes: list[TextBox],
    scale: float = 2.0,
    margin_px: int = CROP_MARGIN_PX,
) -> Image.Image:
    x1, y1, x2, y2 = _cluster_bbox(boxes)
    w2, h2 = img_2x.size
    left = max(0, int(math.floor(x1 * scale)) - margin_px)
    top = max(0, int(math.floor(y1 * scale)) - margin_px)
    right = min(w2, int(math.ceil(x2 * scale)) + margin_px)
    bottom = min(h2, int(math.ceil(y2 * scale)) + margin_px)
    return img_2x.crop((left, top, right, bottom))


def detect_and_crop_zones(
    img_orig: Image.Image,
    img_2x: Image.Image,
    ocr_engine: RapidOCR,
    output_dir: Path,
    image_stem: str,
    logger: logging.Logger,
) -> dict[str, Any]:
    """
    Detecta texto con RapidOCR en CPU, descarta texto legal vertical (`alto > ancho * 2`),
    agrupa por proximidad espacial y guarda `<stem>_superficies.png` y `<stem>_portal.png`.
    """
    w, h = img_orig.size
    raw_res, _ = ocr_engine(np.array(img_orig))

    boxes: list[TextBox] = []
    for item in raw_res or []:
        poly, text, conf = item[0], str(item[1]).strip(), float(item[2])
        if not text:
            continue
        xs = [float(p[0]) for p in poly]
        ys = [float(p[1]) for p in poly]
        tb = TextBox(min(xs), min(ys), max(xs), max(ys), text, conf)
        # Descartar texto legal vertical del margen
        if tb.height > tb.width * 2.0:
            continue
        # Descartar notas legales y pies muy anchos en la parte inferior del plano
        if tb.y1 > 0.85 * h and (
            tb.width > 0.50 * w or _contains_any_keyword(tb.text, LEGAL_DISCLAIMER_PHRASES)
        ):
            continue
        if _contains_any_keyword(tb.text, LEGAL_DISCLAIMER_PHRASES):
            continue
        boxes.append(tb)

    clusters = cluster_text_boxes(boxes, w, h)

    # Identificar clústeres de superficies y de portal/identificación
    sup_cluster_indices: list[int] = []
    portal_cluster_indices: list[int] = []

    for idx, cl in enumerate(clusters):
        cx1, cy1, cx2, cy2 = _cluster_bbox(cl)
        cl_text = " ".join(b.text for b in cl)
        # Descartar pies legales muy anchos al fondo
        if (cx2 - cx1) > 0.65 * w and cy1 > 0.85 * h:
            continue

        has_sup_kw = _contains_any_keyword(cl_text, SUPERFICIES_KEYWORDS)
        has_portal_kw = _contains_any_keyword(cl_text, PORTAL_KEYWORDS)

        if has_sup_kw:
            sup_cluster_indices.append(idx)
        if has_portal_kw:
            portal_cluster_indices.append(idx)

    saved_crops: dict[str, Path] = {}
    crop_bboxes: dict[str, tuple[float, float, float, float]] = {}

    # 1. Recorte de superficies
    sup_boxes: list[TextBox] = []
    if sup_cluster_indices:
        sup_boxes = _merge_contiguous_clusters(sup_cluster_indices, clusters, w, h)
        sup_crop = _crop_boxes_2x(img_2x, sup_boxes, scale=2.0, margin_px=CROP_MARGIN_PX)
        sup_path = output_dir / f"{image_stem}_superficies.png"
        sup_crop.save(sup_path)
        saved_crops["superficies"] = sup_path
        crop_bboxes["superficies"] = _cluster_bbox(sup_boxes)
        logger.info("  Recorte superficies guardado: %s (%dx%d)", sup_path.name, sup_crop.width, sup_crop.height)
    else:
        logger.warning("  No se detectó clúster de superficies en %s.", image_stem)

    # 2. Recorte de portal / identificación
    if portal_cluster_indices:
        # Si hay varios clústeres con keywords de portal, elegir el más específico
        # (evitando duplicar toda la tabla de superficies si incluye 'vivienda')
        pure_portal = [
            idx
            for idx in portal_cluster_indices
            if any(
                _contains_any_keyword(b.text, ("portal", "escalera", "esc", "planta", "puerta", "edicion", "fecha"))
                for b in clusters[idx]
            )
        ]
        chosen_portal = pure_portal or portal_cluster_indices
        portal_boxes = [b for idx in chosen_portal for b in clusters[idx]]
        # Si el clúster elegido también incluye la tabla de superficies, recortar solo las líneas de portal
        if any(idx in sup_cluster_indices for idx in chosen_portal):
            portal_boxes = _extract_portal_lines(portal_boxes)
        portal_crop = _crop_boxes_2x(img_2x, portal_boxes, scale=2.0, margin_px=CROP_MARGIN_PX)
        portal_path = output_dir / f"{image_stem}_portal.png"
        portal_crop.save(portal_path)
        saved_crops["portal"] = portal_path
        crop_bboxes["portal"] = _cluster_bbox(portal_boxes)
        logger.info("  Recorte portal guardado: %s (%dx%d)", portal_path.name, portal_crop.width, portal_crop.height)
    else:
        logger.warning("  No se detectó clúster de portal en %s.", image_stem)

    portal_covered_by_sup = (
        "portal" in crop_bboxes
        and "superficies" in crop_bboxes
        and _bbox_containment_ratio(crop_bboxes["portal"], crop_bboxes["superficies"]) >= 0.85
    )

    # Texto auxiliar de cabecera/título (para ayudar a identificar promoción/promotora si está fuera de los recortes)
    header_texts = [
        b.text
        for b in sorted(boxes, key=lambda b: (b.y1, b.x1))
        if b.y1 < 0.30 * h
    ]

    return {
        "crops": saved_crops,
        "crop_bboxes": crop_bboxes,
        "portal_covered_by_sup": portal_covered_by_sup,
        "header_texts": header_texts,
        "all_boxes": boxes,
    }


def _pil_to_base64_png(img: Image.Image, max_side: int = 1400) -> str:
    """Codifica una imagen PIL a PNG base64 limitando el lado máximo para agilidad en CPU."""
    w, h = img.size
    if max(w, h) > max_side:
        ratio = max_side / float(max(w, h))
        img = img.resize((max(1, int(w * ratio)), max(1, int(h * ratio))), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return base64.b64encode(buf.getvalue()).decode("ascii")


def _find_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


class GlmOcrBackend:
    """
    Cliente local 100 % CPU para GLM-OCR:
      1. Si Ollama está activo y tiene `glm-ocr`, usa su API local.
      2. En caso contrario, levanta temporalmente `llama-server.exe` en CPU
         con los GGUF descargados en `models/`.
    """

    def __init__(self, logger: logging.Logger) -> None:
        self.logger = logger
        self.mode: Optional[str] = None
        self.base_url: str = ""
        self._server_proc: Optional[subprocess.Popen[bytes]] = None
        self._stderr_file: Optional[Any] = None

    def _check_ollama(self) -> bool:
        if not shutil.which("ollama"):
            return False
        try:
            resp = requests.get(f"{DEFAULT_OLLAMA_URL}/api/tags", timeout=3)
            if resp.status_code != 200:
                return False
            models = resp.json().get("models", [])
            return any(DEFAULT_OLLAMA_MODEL in str(m.get("name", "")).lower() for m in models)
        except requests.RequestException:
            return False

    def _read_recent_stderr(self, max_lines: int = 8) -> str:
        if not LLAMA_SERVER_LOG.is_file():
            return ""
        try:
            lines = LLAMA_SERVER_LOG.read_text(encoding="utf-8", errors="replace").splitlines()
            tail = [ln.strip() for ln in lines[-max_lines:] if ln.strip()]
            return " | ".join(tail)
        except OSError:
            return ""

    def start(self) -> None:
        if self._check_ollama():
            self.mode = "ollama"
            self.base_url = DEFAULT_OLLAMA_URL
            self.logger.info("Usando backend GLM-OCR vía Ollama local (%s).", DEFAULT_OLLAMA_MODEL)
            return

        server_exe = LLAMA_BIN_DIR / "llama-server.exe"
        if not server_exe.is_file():
            raise FileNotFoundError(
                f"No se encontró Ollama ni {server_exe}. Instala Ollama (`ollama pull glm-ocr`) "
                f"o coloca los binarios CPU de llama.cpp en {LLAMA_BIN_DIR}."
            )
        if not DEFAULT_GGUF_MODEL.is_file() or not DEFAULT_MMPROJ_MODEL.is_file():
            raise FileNotFoundError(
                f"Faltan los archivos GGUF en {MODELS_DIR}: "
                f"{DEFAULT_GGUF_MODEL.name} y {DEFAULT_MMPROJ_MODEL.name}."
            )

        port = _find_free_port()
        self.base_url = f"http://127.0.0.1:{port}"
        threads = max(2, min(8, (os.cpu_count() or 4)))

        cmd = [
            str(server_exe),
            "-m",
            str(DEFAULT_GGUF_MODEL),
            "--mmproj",
            str(DEFAULT_MMPROJ_MODEL),
            "--host",
            "127.0.0.1",
            "--port",
            str(port),
            "-ngl",
            "0",
            "-c",
            "4096",
            "-t",
            str(threads),
            "--flash-attn",
            "off",
        ]
        LOGS_DIR.mkdir(parents=True, exist_ok=True)
        self._stderr_file = open(LLAMA_SERVER_LOG, "a", encoding="utf-8", errors="replace")
        self._stderr_file.write(
            f"\n--- llama-server start ({time.strftime('%Y-%m-%d %H:%M:%S')}, port={port}) ---\n"
        )
        self._stderr_file.flush()

        self.logger.info("Iniciando servidor local llama-server (CPU, %d hilos) para GLM-OCR...", threads)
        popen_kwargs: dict[str, Any] = {
            "stdout": subprocess.DEVNULL,
            "stderr": self._stderr_file,
        }
        if os.name == "nt" and hasattr(subprocess, "CREATE_NO_WINDOW"):
            popen_kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
        self._server_proc = subprocess.Popen(cmd, **popen_kwargs)

        # Esperar a que /health responda 200
        deadline = time.perf_counter() + 60.0
        while time.perf_counter() < deadline:
            if self._server_proc.poll() is not None:
                rc = self._server_proc.returncode
                tail = self._read_recent_stderr()
                self.close()
                raise RuntimeError(
                    f"llama-server terminó inesperadamente (código {rc}). "
                    f"Revisa {LLAMA_SERVER_LOG}. Detalle: {tail}"
                )
            try:
                r = requests.get(f"{self.base_url}/health", timeout=2)
                if r.status_code == 200:
                    self.mode = "llama_server"
                    self.logger.info("Servidor GLM-OCR listo en %s.", self.base_url)
                    return
            except requests.RequestException:
                pass
            time.sleep(0.5)

        self.close()
        raise TimeoutError(
            f"Tiempo de espera agotado al iniciar llama-server para GLM-OCR. Revisa {LLAMA_SERVER_LOG}."
        )

    def restart(self) -> None:
        self.logger.warning("Reiniciando servidor local llama-server para GLM-OCR...")
        self.close()
        self.mode = None
        self.start()

    def close(self) -> None:
        if self._server_proc is not None:
            try:
                self._server_proc.terminate()
                self._server_proc.wait(timeout=5)
            except Exception:
                try:
                    self._server_proc.kill()
                except Exception:
                    pass
            self._server_proc = None
        if self._stderr_file is not None:
            try:
                self._stderr_file.close()
            except Exception:
                pass
            self._stderr_file = None

    def _post_llama_server(self, payload: dict[str, Any]) -> str:
        resp = requests.post(f"{self.base_url}/v1/chat/completions", json=payload, timeout=300)
        resp.raise_for_status()
        data = resp.json()
        return str(data["choices"][0]["message"]["content"]).strip()

    def query_images(self, images: list[Image.Image], prompt: str, max_tokens: int = 1024) -> str:
        if self.mode is None:
            self.start()

        b64_images = [_pil_to_base64_png(im) for im in images]

        if self.mode == "ollama":
            payload = {
                "model": DEFAULT_OLLAMA_MODEL,
                "messages": [
                    {
                        "role": "user",
                        "content": prompt,
                        "images": b64_images,
                    }
                ],
                "stream": False,
                "options": {"temperature": 0.0},
            }
            resp = requests.post(f"{self.base_url}/api/chat", json=payload, timeout=300)
            resp.raise_for_status()
            return str(resp.json().get("message", {}).get("content", "")).strip()

        # OpenAI-compatible /v1/chat/completions de llama-server (con reinicio automático si se cae)
        content: list[dict[str, Any]] = [
            {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{b64}"}}
            for b64 in b64_images
        ]
        content.append({"type": "text", "text": prompt})

        payload = {
            "model": "glm-ocr",
            "messages": [{"role": "user", "content": content}],
            "temperature": 0.0,
            "max_tokens": max_tokens,
        }

        if self._server_proc is not None and self._server_proc.poll() is not None:
            self.logger.warning(
                "llama-server no estaba activo (código %s). Reiniciando antes de la consulta...",
                self._server_proc.returncode,
            )
            self.restart()

        max_attempts = 2
        for attempt in range(1, max_attempts + 1):
            try:
                return self._post_llama_server(payload)
            except (requests.exceptions.ConnectionError, requests.exceptions.ChunkedEncodingError) as exc:
                rc = self._server_proc.poll() if self._server_proc is not None else None
                tail = self._read_recent_stderr()
                self.logger.warning(
                    "  Error de conexión con llama-server (intento %d/%d, exit=%s): %s",
                    attempt,
                    max_attempts,
                    rc,
                    exc,
                )
                if tail:
                    self.logger.warning("  Últimas líneas de %s: %s", LLAMA_SERVER_LOG.name, tail)
                if attempt < max_attempts:
                    self.restart()
                    continue
                raise
        raise RuntimeError("No se pudo completar la petición a llama-server.")


def _parse_float(value: Any) -> Optional[float]:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return round(float(value), 2)
    m = re.search(r"(\d+(?:[.,]\d+)?)", str(value))
    if not m:
        return None
    try:
        return round(float(m.group(1).replace(",", ".")), 2)
    except ValueError:
        return None


def _parse_json_response(raw_text: str) -> Optional[dict[str, Any]]:
    cleaned = raw_text.strip()
    cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\s*```$", "", cleaned)

    try:
        obj = json.loads(cleaned)
        if isinstance(obj, dict):
            return obj
    except json.JSONDecodeError:
        pass

    # Buscar el primer bloque {...} balanceado
    start = cleaned.find("{")
    end = cleaned.rfind("}")
    if start != -1 and end > start:
        try:
            obj = json.loads(cleaned[start : end + 1])
            if isinstance(obj, dict):
                return obj
        except json.JSONDecodeError:
            pass
    return None


def _normalize_schema(parsed: dict[str, Any]) -> dict[str, Any]:
    out = dict(REQUIRED_SCHEMA_DEFAULTS)
    for key in ("promocion", "portal", "escalera", "planta", "vivienda", "fecha_edicion", "notas_superficie"):
        val = parsed.get(key)
        if val is not None and str(val).strip() and str(val).strip().lower() not in {"null", "none", "n/a"}:
            out[key] = str(val).strip()
        else:
            out[key] = None

    for key in ("superficie_util_m2", "superficie_construida_m2", "superficie_terrazas_m2"):
        out[key] = _parse_float(parsed.get(key))

    estancias_raw = parsed.get("estancias")
    estancias_clean: dict[str, float] = {}
    if isinstance(estancias_raw, dict):
        for k, v in estancias_raw.items():
            fv = _parse_float(v)
            if k and fv is not None:
                estancias_clean[str(k).strip()] = fv
    out["estancias"] = estancias_clean
    return out


def _parse_ocr_text_fallback(ocr_text: str, header_texts: list[str]) -> dict[str, Any]:
    """
    Si GLM-OCR devuelve texto plano/markdown OCR en lugar de JSON puro,
    estructura determinísticamente el texto reconocido por GLM-OCR en el esquema exacto.
    """
    result = dict(REQUIRED_SCHEMA_DEFAULTS)
    result["estancias"] = {}

    # Promoción desde cabecera superior
    if header_texts:
        promo_parts = [
            t for t in header_texts
            if not _contains_any_keyword(t, ("plano", "norte", "calle", "paseo"))
        ]
        if promo_parts:
            result["promocion"] = " ".join(promo_parts[:4]).strip()

    lines = [re.sub(r"\s+", " ", ln).strip() for ln in ocr_text.splitlines() if ln.strip()]
    joined = "\n".join(lines)
    norm_joined = _normalize_text(joined)

    # Portal / escalera / planta / puerta / vivienda
    m_compact = re.search(
        r"portal\s*([0-9a-z]+)\s*[-–]\s*(?:planta\s*)?([0-9]+[ªº°]?|baja|bajo|atico|primera|segunda|tercera|cuarta|quinta|sexta)\s*[-–]\s*(?:puerta\s*|letra\s*|vivienda\s*)?([a-z0-9]{1,4})\b",
        norm_joined,
    )
    if m_compact and m_compact.group(3) not in INVALID_VIVIENDA_TOKENS:
        result["portal"] = m_compact.group(1).upper()
        result["planta"] = m_compact.group(2).upper()
        result["vivienda"] = m_compact.group(3).upper()
    else:
        m_portal = re.search(r"\bportal\s*[:\-]?\s*([0-9a-z]+)", norm_joined)
        if m_portal:
            result["portal"] = m_portal.group(1).upper()

        m_esc = re.search(r"\besc(?:alera)?\.?\s*[:\-]?\s*([0-9a-z]+)", norm_joined)
        if m_esc:
            result["escalera"] = m_esc.group(1).upper()

        m_planta = re.search(
            r"\bplanta\s*[:\-]?\s*(baja|bajo|primera|segunda|tercera|cuarta|quinta|sexta|atico|[0-9]+[ªº°]?)",
            norm_joined,
        )
        if m_planta:
            result["planta"] = m_planta.group(1).upper()

        # Priorizar 'puerta' y 'letra' antes que 'vivienda', descartando conectores como 'y' o 'de'
        for is_vivienda_pat, pattern in (
            (False, r"\b(?:puerta|pta\.?|letra)\s*[:\-]?\s*([a-z0-9]{1,4})\b"),
            (True, r"\bvivienda\s*[:\-]?\s*([a-z0-9]{1,4})\b"),
        ):
            found_viv = None
            for m_cand in re.finditer(pattern, norm_joined):
                tok = m_cand.group(1).strip().lower()
                if tok in INVALID_VIVIENDA_TOKENS:
                    continue
                # En "vivienda a estrenar" (seguido de palabra >= 3 letras en minúscula en frase), no tomar 'a'
                if is_vivienda_pat and tok == "a":
                    after = norm_joined[m_cand.end() : m_cand.end() + 14].lstrip()
                    if re.match(r"^[a-z]{3,}", after) and not re.match(r"^(?:sup|superficie|total|planta|portal|esc)\b", after):
                        continue
                found_viv = tok.upper()
                break
            if found_viv:
                result["vivienda"] = found_viv
                break

    # Fecha / edición
    m_ed = re.search(r"(?:n[º°.]?\s*edici[oó]n|edici[oó]n)\s*[:\-]?\s*([^\n|]+)", joined, flags=re.IGNORECASE)
    m_fecha = re.search(r"fecha\s*[:\-]?\s*([^\n|]+)", joined, flags=re.IGNORECASE)
    fecha_parts = []
    if m_ed:
        fecha_parts.append(m_ed.group(1).strip())
    if m_fecha:
        fecha_parts.append(m_fecha.group(1).strip())
    if fecha_parts:
        result["fecha_edicion"] = " - ".join(fecha_parts)

    # Extraer filas de tabla Markdown o líneas "Nombre | 12.34 m²" / "Nombre 12.34 m²"
    notas: list[str] = []
    terraza_by_key: dict[str, float] = {}
    for raw_line in lines:
        # Limpiar pipes de tabla markdown
        clean_line = raw_line.strip("|").strip()
        if set(clean_line.replace("|", "").replace("-", "").replace(":", "").strip()) == set():
            continue

        # Buscar valor en m² al final de la línea
        m_val = re.search(r"(.+?)(?:\||\s{1,})([\d]+[.,][\d]+)\s*m[²2]?\s*$", clean_line, flags=re.IGNORECASE)
        if not m_val:
            continue
        label = m_val.group(1).replace("|", " ").strip(" :-*")
        val = _parse_float(m_val.group(2))
        if not label or val is None:
            continue

        norm_lbl = _normalize_text(label)
        if "1/2" in norm_lbl or "50%" in norm_lbl or "comput" in norm_lbl:
            note = f"{label}: {val} m²"
            if note not in notas:
                notas.append(note)
            continue
        if ("terraza" in norm_lbl or "jardin" in norm_lbl or "patio" in norm_lbl) and "construid" in norm_lbl:
            note = f"{label}: {val} m²"
            if note not in notas:
                notas.append(note)
            continue
        if "total" in norm_lbl and "construid" in norm_lbl:
            result["superficie_construida_m2"] = val
            continue
        if "superficie construida" in norm_lbl or "sup. construida" in norm_lbl:
            if any(k in norm_lbl for k in ("cerrada", "con comunes", "zonas comunes", "elementos comunes", "p.p.", "ppzc")):
                note = f"{label}: {val} m²"
                if note not in notas:
                    notas.append(note)
                if result["superficie_construida_m2"] is None:
                    result["superficie_construida_m2"] = val
            else:
                result["superficie_construida_m2"] = val
            continue
        if (
            ("total" in norm_lbl and "util" in norm_lbl)
            or "superficie util de vivienda" in norm_lbl
            or "superficie util interior" in norm_lbl
            or "sup. util interior" in norm_lbl
        ):
            result["superficie_util_m2"] = val
            continue
        if "espacios exteriores" in norm_lbl or "superficie util de espacios" in norm_lbl:
            result["superficie_terrazas_m2"] = val
            continue
        if "terraza" in norm_lbl or "jardin" in norm_lbl or "patio" in norm_lbl:
            terraza_by_key[norm_lbl] = val
            result["estancias"][label] = val
            continue
        if any(skip in norm_lbl for skip in ("sup. util", "cuadro", "vivienda")):
            continue

        result["estancias"][label] = val

    if result["superficie_terrazas_m2"] is None and terraza_by_key:
        result["superficie_terrazas_m2"] = round(sum(terraza_by_key.values()), 2)
    if notas:
        result["notas_superficie"] = "; ".join(notas)

    return result


def extract_plan_data(
    image_path: Path,
    output_dir: Optional[Path] = None,
    ocr_engine: Optional[RapidOCR] = None,
    glm_backend: Optional[GlmOcrBackend] = None,
    logger: Optional[logging.Logger] = None,
) -> Path:
    """
    Ejecuta el pipeline completo sobre un plano individual y guarda:
      - `<output_dir>/<stem>_superficies.png`
      - `<output_dir>/<stem>_portal.png`
      - `<output_dir>/<stem>_datos.json`
    """
    log = logger or logging.getLogger("extraer_planos_glm")
    if output_dir is None:
        output_dir = image_path.parent / "salida_ocr"
    output_dir.mkdir(parents=True, exist_ok=True)

    owns_backend = glm_backend is None
    if ocr_engine is None:
        ocr_engine = RapidOCR()
    if glm_backend is None:
        glm_backend = GlmOcrBackend(log)

    t_start = time.perf_counter()
    log.info("Iniciando OCR para plano: %s", image_path.name)

    try:
        # 1. Cargar y reescalar 2x con Lanczos en memoria
        img_orig = Image.open(image_path).convert("RGB")
        img_2x = img_orig.resize(
            (img_orig.width * 2, img_orig.height * 2),
            Image.Resampling.LANCZOS,
        )

        # 2. Detección de cajas con RapidOCR + clustering + recortes con margen 25 px
        zone_info = detect_and_crop_zones(
            img_orig=img_orig,
            img_2x=img_2x,
            ocr_engine=ocr_engine,
            output_dir=output_dir,
            image_stem=image_path.stem,
            logger=log,
        )
        crops: dict[str, Path] = zone_info["crops"]
        header_texts: list[str] = zone_info["header_texts"]
        portal_covered_by_sup: bool = bool(zone_info.get("portal_covered_by_sup", False))

        # 3. Inferencia con GLM-OCR en local (temperatura 0) sobre los recortes generados
        t_infer = time.perf_counter()
        ocr_sections: list[str] = []
        if "portal" in crops:
            if portal_covered_by_sup:
                log.info("  Recorte portal ya incluido dentro de superficies; se omite llamada duplicada a GLM-OCR.")
            else:
                portal_img = Image.open(crops["portal"]).convert("RGB")
                log.info(
                    "  Ejecutando GLM-OCR (CPU) sobre 'portal' (%dx%d)...",
                    portal_img.width,
                    portal_img.height,
                )
                t_call = time.perf_counter()
                portal_txt = glm_backend.query_images([portal_img], prompt="Text Recognition:", max_tokens=512)
                log.info("  GLM-OCR 'portal' completado en %.1fs.", time.perf_counter() - t_call)
                ocr_sections.append(portal_txt)
        if "superficies" in crops:
            sup_img = Image.open(crops["superficies"]).convert("RGB")
            log.info(
                "  Ejecutando GLM-OCR (CPU) sobre 'superficies' (%dx%d)...",
                sup_img.width,
                sup_img.height,
            )
            t_call = time.perf_counter()
            sup_txt = glm_backend.query_images([sup_img], prompt="Text Recognition:", max_tokens=1024)
            log.info("  GLM-OCR 'superficies' completado en %.1fs.", time.perf_counter() - t_call)
            ocr_sections.append(sup_txt)
        if not ocr_sections:
            log.info(
                "  Ejecutando GLM-OCR (CPU) sobre plano completo (%dx%d)...",
                img_2x.width,
                img_2x.height,
            )
            t_call = time.perf_counter()
            full_txt = glm_backend.query_images([img_2x], prompt="Text Recognition:", max_tokens=1024)
            log.info("  GLM-OCR plano completo completado en %.1fs.", time.perf_counter() - t_call)
            ocr_sections.append(full_txt)
        infer_secs = time.perf_counter() - t_infer

        combined_ocr = "\n".join(s for s in ocr_sections if s)
        parsed = _parse_json_response(combined_ocr)
        if parsed is not None:
            structured = _normalize_schema(parsed)
        else:
            structured = _parse_ocr_text_fallback(combined_ocr, header_texts)

        # Guardar JSON resultante
        json_path = output_dir / f"{image_path.stem}_datos.json"
        json_path.write_text(
            json.dumps(structured, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )

        # Renombrar imagen original, recortes y JSON con el código (ej. 3-1A)
        _, json_path = rename_plan_outputs(
            image_path=image_path,
            output_dir=output_dir,
            json_path=json_path,
            data=structured,
            logger=log,
        )

        total_secs = time.perf_counter() - t_start
        log.info(
            "  OCR completado -> %s | Inferencia GLM-OCR: %.2fs (total: %.2fs)",
            json_path.name,
            infer_secs,
            total_secs,
        )
        return json_path
    finally:
        if owns_backend:
            glm_backend.close()


def procesar_planos_carpeta(
    carpeta_vivienda: Path,
    logger: Optional[logging.Logger] = None,
    force: bool = False,
) -> list[Path]:
    """
    Procesa todos los planos de imagen dentro de `carpeta_vivienda`, guardando los
    recortes y `<plano>_datos.json` en `carpeta_vivienda/salida_ocr/`.
    Si un `<plano>_datos.json` ya existe y `force=False`, lo omite para no repetir inferencia.
    """
    log = logger or logging.getLogger("extraer_planos_glm")
    plan_files = sorted(
        [
            p
            for p in carpeta_vivienda.iterdir()
            if p.is_file() and p.suffix.lower() in IMAGE_EXTENSIONS
        ],
        key=lambda p: p.name.lower(),
    )

    if not plan_files:
        log.info("No hay imágenes de planos en %s para ejecutar OCR.", carpeta_vivienda)
        return []

    output_dir = carpeta_vivienda / "salida_ocr"
    pending: list[Path] = []
    results: list[Path] = []

    for plan_file in plan_files:
        expected_json = output_dir / f"{plan_file.stem}_datos.json"
        if expected_json.is_file() and expected_json.stat().st_size > 0 and not force:
            # Si ya tiene JSON pero aún conserva el nombre temporal `plano_XX_...`, renombrar ahora
            try:
                existing_data = json.loads(expected_json.read_text(encoding="utf-8"))
                if isinstance(existing_data, dict):
                    _, expected_json = rename_plan_outputs(
                        image_path=plan_file,
                        output_dir=output_dir,
                        json_path=expected_json,
                        data=existing_data,
                        logger=log,
                    )
            except (OSError, json.JSONDecodeError):
                pass
            log.info("OCR ya existente (sin cambios): %s", expected_json.name)
            results.append(expected_json)
        else:
            pending.append(plan_file)

    if not pending:
        return results

    ocr_engine = RapidOCR()
    glm_backend = GlmOcrBackend(log)
    try:
        glm_backend.start()
        for plan_file in pending:
            json_path = extract_plan_data(
                image_path=plan_file,
                output_dir=output_dir,
                ocr_engine=ocr_engine,
                glm_backend=glm_backend,
                logger=log,
            )
            results.append(json_path)
    finally:
        glm_backend.close()

    return results


def _setup_cli_logger() -> logging.Logger:
    logger = logging.getLogger("extraer_planos_glm")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    ch = logging.StreamHandler(sys.stdout)
    ch.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", datefmt="%H:%M:%S"))
    logger.addHandler(ch)
    return logger


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Extrae datos estructurados en JSON y recortes clave de planos inmobiliarios usando RapidOCR + GLM-OCR (100% CPU)."
    )
    parser.add_argument(
        "imagenes",
        nargs="+",
        type=Path,
        help="Ruta(s) a las imágenes de planos (.jpg, .png, .webp).",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=None,
        help="Carpeta de salida (por defecto: <carpeta_imagen>/salida_ocr).",
    )
    args = parser.parse_args()
    logger = _setup_cli_logger()

    valid_images = [p for p in args.imagenes if p.is_file()]
    if not valid_images:
        logger.error("No se encontró ninguna imagen válida en los argumentos.")
        return 1

    ocr_engine = RapidOCR()
    glm_backend = GlmOcrBackend(logger)
    try:
        glm_backend.start()
        for img_path in valid_images:
            extract_plan_data(
                image_path=img_path,
                output_dir=args.output_dir,
                ocr_engine=ocr_engine,
                glm_backend=glm_backend,
                logger=logger,
            )
    finally:
        glm_backend.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
