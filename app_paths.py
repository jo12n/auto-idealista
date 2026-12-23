"""
Gestión centralizada de rutas, configuración (`config.json` y `.env`) y plantilla Excel,
compatible tanto con ejecución desde código fuente como con el instalador portable Windows.
"""

from __future__ import annotations

import json
import os
import shutil
import sys
from pathlib import Path
from typing import Any, Optional

from dotenv import dotenv_values
from openpyxl import load_workbook


def is_frozen() -> bool:
    """Devuelve True cuando se ejecuta desde un ejecutable compilado (PyInstaller)."""
    return bool(getattr(sys, "frozen", False))


def get_app_dir() -> Path:
    """
    Devuelve la carpeta raíz de la aplicación:
      - Si corre compilada (`AutoIdealista.exe`): carpeta donde reside el `.exe`.
      - Si corre desde `.py` (incluyendo Python portable): carpeta donde reside este archivo.
    """
    if is_frozen():
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


BASE_DIR = get_app_dir()
ENV_FILE = BASE_DIR / ".env"
CONFIG_FILE = BASE_DIR / "config.json"
MODELS_DIR = BASE_DIR / "models"
LLAMA_BIN_DIR = BASE_DIR / "llama_cpp_bin"
INPUT_DIR = BASE_DIR / "html_entrada"
LOGS_DIR = BASE_DIR / "logs"

PLANO_SOLO_FOLDER_NAME = "plano-solo"
PLANO_IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp"}

DEFAULT_EXCEL_FILENAME = "PLURIFAMILIARES - ESTUDIO DE MERCADO 2025.xlsx"
DEFAULT_ESTUDIO_EXCEL = BASE_DIR / DEFAULT_EXCEL_FILENAME
TEMPLATE_EXCEL_PATH = BASE_DIR / "plantilla" / DEFAULT_EXCEL_FILENAME
GUIDE_PDF_FILENAME = "Guia_AutoIdealista.pdf"
GUIDE_PDF_PATH = BASE_DIR / GUIDE_PDF_FILENAME

REQUIRED_ESTUDIO_SHEETS = ("PROMOCIONES", "APT INFO", "HISTORIAL PRECIOS")


def load_app_config(config_file: Path = CONFIG_FILE) -> dict[str, Any]:
    if not config_file.is_file():
        return {}
    try:
        data = json.loads(config_file.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, json.JSONDecodeError):
        return {}


def save_app_config(updates: dict[str, Any], config_file: Path = CONFIG_FILE) -> dict[str, Any]:
    cfg = load_app_config(config_file)
    cfg.update(updates)
    config_file.parent.mkdir(parents=True, exist_ok=True)
    config_file.write_text(
        json.dumps(cfg, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return cfg


def validate_estudio_excel(path: Path) -> tuple[bool, str]:
    """Comprueba que `path` es un `.xlsx` válido con las hojas PROMOCIONES, APT INFO e HISTORIAL PRECIOS."""
    if not path.is_file():
        return False, f"No existe el archivo: {path}"
    if path.suffix.lower() != ".xlsx":
        return False, "El archivo seleccionado debe tener extensión .xlsx."
    try:
        wb = load_workbook(path, data_only=True, read_only=True)
        sheets = set(wb.sheetnames)
        wb.close()
    except Exception as exc:
        return False, f"No se pudo abrir el Excel: {exc}"

    missing = [s for s in REQUIRED_ESTUDIO_SHEETS if s not in sheets]
    if missing:
        return (
            False,
            f"Al Excel le faltan las hojas requeridas: {', '.join(missing)}.",
        )
    return True, ""


def get_template_excel_source() -> Optional[Path]:
    """Devuelve la mejor fuente disponible para crear una copia limpia del Excel base."""
    for candidate in (TEMPLATE_EXCEL_PATH, DEFAULT_ESTUDIO_EXCEL):
        if candidate.is_file():
            return candidate
    return None


def create_default_excel_copy(
    dest_path: Optional[Path] = None,
    config_file: Path = CONFIG_FILE,
) -> Path:
    """
    Crea una copia del Excel de estudio de mercado en `dest_path` (por defecto
    `<BASE_DIR>/PLURIFAMILIARES - ESTUDIO DE MERCADO 2025.xlsx`) desde la plantilla
    incluida en el instalador y guarda esa ruta en `config.json`.
    """
    target = dest_path or DEFAULT_ESTUDIO_EXCEL
    src = get_template_excel_source()
    if src is None:
        raise FileNotFoundError(
            f"No se encontró la plantilla del Excel base ({TEMPLATE_EXCEL_PATH}) para crear una copia."
        )

    target.parent.mkdir(parents=True, exist_ok=True)
    if src.resolve() != target.resolve():
        shutil.copy2(src, target)

    set_configured_excel_path(target, config_file=config_file)
    return target


def get_configured_excel_path(config_file: Path = CONFIG_FILE) -> Path:
    """
    Devuelve la ruta configurada del Excel de estudio de mercado:
      1. `excel_path` guardado en `config.json` (si se configuró).
      2. `BASE_DIR / PLURIFAMILIARES - ESTUDIO DE MERCADO 2025.xlsx` por defecto.
    """
    cfg = load_app_config(config_file)
    raw = str(cfg.get("excel_path") or "").strip()
    if raw:
        return Path(raw)
    return DEFAULT_ESTUDIO_EXCEL


def set_configured_excel_path(excel_path: Path, config_file: Path = CONFIG_FILE) -> Path:
    resolved = excel_path.resolve()
    save_app_config({"excel_path": str(resolved)}, config_file=config_file)
    return resolved


def get_configured_input_dir(config_file: Path = CONFIG_FILE) -> Path:
    """
    Devuelve la carpeta raíz donde viven las carpetas de Zonas y Promociones:
      1. `input_dir` guardado en `config.json` (en equipos instalados:
         `<Escritorio>\\promociones auto-idealista`).
      2. `BASE_DIR / html_entrada` por defecto en desarrollo.
    """
    cfg = load_app_config(config_file)
    raw = str(cfg.get("input_dir") or "").strip()
    if raw:
        return Path(raw)
    return INPUT_DIR


def set_configured_input_dir(input_dir: Path, config_file: Path = CONFIG_FILE) -> Path:
    resolved = input_dir.resolve()
    resolved.mkdir(parents=True, exist_ok=True)
    save_app_config({"input_dir": str(resolved)}, config_file=config_file)
    return resolved


def has_promociones_content(folder: Path) -> bool:
    """Devuelve True si `folder` existe y contiene alguna subcarpeta o archivo."""
    if not folder.is_dir():
        return False
    try:
        return any(folder.iterdir())
    except OSError:
        return False


def _is_subpath(child: Path, parent: Path) -> bool:
    try:
        child.resolve().relative_to(parent.resolve())
        return True
    except ValueError:
        return False


def validate_input_dir_change(
    new_dir: Path,
    old_dir: Optional[Path] = None,
    move_contents: bool = False,
) -> tuple[bool, str]:
    """Valida que `new_dir` sea una carpeta válida y segura para guardar las promociones."""
    if not str(new_dir).strip():
        return False, "Debes seleccionar una carpeta válida."
    if new_dir.exists() and not new_dir.is_dir():
        return False, f"La ruta indicada es un archivo, no una carpeta:\n{new_dir}"

    if move_contents and old_dir is not None and old_dir.is_dir():
        old_res = old_dir.resolve()
        new_res = new_dir.resolve()
        if new_res != old_res and _is_subpath(new_res, old_res):
            return (
                False,
                "No se pueden mover las carpetas a una subcarpeta dentro de la ubicación actual.\n"
                "Elige una carpeta independiente o desmarca la opción de mover archivos.",
            )
    return True, ""


def _merge_move_tree(src: Path, dst: Path) -> tuple[int, int]:
    """
    Mueve recursivamente el contenido de `src` dentro de `dst`, fusionando carpetas
    existentes sin sobrescribir archivos que ya existan en `dst`.
    Devuelve `(elementos_movidos, archivos_omitidos_por_existir)`.
    """
    moved = 0
    skipped = 0
    dst.mkdir(parents=True, exist_ok=True)

    for item in list(src.iterdir()):
        target = dst / item.name
        if item.is_dir():
            if not target.exists():
                shutil.move(str(item), str(target))
                moved += 1
            elif target.is_dir():
                m_sub, s_sub = _merge_move_tree(item, target)
                moved += m_sub
                skipped += s_sub
                try:
                    if not any(item.iterdir()):
                        item.rmdir()
                except OSError:
                    pass
            else:
                skipped += 1
        else:
            if target.exists():
                skipped += 1
            else:
                shutil.move(str(item), str(target))
                moved += 1
    return moved, skipped


def move_promociones_contents(src_dir: Path, dst_dir: Path) -> tuple[int, int]:
    """
    Mueve las carpetas de zonas/promociones y archivos existentes desde `src_dir`
    hacia `dst_dir` de forma segura (fusionando subcarpetas sin sobrescribir archivos).
    Devuelve `(elementos_movidos, archivos_omitidos)`.
    """
    ok, err = validate_input_dir_change(dst_dir, old_dir=src_dir, move_contents=True)
    if not ok:
        raise ValueError(err)

    src_res = src_dir.resolve()
    dst_res = dst_dir.resolve()
    if src_res == dst_res or not src_res.is_dir():
        dst_res.mkdir(parents=True, exist_ok=True)
        return 0, 0

    return _merge_move_tree(src_res, dst_res)


def read_gemini_api_key(env_file: Path = ENV_FILE) -> str:
    """Lee `GEMINI_API_KEY` desde `.env` o desde las variables de entorno."""
    if env_file.is_file():
        val = (dotenv_values(env_file).get("GEMINI_API_KEY") or "").strip()
        if val:
            return val
    return (os.getenv("GEMINI_API_KEY") or "").strip()


def save_gemini_api_key(api_key: str, env_file: Path = ENV_FILE) -> None:
    """Guarda o actualiza `GEMINI_API_KEY` en `.env` conservando el resto de variables."""
    cleaned = api_key.strip()
    lines: list[str] = []
    if env_file.is_file():
        lines = env_file.read_text(encoding="utf-8", errors="replace").splitlines()

    updated = False
    out_lines: list[str] = []
    for line in lines:
        stripped = line.strip()
        if stripped.startswith("GEMINI_API_KEY="):
            out_lines.append(f"GEMINI_API_KEY={cleaned}")
            updated = True
        else:
            out_lines.append(line)

    if not updated:
        if out_lines and out_lines[-1].strip():
            out_lines.append("")
        out_lines.append(f"GEMINI_API_KEY={cleaned}")

    env_file.parent.mkdir(parents=True, exist_ok=True)
    env_file.write_text("\n".join(out_lines) + "\n", encoding="utf-8")
    os.environ["GEMINI_API_KEY"] = cleaned


def mask_api_key(api_key: str) -> str:
    s = api_key.strip()
    if not s:
        return "(sin configurar)"
    if len(s) <= 10:
        return "*" * len(s)
    return f"{s[:6]}...{s[-4:]}"
