"""
Pipeline dedicado para analizar viviendas que únicamente disponen de un plano
(sin anuncio HTML de Idealista ni precio), ubicadas dentro de la subcarpeta
`plano-solo/` de cada promoción (`html_entrada/<ZONA>/<PROMOCIÓN>/plano-solo/`).

Flujo completo por carpeta `plano-solo/`:
  1. OCR local 100 % CPU (`extraer_planos_glm.py`) sobre cada imagen de plano
     (`.jpg`, `.jpeg`, `.png`, `.webp`), generando `salida_ocr/<codigo>_datos.json`
     y renombrando las imágenes y recortes al código `<portal>-<planta><vivienda>`.
  2. Estructuración con Gemini usando un prompt y `response_schema` paralelos
     específicos para solo-plano (sin anuncio ni precio), generando
     `salida_gemini/<codigo>_gemini.json` con `"PRECIO BRUTO": "NONE"` y cualquier
     campo no presente en el plano como `"NONE"` (celda vacía en Excel).
  3. Volcado en el Excel de Estudio de Mercado (`APT INFO`), rellenando únicamente
     los datos disponibles del plano, dejando vacíos los campos faltantes y SIN
     escribir nada en `HISTORIAL PRECIOS`.

Uso independiente:
    # Procesar la carpeta plano-solo de una promoción concreta (o la carpeta plano-solo directamente):
    python procesar_plano_solo.py "html_entrada/ARIZA/INBISA ARCO DE LADRILLO/plano-solo"
    python procesar_plano_solo.py "html_entrada/ARIZA/INBISA ARCO DE LADRILLO"

    # Procesar todas las carpetas plano-solo con imágenes dentro de html_entrada/:
    python procesar_plano_solo.py --all
"""

from __future__ import annotations

import argparse
import json
import logging
import sys
import time
from pathlib import Path
from typing import Any, Callable, Optional

from google import genai
from google.genai import types

from app_paths import (
    BASE_DIR,
    LOGS_DIR,
    PLANO_SOLO_FOLDER_NAME,
    get_configured_excel_path,
    get_configured_input_dir,
)
from estructurar_vivienda_gemini import (
    GeminiModelNotFoundError,
    RETRY_INITIAL_DELAY_SECONDS,
    RETRY_MAX_TOTAL_WAIT_SECONDS,
    THINKING_LEVEL,
    _is_missing,
    _is_model_not_found_error,
    _is_retryable_gemini_error,
    _normalize_altura,
    _normalize_float_or_none,
    _normalize_int_or_none,
    _normalize_portal,
    get_api_key,
    get_current_model_name,
    update_model_name_in_code,
)
from exportar_estudio_mercado import (
    export_viviendas_to_estudio_mercado,
    resolve_promocion_for_html,
)
from extraer_planos_glm import IMAGE_EXTENSIONS, procesar_planos_carpeta
from interfaz_promociones import (
    PromocionInfo,
    load_catalog_from_excel,
    prompt_model_not_found_standalone,
)

EXCEL_FALLBACK_PATH = BASE_DIR / "obra_nueva.xlsx"
EXCEL_FALLBACK_SHEET = "APT INFO"

# =============================================================================
# SCHEMA Y PROMPT PARALELO ESPECÍFICO PARA VIVIENDAS SOLO-PLANO (SIN PRECIO)
# =============================================================================
PLANO_SOLO_SCHEMA_KEYS = (
    "PORTAL",
    "ALTURA",
    "LETRA",
    "HAB",
    "GARAJES",
    "SUP_CONST_COMUNES",
    "SUP_CONST",
    "SUP_ÚTIL_VIV",
    "SUP_ÚTIL_TERR_JARD",
    "DUPLEX",
)

PLANO_SOLO_OUTPUT_KEYS = (
    "PORTAL",
    "ALTURA",
    "LETRA",
    "HAB",
    "GARAJES",
    "SUP_CONST_COMUNES",
    "SUP_CONST",
    "SUP_ÚTIL_VIV",
    "SUP_ÚTIL_TERR_JARD",
    "PRECIO BRUTO",
    "DUPLEX",
)

PLANO_SOLO_RESPONSE_SCHEMA = types.Schema(
    type=types.Type.OBJECT,
    properties={
        "PORTAL": types.Schema(
            type=types.Type.STRING,
            nullable=True,
            description=(
                "Número o código de portal sin ceros a la izquierda (ej. '7' en vez de '07'); "
                "puede incluir letras (ej. '3A', 'B'). Usa null si no aparece en el plano."
            ),
        ),
        "ALTURA": types.Schema(
            type=types.Type.STRING,
            nullable=True,
            description=(
                "Planta de la vivienda en número (ej. '1', '2', '3'), salvo 'BAJO' o 'ÁTICO'. "
                "Si es ático y aparece la altura, formato 'ÁTICO (4)'. Usa null si no aparece en el plano."
            ),
        ),
        "LETRA": types.Schema(
            type=types.Type.STRING,
            nullable=True,
            description=(
                "Letra o identificador de la vivienda dentro de la planta (ej. 'A', 'E'). "
                "Usa null si no aparece en el plano."
            ),
        ),
        "HAB": types.Schema(
            type=types.Type.INTEGER,
            nullable=True,
            description=(
                "Número de habitaciones/dormitorios SOLO si aparece explícitamente en el plano o "
                "se deduce con claridad contando los dormitorios listados en 'estancias'. "
                "Usa null si no hay información suficiente."
            ),
        ),
        "GARAJES": types.Schema(
            type=types.Type.INTEGER,
            nullable=True,
            description=(
                "Número de plazas de garaje SOLO si el plano menciona explícitamente garaje/plaza "
                "de aparcamiento. Si no se menciona en el plano, devuelve SIEMPRE null."
            ),
        ),
        "SUP_CONST_COMUNES": types.Schema(
            type=types.Type.NUMBER,
            nullable=True,
            description=(
                "Superficie construida de la vivienda incluyendo parte proporcional de zonas/elementos "
                "comunes en m², SOLO si aparece explícitamente ese dato concreto en el plano "
                "(ej. 'Superficie construida con comunes', 'con p.p. elementos comunes', 'con zonas comunes'). "
                "Si no aparece explícitamente, devuelve null (NO lo calcules ni estimes)."
            ),
        ),
        "SUP_CONST": types.Schema(
            type=types.Type.NUMBER,
            nullable=True,
            description="Superficie construida total de la vivienda en m² si figura en el plano. Usa null si no aparece.",
        ),
        "SUP_ÚTIL_VIV": types.Schema(
            type=types.Type.NUMBER,
            nullable=True,
            description="Superficie útil interior de la vivienda en m² si figura en el plano. Usa null si no aparece.",
        ),
        "SUP_ÚTIL_TERR_JARD": types.Schema(
            type=types.Type.NUMBER,
            nullable=True,
            description=(
                "Superficie útil total real de terrazas, patios y jardines en m² tras sumar todas las "
                "terrazas y/o jardines que aparezcan en el plano (no la computada al 50%). "
                "Usa null si no hay dato."
            ),
        ),
        "DUPLEX": types.Schema(
            type=types.Type.INTEGER,
            nullable=True,
            description=(
                "1 si el plano indica explícitamente que la vivienda es un dúplex/duplex (o muestra dos "
                "plantas de la misma vivienda dúplex); 0 si es una vivienda normal en una sola planta; "
                "null si no se puede determinar."
            ),
        ),
    },
    required=list(PLANO_SOLO_SCHEMA_KEYS),
)

SYSTEM_PROMPT_PLANO_SOLO = """Eres un analista inmobiliario especializado en extraer y normalizar datos de viviendas de obra nueva en España a partir EXCLUSIVAMENTE del OCR de un plano de vivienda.

Recibirás una ÚNICA fuente:
- Un archivo `.json` generado por OCR a partir del plano de una vivienda concreta (NO existe anuncio de Idealista, NO existe texto comercial y NO existe precio).

Debes devolver los datos estrictamente conforme al `response_schema` siguiendo estas reglas:
- SOLO DATOS DEL PLANO: Extrae únicamente lo que figure en el JSON OCR del plano. Cualquier campo que no aparezca en el plano DEBE devolverse como `null` (para que quede vacío en el Excel).
- `PORTAL`: Número o código de portal. Si tiene ceros a la izquierda elimínalos (ej. "07" -> "7"). Puede contener letras (ej. "2B", "A"). Si no aparece, devuelve null.
- `ALTURA`: Devuelve solo el número de planta (ej. "1", "2", "3"; convierte "PRIMERA" -> "1", "2ª planta" -> "2", etc.), SALVO si es planta baja ("BAJO") o ático. Si es ático y aparece la planta, escribe exactamente "ÁTICO (N)" con espacio antes del paréntesis (ej. "ÁTICO (4)"); si no aparece el número, escribe "ÁTICO". Si no aparece, devuelve null.
- `LETRA`: Letra o identificador de la vivienda (ej. "A", "E"). Si no aparece, devuelve null.
- `HAB`: Número entero de habitaciones/dormitorios. Puedes contarlo a partir de las `estancias` del plano si aparecen listados los dormitorios (p. ej. "Dormitorio principal", "Dormitorio 2", "Dormitorio 3" -> 3; NO cuentes salón, cocina, baños, aseos, distribuidor, vestíbulo, lavadero, vestidor ni terrazas). Si en el plano no aparece el desglose de estancias ni el número de dormitorios, devuelve null.
- `GARAJES`: Número entero de plazas de garaje ÚNICAMENTE si el propio plano menciona explícitamente plaza(s) de garaje. En planos de vivienda suele no aparecer: si no aparece, devuelve SIEMPRE null (no asumas 1).
- `SUP_CONST_COMUNES`: Superficie construida con parte proporcional de zonas/elementos comunes en m² (número decimal), ÚNICAMENTE cuando figure de forma explícita ese dato concreto (ej. "Superficie construida con comunes: 121.33 m²", "con p.p. zonas comunes", "con p.p. elementos comunes"). Si no figura explícitamente, devuelve null (nunca lo estimes ni lo multipliques).
- `SUP_CONST`: Superficie construida de la vivienda en m² (número decimal). Si no aparece, devuelve null.
- `SUP_ÚTIL_VIV`: Superficie útil interior de la vivienda en m² (número decimal). Si no aparece, devuelve null.
- `SUP_ÚTIL_TERR_JARD`: Suma de la superficie útil real de todas las terrazas, jardines y patios en m² (número decimal). Por ejemplo, si hay "Terraza delantera: 7.98" y "Terraza trasera: 27.39", devuelve 35.37. Usa siempre superficie útil real (no la computada al 50%). Si no aparece ninguna terraza ni jardín, devuelve null.
- `DUPLEX`: Devuelve 1 si en el JSON del plano se menciona que es un dúplex/duplex (o claramente consta de planta baja y planta alta como vivienda dúplex); devuelve 0 si es una vivienda en una planta habitual; devuelve null si no hay ningún indicio.
- NO INVENTES ningún dato que no figure en el JSON OCR del plano."""


def setup_logging() -> logging.Logger:
    LOGS_DIR.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("procesar_plano_solo")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S")

    fh = logging.FileHandler(LOGS_DIR / "procesar_plano_solo.log", encoding="utf-8")
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    if sys.stdout is not None:
        ch = logging.StreamHandler(sys.stdout)
        ch.setFormatter(fmt)
        logger.addHandler(ch)
    return logger


def list_plano_solo_files(promo_or_plano_dir: Path) -> list[Path]:
    """
    Devuelve las imágenes de planos existentes dentro de `plano-solo/`.
    Acepta tanto la carpeta de la promoción (`.../<PROMOCIÓN>`) como directamente
    la carpeta `.../<PROMOCIÓN>/plano-solo`.
    """
    target = (
        promo_or_plano_dir
        if promo_or_plano_dir.name.lower() == PLANO_SOLO_FOLDER_NAME.lower()
        else promo_or_plano_dir / PLANO_SOLO_FOLDER_NAME
    )
    if not target.is_dir():
        return []
    return sorted(
        [
            p
            for p in target.iterdir()
            if p.is_file() and p.suffix.lower() in IMAGE_EXTENSIONS
        ],
        key=lambda p: p.name.lower(),
    )


def _normalize_duplex_or_none(value: Any) -> Any:
    if _is_missing(value):
        return "NONE"
    try:
        return 1 if int(round(float(value))) == 1 else 0
    except (TypeError, ValueError):
        return "NONE"


def normalize_plano_solo_record(raw: dict[str, Any]) -> dict[str, Any]:
    """
    Normaliza el JSON devuelto por Gemini para el flujo solo-plano:
      - `PRECIO BRUTO` queda SIEMPRE en `"NONE"` (nunca se rellena precio).
      - Cualquier campo faltante queda en `"NONE"` (celda vacía en Excel).
    """
    letra = raw.get("LETRA")
    letra_norm = "NONE" if _is_missing(letra) else str(letra).strip().upper()

    return {
        "PORTAL": _normalize_portal(raw.get("PORTAL")),
        "ALTURA": _normalize_altura(raw.get("ALTURA")),
        "LETRA": letra_norm,
        "HAB": _normalize_int_or_none(raw.get("HAB")),
        "GARAJES": _normalize_int_or_none(raw.get("GARAJES")),
        "SUP_CONST_COMUNES": _normalize_float_or_none(raw.get("SUP_CONST_COMUNES")),
        "SUP_CONST": _normalize_float_or_none(raw.get("SUP_CONST")),
        "SUP_ÚTIL_VIV": _normalize_float_or_none(raw.get("SUP_ÚTIL_VIV")),
        "SUP_ÚTIL_TERR_JARD": _normalize_float_or_none(raw.get("SUP_ÚTIL_TERR_JARD")),
        "PRECIO BRUTO": "NONE",
        "DUPLEX": _normalize_duplex_or_none(raw.get("DUPLEX")),
    }


def build_plano_solo_user_prompt(json_path: Path, json_text: str) -> str:
    return (
        f"### JSON OCR del plano ({json_path.name})\n"
        f"{json_text.strip()}\n\n"
        "Extrae únicamente los campos presentes en este plano respetando el schema JSON configurado. "
        "Deja en null todos los campos que no figuren en el plano."
    )


def _derive_output_json_name(input_json: Path) -> str:
    stem = input_json.stem
    if stem.endswith("_datos"):
        stem = stem[: -len("_datos")]
    return f"{stem}_gemini.json"


def _is_complete_plano_solo_gemini_json(path: Path) -> bool:
    if not path.is_file() or path.stat().st_size == 0:
        return False
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return isinstance(data, dict) and all(k in data for k in PLANO_SOLO_OUTPUT_KEYS)
    except (OSError, json.JSONDecodeError):
        return False


def call_gemini_for_plano_solo(
    client: genai.Client,
    json_path: Path,
    model: Optional[str] = None,
    thinking_level: str = THINKING_LEVEL,
    logger: Optional[logging.Logger] = None,
    on_model_error: Optional[Callable[[str, str], Optional[str]]] = None,
) -> dict[str, Any]:
    log = logger or logging.getLogger("procesar_plano_solo")
    json_text = json_path.read_text(encoding="utf-8", errors="replace")

    user_prompt = build_plano_solo_user_prompt(json_path, json_text)
    config = types.GenerateContentConfig(
        system_instruction=SYSTEM_PROMPT_PLANO_SOLO,
        thinking_config=types.ThinkingConfig(thinking_level=thinking_level),
        response_mime_type="application/json",
        response_schema=PLANO_SOLO_RESPONSE_SCHEMA,
        temperature=0.0,
    )

    active_model = model or get_current_model_name()
    attempt = 0
    total_waited = 0.0
    delay = RETRY_INITIAL_DELAY_SECONDS

    while True:
        attempt += 1
        try:
            response = client.models.generate_content(
                model=active_model,
                contents=user_prompt,
                config=config,
            )
            break
        except Exception as exc:
            if _is_model_not_found_error(exc):
                detail = str(exc)
                log.error(
                    "El modelo de Google Gemini '%s' no existe o no está disponible: %s",
                    active_model,
                    detail,
                )
                if on_model_error is not None:
                    new_model = on_model_error(active_model, detail)
                    if new_model and new_model.strip():
                        active_model = update_model_name_in_code(new_model)
                        log.info(
                            "Modelo de Google actualizado en código a '%s'. Reintentando %s...",
                            active_model,
                            json_path.name,
                        )
                        attempt = 0
                        total_waited = 0.0
                        delay = RETRY_INITIAL_DELAY_SECONDS
                        continue
                raise GeminiModelNotFoundError(active_model, detail) from exc

            if not _is_retryable_gemini_error(exc):
                raise
            remaining = RETRY_MAX_TOTAL_WAIT_SECONDS - total_waited
            if remaining <= 0:
                log.error(
                    "Agotado el tiempo máximo de reintentos (%.0fs) para %s tras %d intento(s).",
                    RETRY_MAX_TOTAL_WAIT_SECONDS,
                    json_path.name,
                    attempt,
                )
                raise

            sleep_secs = min(delay, remaining)
            code = getattr(exc, "code", type(exc).__name__)
            log.warning(
                "Error temporal de Gemini (%s) en %s (plano-solo). Reintento #%d en %.0fs (espera acumulada: %.0fs / %.0fs)...",
                code,
                json_path.name,
                attempt,
                sleep_secs,
                total_waited + sleep_secs,
                RETRY_MAX_TOTAL_WAIT_SECONDS,
            )
            time.sleep(sleep_secs)
            total_waited += sleep_secs
            delay *= 2.0

    if not response.text:
        raise RuntimeError(f"La API de Gemini devolvió una respuesta vacía para {json_path.name}.")

    raw_data = json.loads(response.text)
    if not isinstance(raw_data, dict):
        raise RuntimeError(f"La respuesta de Gemini no es un objeto JSON válido: {response.text[:200]}")

    return normalize_plano_solo_record(raw_data)


def procesar_carpeta_gemini_plano_solo(
    plano_solo_dir: Path,
    logger: Optional[logging.Logger] = None,
    output_dir: Optional[Path] = None,
    model: Optional[str] = None,
    force: bool = False,
    on_model_error: Optional[Callable[[str, str], Optional[str]]] = None,
) -> list[Path]:
    """
    Envía a Gemini (usando el prompt paralelo solo-plano) todos los `*_datos.json`
    pendientes en `plano_solo_dir/salida_ocr/` y guarda `salida_gemini/<codigo>_gemini.json`.
    """
    log = logger or logging.getLogger("procesar_plano_solo")
    ocr_dir = plano_solo_dir / "salida_ocr"
    if not ocr_dir.is_dir():
        log.warning("No existe %s; se omite el paso de Gemini (plano-solo).", ocr_dir)
        return []

    json_files = sorted(
        [
            p
            for p in ocr_dir.glob("*_datos.json")
            if p.is_file() and not p.name.startswith(".")
        ],
        key=lambda p: p.name.lower(),
    )
    if not json_files:
        log.warning("No hay archivos *_datos.json en %s para enviar a Gemini (plano-solo).", ocr_dir)
        return []

    dest_dir = output_dir or (plano_solo_dir / "salida_gemini")
    pending = [
        p
        for p in json_files
        if force or not _is_complete_plano_solo_gemini_json(dest_dir / _derive_output_json_name(p))
    ]

    if not pending:
        existing = [dest_dir / _derive_output_json_name(p) for p in json_files]
        for path in existing:
            log.info("JSON de Gemini (plano-solo) ya existente (sin cambios): %s", path.name)
        return existing

    api_key = get_api_key()
    client = genai.Client(api_key=api_key)
    dest_dir.mkdir(parents=True, exist_ok=True)

    generated: list[Path] = []
    for json_file in json_files:
        expected_out = dest_dir / _derive_output_json_name(json_file)
        if _is_complete_plano_solo_gemini_json(expected_out) and not force:
            log.info("JSON de Gemini (plano-solo) ya existente (sin cambios): %s", expected_out.name)
            generated.append(expected_out)
            continue

        active_model = model or get_current_model_name()
        log.info(
            "Consultando %s [modo plano-solo, thinking_level=%s] para %s...",
            active_model,
            THINKING_LEVEL,
            json_file.name,
        )
        record = call_gemini_for_plano_solo(
            client=client,
            json_path=json_file,
            model=active_model,
            thinking_level=THINKING_LEVEL,
            logger=log,
            on_model_error=on_model_error,
        )
        expected_out.write_text(
            json.dumps(record, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        log.info("Guardado (plano-solo) -> %s", expected_out)
        generated.append(expected_out)

    return generated


def process_plano_solo_dir(
    plano_solo_dir: Path,
    logger: logging.Logger,
    promocion: Optional[PromocionInfo] = None,
    estudio_excel_path: Optional[Path] = None,
    input_dir: Optional[Path] = None,
    force: bool = False,
    on_model_error: Optional[Callable[[str, str], Optional[str]]] = None,
) -> int:
    """
    Ejecuta el flujo completo de solo-plano sobre una carpeta `plano-solo/`:
      1. RapidOCR + GLM-OCR (CPU) sobre cada imagen de plano.
      2. Gemini con el prompt paralelo solo-plano (sin precio).
      3. Inserción en `APT INFO` del Excel de Estudio de Mercado (sin tocar
         `HISTORIAL PRECIOS` y dejando vacíos los campos ausentes en el plano).

    Devuelve 0 si todo fue bien, o 1 si hubo algún error.
    """
    active_input_dir = input_dir or get_configured_input_dir()
    active_excel = estudio_excel_path or get_configured_excel_path()

    # Permitir pasar tanto la carpeta de la promoción como directamente `.../plano-solo`
    if plano_solo_dir.name.lower() != PLANO_SOLO_FOLDER_NAME.lower():
        candidate = plano_solo_dir / PLANO_SOLO_FOLDER_NAME
        if candidate.is_dir():
            plano_solo_dir = candidate

    if not plano_solo_dir.is_dir():
        logger.warning("No existe la carpeta plano-solo: %s", plano_solo_dir)
        return 0

    plan_images = list_plano_solo_files(plano_solo_dir)
    if not plan_images:
        logger.info("No hay imágenes de planos en %s.", plano_solo_dir)
        return 0

    if promocion is None:
        promocion = resolve_promocion_for_html(
            html_path=plano_solo_dir,
            input_dir=active_input_dir,
            excel_path=active_excel,
            logger=logger,
        )

    logger.info(
        "Procesando carpeta plano-solo (%d plano(s)): %s",
        len(plan_images),
        plano_solo_dir,
    )

    # 1. OCR local (RapidOCR + GLM-OCR CPU)
    ocr_json_files: list[Path] = []
    ocr_failed = False
    try:
        ocr_json_files = procesar_planos_carpeta(plano_solo_dir, logger=logger, force=force)
    except Exception:
        logger.exception("Error ejecutando OCR en plano-solo: %s", plano_solo_dir)
        ocr_failed = True

    # 2. Estructuración con Gemini (prompt paralelo solo-plano, sin precio)
    gemini_json_files: list[Path] = []
    gemini_failed = False
    if ocr_json_files:
        try:
            gemini_json_files = procesar_carpeta_gemini_plano_solo(
                plano_solo_dir,
                logger=logger,
                force=force,
                on_model_error=on_model_error,
            )
        except Exception:
            logger.exception("Error ejecutando Gemini (plano-solo) en %s", plano_solo_dir)
            gemini_failed = True

    # 3. Volcar en APT INFO (dejando vacíos los campos faltantes y SIN precio / SIN HISTORIAL PRECIOS)
    apt_added = 0
    apt_skipped = 0
    excel_failed = False
    if gemini_json_files:
        if promocion is not None:
            try:
                est_stats = export_viviendas_to_estudio_mercado(
                    gemini_json_files=gemini_json_files,
                    codigo_promocion=promocion.codigo,
                    zona_nombre=promocion.zona,
                    promocion_nombre=promocion.nombre,
                    html_download_date=None,
                    excel_path=active_excel,
                    logger=logger,
                    skip_historial=True,
                )
                apt_added = est_stats["apt_added"]
                apt_skipped = est_stats["apt_skipped"]
            except Exception:
                logger.exception("Error actualizando %s desde plano-solo", active_excel)
                excel_failed = True
        else:
            logger.warning(
                "No se pudo determinar la promoción/CÓDIGO PROMOCIÓN para %s (carpeta fuera de "
                "%s/<ZONA>/<PROMOCIÓN>/%s). Se vuelca únicamente en %s.",
                plano_solo_dir,
                active_input_dir.name,
                PLANO_SOLO_FOLDER_NAME,
                EXCEL_FALLBACK_PATH.name,
            )
            try:
                from procesar_html import export_gemini_jsons_to_excel

                apt_added, apt_skipped = export_gemini_jsons_to_excel(
                    gemini_json_files,
                    excel_path=EXCEL_FALLBACK_PATH,
                    sheet_name=EXCEL_FALLBACK_SHEET,
                    logger=logger,
                )
            except Exception:
                logger.exception("Error actualizando %s desde plano-solo", EXCEL_FALLBACK_PATH)
                excel_failed = True

    logger.info(
        "Resumen plano-solo: planos=%d | OCR JSON=%d | Gemini JSON=%d | APT INFO +%d (existentes=%d) | HISTORIAL PRECIOS omitido (sin precio) | Carpeta: %s",
        len(plan_images),
        len(ocr_json_files),
        len(gemini_json_files),
        apt_added,
        apt_skipped,
        plano_solo_dir,
    )
    return 1 if (ocr_failed or gemini_failed or excel_failed) else 0


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Procesa carpetas 'plano-solo' (solo imágenes de planos, sin HTML ni precio): "
            "OCR local (RapidOCR + GLM-OCR), Gemini (prompt paralelo solo-plano) y volcado en APT INFO."
        )
    )
    parser.add_argument(
        "carpeta",
        nargs="?",
        type=Path,
        default=None,
        help="Ruta a una carpeta `plano-solo` o a la carpeta de una promoción.",
    )
    parser.add_argument(
        "--all",
        action="store_true",
        help="Recorre todas las promociones del Excel y procesa todas las carpetas `plano-solo` con planos.",
    )
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=None,
        help="Carpeta raíz con zonas/promociones (por defecto usa config.json o html_entrada).",
    )
    parser.add_argument(
        "--excel",
        type=Path,
        default=None,
        help="Excel de Estudio de Mercado (por defecto usa config.json).",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Fuerza re-ejecución de OCR y Gemini aunque ya existan JSON previos.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    logger = setup_logging()

    input_dir: Path = args.input_dir or get_configured_input_dir()
    excel_path: Path = args.excel or get_configured_excel_path()

    if args.all:
        if not excel_path.is_file():
            logger.error("No se encontró el archivo Excel: %s", excel_path)
            return 1
        _, promociones = load_catalog_from_excel(excel_path, input_dir, logger=logger)
        targets = [p for p in promociones if list_plano_solo_files(p.carpeta)]
        if not targets:
            logger.info("No se encontraron imágenes en ninguna carpeta '%s'.", PLANO_SOLO_FOLDER_NAME)
            return 0
        errors = 0
        for idx, promo in enumerate(targets, start=1):
            logger.info(
                "=== [%d/%d] [%s] %s / %s -> %s ===",
                idx,
                len(targets),
                promo.codigo,
                promo.zona,
                promo.nombre,
                PLANO_SOLO_FOLDER_NAME,
            )
            rc = process_plano_solo_dir(
                plano_solo_dir=promo.carpeta / PLANO_SOLO_FOLDER_NAME,
                logger=logger,
                promocion=promo,
                estudio_excel_path=excel_path,
                input_dir=input_dir,
                force=args.force,
                on_model_error=prompt_model_not_found_standalone,
            )
            if rc != 0:
                errors += 1
        return 1 if errors > 0 else 0

    if not args.carpeta:
        logger.error(
            "Indica la ruta a una carpeta '%s' (o de promoción), o usa --all.",
            PLANO_SOLO_FOLDER_NAME,
        )
        return 1

    return process_plano_solo_dir(
        plano_solo_dir=args.carpeta,
        logger=logger,
        estudio_excel_path=excel_path,
        input_dir=input_dir,
        force=args.force,
        on_model_error=prompt_model_not_found_standalone,
    )


if __name__ == "__main__":
    sys.exit(main())
