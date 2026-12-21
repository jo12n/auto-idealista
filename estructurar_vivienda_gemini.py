"""
Script independiente para enviar el `.json` (OCR del plano) y el `.txt` (anuncio)
de cada vivienda a la API de Gemini (Google AI Studio) usando el modelo
`gemini-4-hydrogen` con `thinking_level="low"` y `response_schema`, generando
un `.json` estructurado por vivienda.

Uso:
    # Procesar todas las viviendas de una carpeta (p. ej. html_entrada/cavidel):
    python estructurar_vivienda_gemini.py html_entrada/cavidel

    # Procesar una vivienda concreta pasando su .json y .txt:
    python estructurar_vivienda_gemini.py --json html_entrada/morelia/salida_ocr/7-2E_datos.json --txt html_entrada/morelia/morelia.txt

Configuración de la clave API:
    Guarda tu clave de Google AI Studio en el archivo `.env` de la raíz del proyecto:
        GEMINI_API_KEY=tu_clave_aqui
"""

from __future__ import annotations

import argparse
import json
import logging
import os
import re
import sys
import time
import unicodedata
from pathlib import Path
from typing import Any, Callable, Optional

from dotenv import dotenv_values, load_dotenv
from google import genai
from google.genai import errors as genai_errors
from google.genai import types

from app_paths import get_app_dir, save_app_config

BASE_DIR = get_app_dir()
ENV_FILE = BASE_DIR / ".env"

# =============================================================================
# CONFIGURACIÓN DEL MODELO (la clave API se lee exclusivamente desde `.env` / entorno)
# =============================================================================
MODEL_NAME = "gemini-4-helium"
GOOGLE_MODELS_DOCS_URL = "https://ai.google.dev/gemini-api/docs/models"
THINKING_LEVEL = "low"
RETRY_INITIAL_DELAY_SECONDS = 5.0
RETRY_MAX_TOTAL_WAIT_SECONDS = 300.0  # 5 minutos máximo de espera acumulada
RETRYABLE_STATUS_CODES = {429, 500, 502, 503, 504}


class GeminiModelNotFoundError(RuntimeError):
    """Se lanza cuando el modelo de Google Gemini configurado no existe o dejó de estar disponible."""

    def __init__(self, model_name: str, detail: str) -> None:
        self.model_name = model_name
        self.detail = detail
        super().__init__(f"El modelo de Google '{model_name}' no existe o no está disponible: {detail}")


def get_current_model_name() -> str:
    return MODEL_NAME


def update_model_name_in_code(new_model_name: str, source_file: Optional[Path] = None) -> str:
    """
    Actualiza el nombre del modelo de Google Gemini:
      1. En memoria (`MODEL_NAME`).
      2. Directamente en el código fuente `estructurar_vivienda_gemini.py` (`MODEL_NAME = "..."`).
      3. En `config.json` como respaldo.
    """
    global MODEL_NAME
    clean = new_model_name.strip().strip('"').strip("'")
    if not clean:
        raise ValueError("El nombre del modelo no puede estar vacío.")

    target_py = source_file or Path(__file__).resolve()
    if target_py.is_file():
        content = target_py.read_text(encoding="utf-8")
        new_content, count = re.subn(
            r'^(MODEL_NAME\s*=\s*)(["\']).*?\2',
            lambda m: f'{m.group(1)}"{clean}"',
            content,
            count=1,
            flags=re.MULTILINE,
        )
        if count > 0 and new_content != content:
            target_py.write_text(new_content, encoding="utf-8")

    MODEL_NAME = clean
    try:
        save_app_config({"gemini_model": clean})
    except Exception:
        pass
    return clean

OUTPUT_KEYS = (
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

# Schema estructurado para la API de Gemini (`response_schema`)
VIVIENDA_RESPONSE_SCHEMA = types.Schema(
    type=types.Type.OBJECT,
    properties={
        "PORTAL": types.Schema(
            type=types.Type.STRING,
            nullable=True,
            description=(
                "Número o código de portal sin ceros a la izquierda (ej. '7' en vez de '07'); "
                "puede incluir letras (ej. '3A', 'B'). Usa null si no aparece."
            ),
        ),
        "ALTURA": types.Schema(
            type=types.Type.STRING,
            nullable=True,
            description=(
                "Planta de la vivienda en número (ej. '1', '2', '3'), salvo 'BAJO' o 'ÁTICO'. "
                "Si es ático y aparece la altura, formato 'ÁTICO (4)'. Usa null si no aparece."
            ),
        ),
        "LETRA": types.Schema(
            type=types.Type.STRING,
            nullable=True,
            description="Letra o identificador de la vivienda dentro de la planta (ej. 'A', 'E'). Usa null si no aparece.",
        ),
        "HAB": types.Schema(
            type=types.Type.INTEGER,
            nullable=True,
            description="Número de habitaciones/dormitorios de la vivienda. Usa null si no aparece.",
        ),
        "GARAJES": types.Schema(
            type=types.Type.INTEGER,
            nullable=True,
            description=(
                "Número de plazas de garaje incluidas. Si solo indica que tiene plaza de garaje "
                "o garaje incluido sin especificar cuántas, pon 1. Usa null si no se menciona."
            ),
        ),
        "SUP_CONST_COMUNES": types.Schema(
            type=types.Type.NUMBER,
            nullable=True,
            description=(
                "Superficie construida de la vivienda incluyendo parte proporcional de zonas/elementos "
                "comunes en m², SOLO si aparece explícitamente ese dato concreto en el plano o anuncio "
                "(ej. 'Superficie construida con comunes', 'con p.p. elementos comunes', 'con zonas comunes'). "
                "Si no aparece explícitamente, devuelve null (NO lo calcules)."
            ),
        ),
        "SUP_CONST": types.Schema(
            type=types.Type.NUMBER,
            nullable=True,
            description="Superficie construida total de la vivienda en m². Usa null si no aparece.",
        ),
        "SUP_ÚTIL_VIV": types.Schema(
            type=types.Type.NUMBER,
            nullable=True,
            description="Superficie útil interior de la vivienda en m². Usa null si no aparece.",
        ),
        "SUP_ÚTIL_TERR_JARD": types.Schema(
            type=types.Type.NUMBER,
            nullable=True,
            description=(
                "Superficie útil total de terrazas y jardines en m² tras sumar todas las terrazas "
                "y/o jardines que aparezcan. Usa null si no hay dato."
            ),
        ),
        "PRECIO BRUTO": types.Schema(
            type=types.Type.NUMBER,
            nullable=True,
            description=(
                "Precio bruto de venta de la vivienda en euros (número sin símbolo € ni puntos "
                "de miles, ej. 256700). Usa null si no aparece."
            ),
        ),
        "DUPLEX": types.Schema(
            type=types.Type.INTEGER,
            nullable=False,
            description="1 si menciona que la vivienda es un dúplex/duplex; 0 en caso contrario.",
        ),
    },
    required=list(OUTPUT_KEYS),
)

SYSTEM_PROMPT = """Eres un analista inmobiliario especializado en extraer y normalizar datos de viviendas de obra nueva en España.

Recibirás dos fuentes para una vivienda concreta:
1. Un archivo `.json` generado por OCR a partir del plano específico de esa vivienda.
2. Un archivo `.txt` con la cabecera y descripción del anuncio de Idealista.

Debes devolver los datos estrictamente conforme al `response_schema` siguiendo estas reglas:
- PRIORIDAD: Si el `.txt` describe una tipología o promoción con varias viviendas y el `.json` corresponde a un plano concreto, da prioridad a los datos del `.json` del plano para `PORTAL`, `ALTURA`, `LETRA`, `SUP_CONST_COMUNES`, `SUP_CONST`, `SUP_ÚTIL_VIV`, `SUP_ÚTIL_TERR_JARD` y número de dormitorios si se deducen claramente de `estancias`, usando el `.txt` para completar los campos que falten (como `GARAJES`, `HAB` o `DUPLEX`).
- `PORTAL`: Número o código de portal. Si tiene ceros a la izquierda elimínalos (ej. "07" -> "7"). Puede contener letras (ej. "2B", "A"). Si no aparece, devuelve null.
- `ALTURA`: Devuelve solo el número de planta (ej. "1", "2", "3"; convierte "PRIMERA" -> "1", "2ª planta" -> "2", etc.), SALVO si es planta baja ("BAJO") o ático. Si es ático y aparece la planta, escribe exactamente "ÁTICO (N)" con espacio antes del paréntesis (ej. "ÁTICO (4)"); si no aparece el número, escribe "ÁTICO". Si no aparece, devuelve null.
- `LETRA`: Letra o identificador de la vivienda (ej. "A", "E"). Si no aparece, devuelve null.
- `HAB`: Número entero de habitaciones/dormitorios. Si no aparece, devuelve null.
- `GARAJES`: Número entero de plazas de garaje incluidas. Si solo indica que tiene "garaje incluido" o "plaza de garaje" sin especificar cantidad, devuelve 1. Si no aparece información sobre garaje, devuelve null.
- `SUP_CONST_COMUNES`: Superficie construida con parte proporcional de zonas/elementos comunes en m² (número decimal), ÚNICAMENTE cuando figure de forma explícita ese dato concreto (ej. "Superficie construida con comunes: 121.33 m²", "con p.p. zonas comunes"). Si no figura explícitamente, devuelve null (nunca lo estimes ni lo multipliques).
- `SUP_CONST`: Superficie construida en m² (número decimal). Si no aparece, devuelve null.
- `SUP_ÚTIL_VIV`: Superficie útil de la vivienda en m² (número decimal). Si no aparece, devuelve null.
- `SUP_ÚTIL_TERR_JARD`: Suma de la superficie útil de todas las terrazas y jardines en m² (número decimal). Por ejemplo, si hay "Terraza delantera: 7.98" y "Terraza trasera: 27.39", devuelve 35.37. Usa siempre superficie útil real (no la computada al 50%). Si no aparece ninguna terraza ni jardín, devuelve null.
- `PRECIO BRUTO`: Precio de venta de la vivienda en euros (número entero o decimal sin símbolo € ni separadores de miles, p. ej. "256.700 €" -> 256700). Si no aparece, devuelve null.
- `DUPLEX`: Devuelve 1 si en el `.json` o en el `.txt` se menciona que la vivienda es un dúplex/duplex; en caso contrario devuelve 0.
- NO INVENTES ningún dato que no figure en las fuentes proporcionadas."""


def setup_logging() -> logging.Logger:
    logger = logging.getLogger("estructurar_vivienda_gemini")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    ch = logging.StreamHandler(sys.stdout)
    ch.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", datefmt="%H:%M:%S"))
    logger.addHandler(ch)
    return logger


def _normalize_text(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text.lower())
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def _is_missing(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, str) and value.strip().lower() in {"", "none", "null", "n/a", "-"}:
        return True
    return False


def _normalize_portal(value: Any) -> Any:
    if _is_missing(value):
        return "NONE"
    s = str(value).strip()
    # Quitar ceros a la izquierda si es numérico puro o prefijo numérico (ej. '07' -> '7', '03A' -> '3A')
    s = re.sub(r"^0+(\d)", r"\1", s)
    return s.upper()


def _normalize_altura(value: Any) -> Any:
    if _is_missing(value):
        return "NONE"
    if isinstance(value, int) and not isinstance(value, bool):
        return value
    s = str(value).strip()
    if re.fullmatch(r"\d+", s):
        return int(s)

    norm = _normalize_text(s)
    m_num = re.search(r"\d+", norm)
    if "atico" in norm:
        return f"ÁTICO ({int(m_num.group(0))})" if m_num else "ÁTICO"
    if "bajo" in norm or "baja" in norm:
        return "BAJO"
    if m_num and re.fullmatch(r"\d+\s*[ªº°]?", norm):
        return int(m_num.group(0))
    return s.upper()


def _normalize_int_or_none(value: Any) -> Any:
    if _is_missing(value):
        return "NONE"
    try:
        return int(round(float(value)))
    except (TypeError, ValueError):
        return "NONE"


def _normalize_float_or_none(value: Any) -> Any:
    if _is_missing(value):
        return "NONE"
    try:
        return round(float(value), 2)
    except (TypeError, ValueError):
        return "NONE"


def _normalize_price_or_none(value: Any) -> Any:
    if _is_missing(value):
        return "NONE"
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        val = round(float(value), 2)
        return int(val) if val.is_integer() else val
    s = str(value).strip().replace("€", "").replace(" ", "")
    # Si viene en formato español con puntos de miles (ej. '256.700' o '256.700,50')
    if re.fullmatch(r"\d{1,3}(?:\.\d{3})+(?:,\d+)?", s):
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", ".")
    try:
        val = round(float(s), 2)
        return int(val) if val.is_integer() else val
    except (TypeError, ValueError):
        return "NONE"


def normalize_output_record(raw: dict[str, Any]) -> dict[str, Any]:
    """
    Aplica las reglas finales de formato y sustituye cualquier categoría sin dato
    por la cadena literal "NONE" (manteniendo DUPLEX siempre como 1 o 0).
    """
    duplex_val = raw.get("DUPLEX")
    try:
        duplex = 1 if int(duplex_val) == 1 else 0
    except (TypeError, ValueError):
        duplex = 0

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
        "PRECIO BRUTO": _normalize_price_or_none(raw.get("PRECIO BRUTO")),
        "DUPLEX": duplex,
    }


def build_user_prompt(json_path: Path, json_text: str, txt_path: Optional[Path], txt_text: str) -> str:
    txt_label = txt_path.name if txt_path else "(no proporcionado)"
    txt_body = txt_text.strip() if txt_text.strip() else "No disponible."
    return (
        f"### 1. JSON OCR del plano ({json_path.name})\n"
        f"{json_text.strip()}\n\n"
        f"### 2. Texto del anuncio ({txt_label})\n"
        f"{txt_body}\n\n"
        "Extrae los campos de esta vivienda respetando exactamente el schema JSON configurado."
    )


def get_api_key(cli_api_key: Optional[str] = None) -> str:
    """
    Lee la clave API priorizando:
      1. Argumento CLI `--api-key` (si se pasa).
      2. Archivo `.env` en la raíz del proyecto (si tiene valor no vacío).
      3. Variable de entorno del sistema `GEMINI_API_KEY`.
    """
    load_dotenv(dotenv_path=ENV_FILE, override=False)
    env_file_key = (dotenv_values(ENV_FILE).get("GEMINI_API_KEY") or "").strip() if ENV_FILE.is_file() else ""
    api_key = (cli_api_key or env_file_key or os.getenv("GEMINI_API_KEY") or "").strip()
    if not api_key:
        raise ValueError(
            f"Falta la clave API de Google AI Studio. "
            f"Añádela en {ENV_FILE} como `GEMINI_API_KEY=...` "
            f"(o en la variable de entorno `GEMINI_API_KEY`)."
        )
    return api_key


def _is_retryable_gemini_error(exc: Exception) -> bool:
    """Devuelve True si el error de Gemini es temporal (503, 429, 5xx o fallo de red)."""
    if isinstance(exc, genai_errors.APIError):
        code = getattr(exc, "code", None)
        if code in RETRYABLE_STATUS_CODES:
            return True
        status = str(getattr(exc, "status", "") or "").upper()
        if status in {"UNAVAILABLE", "INTERNAL", "DEADLINE_EXCEEDED"}:
            return True
    if isinstance(exc, (TimeoutError, ConnectionError)):
        return True
    return False


def _is_model_not_found_error(exc: Exception) -> bool:
    """
    Devuelve True si el error de la API de Gemini indica que el modelo no existe,
    fue retirado/deprecado o el nombre del modelo es inválido.
    """
    if not isinstance(exc, genai_errors.APIError):
        return False
    code = getattr(exc, "code", None)
    status = str(getattr(exc, "status", "") or "").upper()
    msg = str(exc).lower()

    if code == 404 or status == "NOT_FOUND":
        return True
    if any(
        phrase in msg
        for phrase in (
            "is not found",
            "model not found",
            "no longer available",
            "has been deprecated",
            "deprecated",
            "not supported for generatecontent",
            "invalid model",
            "unknown model",
        )
    ):
        return True
    if code == 400 and "model" in msg and any(
        w in msg for w in ("not found", "invalid", "unsupported", "does not exist")
    ):
        return True
    return False


def call_gemini_for_unit(
    client: genai.Client,
    json_path: Path,
    txt_path: Optional[Path],
    model: Optional[str] = None,
    thinking_level: str = THINKING_LEVEL,
    logger: Optional[logging.Logger] = None,
    on_model_error: Optional[Callable[[str, str], Optional[str]]] = None,
) -> dict[str, Any]:
    log = logger or logging.getLogger("estructurar_vivienda_gemini")
    json_text = json_path.read_text(encoding="utf-8", errors="replace")
    txt_text = txt_path.read_text(encoding="utf-8", errors="replace") if (txt_path and txt_path.is_file()) else ""

    user_prompt = build_user_prompt(json_path, json_text, txt_path, txt_text)
    config = types.GenerateContentConfig(
        system_instruction=SYSTEM_PROMPT,
        thinking_config=types.ThinkingConfig(thinking_level=thinking_level),
        response_mime_type="application/json",
        response_schema=VIVIENDA_RESPONSE_SCHEMA,
        temperature=0.0,
    )

    active_model = model or MODEL_NAME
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
                "Error temporal de Gemini (%s) en %s. Reintento #%d en %.0fs (espera acumulada: %.0fs / %.0fs)...",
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

    return normalize_output_record(raw_data)


def _derive_output_json_name(input_json: Path) -> str:
    stem = input_json.stem
    if stem.endswith("_datos"):
        stem = stem[: -len("_datos")]
    return f"{stem}_gemini.json"


def process_single_unit(
    client: genai.Client,
    json_path: Path,
    txt_path: Optional[Path],
    output_dir: Path,
    logger: logging.Logger,
    model: Optional[str] = None,
    on_model_error: Optional[Callable[[str, str], Optional[str]]] = None,
) -> Path:
    active_model = model or MODEL_NAME
    output_dir.mkdir(parents=True, exist_ok=True)
    logger.info("Consultando %s (thinking_level=%s) para %s...", active_model, THINKING_LEVEL, json_path.name)
    record = call_gemini_for_unit(
        client=client,
        json_path=json_path,
        txt_path=txt_path,
        model=active_model,
        thinking_level=THINKING_LEVEL,
        logger=logger,
        on_model_error=on_model_error,
    )
    out_path = output_dir / _derive_output_json_name(json_path)
    out_path.write_text(json.dumps(record, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    logger.info("Guardado -> %s", out_path)
    return out_path


def _is_complete_gemini_json(path: Path) -> bool:
    """Devuelve True si el JSON de Gemini existe, no está vacío y contiene todas las claves de OUTPUT_KEYS."""
    if not path.is_file() or path.stat().st_size == 0:
        return False
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return isinstance(data, dict) and all(k in data for k in OUTPUT_KEYS)
    except (OSError, json.JSONDecodeError):
        return False


def process_folder(
    carpeta_vivienda: Path,
    client: genai.Client,
    logger: logging.Logger,
    output_dir: Optional[Path] = None,
    model: Optional[str] = None,
    force: bool = False,
    on_model_error: Optional[Callable[[str, str], Optional[str]]] = None,
) -> list[Path]:
    """
    Busca el `.txt` de la carpeta y todos los `*_datos.json` dentro de `salida_ocr/`,
    enviando cada vivienda a Gemini y guardando un `.json` por vivienda en `salida_gemini/`.
    Si `force=False` y el `<codigo>_gemini.json` ya existe, omite la llamada a la API.
    """
    txt_candidates = sorted(carpeta_vivienda.glob("*.txt"))
    txt_path = txt_candidates[0] if txt_candidates else None
    if txt_path is None:
        logger.warning("No se encontró ningún archivo .txt en %s; se enviará solo el .json.", carpeta_vivienda)

    ocr_dir = carpeta_vivienda / "salida_ocr"
    if not ocr_dir.is_dir():
        raise FileNotFoundError(f"No existe la carpeta {ocr_dir}.")

    json_files = sorted(
        [
            p
            for p in ocr_dir.glob("*_datos.json")
            if p.is_file() and not p.name.startswith(".")
        ],
        key=lambda p: p.name.lower(),
    )
    if not json_files:
        logger.warning("No se encontraron archivos *_datos.json en %s.", ocr_dir)
        return []

    dest_dir = output_dir or (carpeta_vivienda / "salida_gemini")
    generated: list[Path] = []
    for json_file in json_files:
        expected_out = dest_dir / _derive_output_json_name(json_file)
        if _is_complete_gemini_json(expected_out) and not force:
            logger.info("JSON de Gemini ya existente (sin cambios): %s", expected_out.name)
            generated.append(expected_out)
            continue
        out_path = process_single_unit(
            client=client,
            json_path=json_file,
            txt_path=txt_path,
            output_dir=dest_dir,
            logger=logger,
            model=model,
            on_model_error=on_model_error,
        )
        generated.append(out_path)
    return generated


def procesar_carpeta_gemini(
    carpeta_vivienda: Path,
    logger: Optional[logging.Logger] = None,
    output_dir: Optional[Path] = None,
    model: Optional[str] = None,
    force: bool = False,
    on_model_error: Optional[Callable[[str, str], Optional[str]]] = None,
) -> list[Path]:
    """
    Punto de entrada reutilizable para `procesar_html.py`.
    Solo inicializa el cliente de Gemini si hay al menos un `*_datos.json` pendiente
    de procesar en `carpeta_vivienda/salida_ocr/`.
    """
    log = logger or setup_logging()
    ocr_dir = carpeta_vivienda / "salida_ocr"
    if not ocr_dir.is_dir():
        log.warning("No existe %s; se omite el paso de Gemini.", ocr_dir)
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
        log.warning("No hay archivos *_datos.json en %s para enviar a Gemini.", ocr_dir)
        return []

    dest_dir = output_dir or (carpeta_vivienda / "salida_gemini")
    pending = [
        p
        for p in json_files
        if force or not _is_complete_gemini_json(dest_dir / _derive_output_json_name(p))
    ]

    if not pending:
        existing = [dest_dir / _derive_output_json_name(p) for p in json_files]
        for path in existing:
            log.info("JSON de Gemini ya existente (sin cambios): %s", path.name)
        return existing

    api_key = get_api_key()
    client = genai.Client(api_key=api_key)
    return process_folder(
        carpeta_vivienda=carpeta_vivienda,
        client=client,
        logger=log,
        output_dir=dest_dir,
        model=model,
        force=force,
        on_model_error=on_model_error,
    )


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Envía el .json (OCR) y el .txt de cada vivienda a Gemini 4 Hydrogen "
            "(Google AI Studio, thinking_level='low') con response_schema."
        )
    )
    parser.add_argument(
        "carpeta",
        nargs="?",
        type=Path,
        default=None,
        help="Carpeta de vivienda en html_entrada/ (p. ej. html_entrada/cavidel).",
    )
    parser.add_argument(
        "--json",
        dest="json_path",
        type=Path,
        default=None,
        help="Ruta a un archivo *_datos.json individual (modo vivienda única).",
    )
    parser.add_argument(
        "--txt",
        dest="txt_path",
        type=Path,
        default=None,
        help="Ruta al archivo .txt asociado (opcional si se pasa --json).",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=None,
        help="Carpeta de salida para los .json generados (por defecto: <carpeta>/salida_gemini).",
    )
    parser.add_argument(
        "--api-key",
        type=str,
        default=None,
        help="Clave API de Google AI Studio (opcional; también puede ir en GEMINI_API_KEY).",
    )
    parser.add_argument(
        "--model",
        type=str,
        default=MODEL_NAME,
        help=f"Modelo de Gemini a utilizar (por defecto: {MODEL_NAME}).",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    logger = setup_logging()

    if not args.carpeta and not args.json_path:
        logger.error("Indica una carpeta de vivienda o pasa --json <ruta_al_json>.")
        return 1

    try:
        api_key = get_api_key(args.api_key)
    except ValueError as exc:
        logger.error("%s", exc)
        return 1

    client = genai.Client(api_key=api_key)

    if args.json_path:
        if not args.json_path.is_file():
            logger.error("No existe el archivo JSON: %s", args.json_path)
            return 1
        dest_dir = args.output_dir or (args.json_path.parent.parent / "salida_gemini")
        process_single_unit(
            client=client,
            json_path=args.json_path,
            txt_path=args.txt_path,
            output_dir=dest_dir,
            logger=logger,
            model=args.model,
        )
        return 0

    if not args.carpeta.is_dir():
        logger.error("No existe la carpeta: %s", args.carpeta)
        return 1

    process_folder(
        carpeta_vivienda=args.carpeta,
        client=client,
        logger=logger,
        output_dir=args.output_dir,
        model=args.model,
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
