"""
Actualizador ligero desde GitHub para Auto-Idealista (sin necesidad de tener Git
instalado en los PCs destino y sin volver a descargar Python ni los modelos GGUF).

Cómo funciona:
  - Consulta la API oficial de GitHub para comprobar el último commit de la rama `main`.
  - Si hay cambios nuevos, descarga el ZIP ligero de código (~50 KB), hace una copia
    de seguridad de los `.py` actuales en `logs/backup_update_<fecha>/` y actualiza
    únicamente los archivos de código permitidos (`*.py`, `requirements.txt`, etc.).
  - Nunca toca `.env`, `config.json`, `html_entrada/`, `models/`, `llama_cpp_bin/`,
    `python/` ni ningún archivo `.xlsx`.
"""

from __future__ import annotations

import io
import os
import shutil
import time
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

import requests
from dotenv import dotenv_values

from app_paths import BASE_DIR, CONFIG_FILE, ENV_FILE, LOGS_DIR, load_app_config, save_app_config

DEFAULT_GITHUB_REPO = "jo12n/auto-idealista"
DEFAULT_GITHUB_BRANCH = "main"

# Lista blanca estricta de archivos actualizables (nunca toca secretos, Excels ni modelos)
ALLOWED_ROOT_EXTENSIONS = {".py", ".bat"}
ALLOWED_EXACT_PATHS = {
    "requirements.txt",
    ".env.example",
    "AGENTS.md",
    "GUIA_USUARIO.md",
    "Guia_AutoIdealista.pdf",
    "installer/AutoIdealista.iss",
}


@dataclass
class UpdateCheckResult:
    repo: str
    branch: str
    local_sha: str
    remote_sha: str
    remote_message: str
    remote_date: str
    has_update: bool


def get_github_repo_config(config_file: Path = CONFIG_FILE) -> tuple[str, str]:
    cfg = load_app_config(config_file)
    repo = str(cfg.get("github_repo") or DEFAULT_GITHUB_REPO).strip()
    branch = str(cfg.get("github_branch") or DEFAULT_GITHUB_BRANCH).strip()
    return repo, branch


def _read_github_token(env_file: Path = ENV_FILE) -> str:
    if env_file.is_file():
        val = (dotenv_values(env_file).get("GITHUB_TOKEN") or "").strip()
        if val:
            return val
    return (os.getenv("GITHUB_TOKEN") or "").strip()


def _github_headers(env_file: Path = ENV_FILE) -> dict[str, str]:
    headers = {
        "Accept": "application/vnd.github+json",
        "User-Agent": "Auto-Idealista-Updater/1.0",
    }
    token = _read_github_token(env_file)
    if token:
        headers["Authorization"] = f"Bearer {token}"
    return headers


def _is_updatable_relpath(rel_posix: str) -> bool:
    rel_clean = rel_posix.lstrip("/")
    if not rel_clean or rel_clean.endswith("/"):
        return False
    if rel_clean in ALLOWED_EXACT_PATHS:
        return True
    if "/" not in rel_clean:
        return Path(rel_clean).suffix.lower() in ALLOWED_ROOT_EXTENSIONS
    return False


def check_for_updates(
    config_file: Path = CONFIG_FILE,
    env_file: Path = ENV_FILE,
    timeout: int = 15,
) -> UpdateCheckResult:
    """Consulta el último commit de GitHub y lo compara con el SHA instalado en `config.json`."""
    repo, branch = get_github_repo_config(config_file)
    url = f"https://api.github.com/repos/{repo}/commits/{branch}"
    resp = requests.get(url, headers=_github_headers(env_file), timeout=timeout)

    if resp.status_code == 404:
        raise RuntimeError(
            f"No se encontró el repositorio '{repo}' (rama '{branch}') en GitHub.\n"
            "Si el repositorio es privado, añade GITHUB_TOKEN=... en .env; "
            "si es público, comprueba que esté subido en GitHub."
        )
    if resp.status_code in {401, 403}:
        raise RuntimeError(
            f"Acceso denegado o límite de API de GitHub ({resp.status_code}) para '{repo}'.\n"
            "Si el repositorio es privado, configura GITHUB_TOKEN=... en .env."
        )
    resp.raise_for_status()

    payload = resp.json()
    remote_sha = str(payload.get("sha") or "").strip()
    commit_info = payload.get("commit") or {}
    remote_msg = str(commit_info.get("message") or "").splitlines()[0].strip()
    committer = commit_info.get("committer") or commit_info.get("author") or {}
    remote_date = str(committer.get("date") or "").replace("T", " ").replace("Z", " UTC")

    cfg = load_app_config(config_file)
    local_sha = str(cfg.get("installed_commit_sha") or "").strip()

    has_update = bool(remote_sha and remote_sha != local_sha)
    return UpdateCheckResult(
        repo=repo,
        branch=branch,
        local_sha=local_sha,
        remote_sha=remote_sha,
        remote_message=remote_msg,
        remote_date=remote_date,
        has_update=has_update,
    )


def apply_github_update(
    check_res: UpdateCheckResult,
    app_dir: Path = BASE_DIR,
    config_file: Path = CONFIG_FILE,
    env_file: Path = ENV_FILE,
    logs_dir: Path = LOGS_DIR,
    timeout: int = 45,
) -> tuple[list[str], bool]:
    """
    Descarga el ZIP de código desde GitHub y actualiza únicamente los archivos de
    código permitidos en `app_dir`, creando una copia de seguridad previa.

    Devuelve `(archivos_actualizados, requirements_changed)`.
    """
    url = f"https://api.github.com/repos/{check_res.repo}/zipball/{check_res.branch}"
    resp = requests.get(url, headers=_github_headers(env_file), timeout=timeout)
    resp.raise_for_status()

    old_req_text = ""
    req_path = app_dir / "requirements.txt"
    if req_path.is_file():
        old_req_text = req_path.read_text(encoding="utf-8", errors="replace").strip()

    backup_dir = logs_dir / f"backup_update_{time.strftime('%Y%m%d_%H%M%S')}"
    updated_files: list[str] = []

    with zipfile.ZipFile(io.BytesIO(resp.content), "r") as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            # El zipball de GitHub envuelve todo en una carpeta raíz `<owner>-<repo>-<sha>/`
            parts = info.filename.split("/", 1)
            if len(parts) < 2:
                continue
            rel_posix = parts[1]
            if not _is_updatable_relpath(rel_posix):
                continue

            dest_path = app_dir / Path(rel_posix)
            new_bytes = zf.read(info.filename)

            if dest_path.is_file():
                try:
                    if dest_path.read_bytes() == new_bytes:
                        continue
                except OSError:
                    pass
                # Hacer copia de seguridad antes de sobrescribir
                bk_target = backup_dir / Path(rel_posix)
                bk_target.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(dest_path, bk_target)

            dest_path.parent.mkdir(parents=True, exist_ok=True)
            dest_path.write_bytes(new_bytes)
            updated_files.append(rel_posix)

    new_req_text = ""
    if req_path.is_file():
        new_req_text = req_path.read_text(encoding="utf-8", errors="replace").strip()
    requirements_changed = bool(old_req_text and new_req_text and old_req_text != new_req_text)

    save_app_config(
        {
            "installed_commit_sha": check_res.remote_sha,
            "installed_commit_date": check_res.remote_date,
            "installed_commit_message": check_res.remote_message,
        },
        config_file=config_file,
    )
    return updated_files, requirements_changed
