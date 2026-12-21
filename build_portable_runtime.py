r"""
Construye una carpeta `build/portable_python/` totalmente autocontenida, portable y
firmada digitalmente por Python Software Foundation (sin PyInstaller, evitando falsos
positivos de antivirus) lista para ser empaquetada por Inno Setup 6.

Uso:
    .venv\Scripts\python.exe build_portable_runtime.py
"""

from __future__ import annotations

import shutil
import subprocess
import sys
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
BUILD_DIR = BASE_DIR / "build"
TARGET_PY_DIR = BUILD_DIR / "portable_python"
REQUIREMENTS_FILE = BASE_DIR / "requirements.txt"

ROOT_FILES = (
    "python.exe",
    "pythonw.exe",
    "python3.dll",
    "python312.dll",
    "vcruntime140.dll",
    "vcruntime140_1.dll",
    "LICENSE.txt",
)

LIB_IGNORE_DIRS = {
    "site-packages",
    "test",
    "tests",
    "idlelib",
    "turtledemo",
    "ensurepip",
    "venv",
    "__pycache__",
}


def _ignore_lib_entries(directory: str, names: list[str]) -> set[str]:
    ignored: set[str] = set()
    p = Path(directory)
    for name in names:
        if name == "__pycache__" or name.endswith(".pyc"):
            ignored.add(name)
        elif p.name == "Lib" and name in LIB_IGNORE_DIRS:
            ignored.add(name)
    return ignored


def _ignore_dlls_entries(_directory: str, names: list[str]) -> set[str]:
    return {
        n
        for n in names
        if n.endswith("_d.pyd") or n.endswith("_d.dll") or n.endswith(".pdb")
    }


def _ignore_tcl_entries(_directory: str, names: list[str]) -> set[str]:
    return {n for n in names if n == "demos" or n.endswith(".pdb")}


def _strip_pycache(root: Path) -> None:
    for p in list(root.rglob("__pycache__")):
        if p.is_dir():
            shutil.rmtree(p, ignore_errors=True)
    for p in list(root.rglob("*.pyc")):
        try:
            p.unlink()
        except OSError:
            pass


def build_portable_runtime() -> Path:
    base_py = Path(sys.base_prefix).resolve()
    if not (base_py / "pythonw.exe").is_file():
        raise FileNotFoundError(f"No se encontró pythonw.exe en {base_py}")

    print(f"Python base detectado: {base_py}")
    if TARGET_PY_DIR.exists():
        print(f"Limpiando {TARGET_PY_DIR}...")
        shutil.rmtree(TARGET_PY_DIR)
    TARGET_PY_DIR.mkdir(parents=True, exist_ok=True)

    # 1. Copiar ejecutables y DLLs raíz firmados por PSF
    print("Copiando ejecutables y DLLs principales de Python...")
    for fname in ROOT_FILES:
        src = base_py / fname
        if src.is_file():
            shutil.copy2(src, TARGET_PY_DIR / fname)

    # 2. Copiar DLLs/, tcl/ y Lib/ (sin site-packages ni tests/caches)
    print("Copiando DLLs/, tcl/ y biblioteca estándar Lib/...")
    shutil.copytree(base_py / "DLLs", TARGET_PY_DIR / "DLLs", ignore=_ignore_dlls_entries)
    if (base_py / "tcl").is_dir():
        shutil.copytree(base_py / "tcl", TARGET_PY_DIR / "tcl", ignore=_ignore_tcl_entries)
    shutil.copytree(base_py / "Lib", TARGET_PY_DIR / "Lib", ignore=_ignore_lib_entries)

    site_packages = TARGET_PY_DIR / "Lib" / "site-packages"
    site_packages.mkdir(parents=True, exist_ok=True)

    # 3. Instalar únicamente las dependencias limpias de requirements.txt
    print(f"Instalando dependencias limpias desde {REQUIREMENTS_FILE.name}...")
    cmd = [
        sys.executable,
        "-m",
        "pip",
        "install",
        "--upgrade",
        "--target",
        str(site_packages),
        "-r",
        str(REQUIREMENTS_FILE),
    ]
    subprocess.run(cmd, check=True)

    # 4. Escribir python312._pth para aislamiento total en cualquier PC destino
    ver_tag = f"python{sys.version_info.major}{sys.version_info.minor}"
    pth_file = TARGET_PY_DIR / f"{ver_tag}._pth"
    pth_file.write_text(
        "Lib\nLib\\site-packages\nDLLs\n..\nimport site\n",
        encoding="utf-8",
    )

    # 5. Limpiar __pycache__ para reducir tamaño del instalador
    _strip_pycache(TARGET_PY_DIR)

    # 6. Verificación rápida de todos los imports clave usando el Python portable aislado
    print("Verificando imports en el Python portable aislado...")
    check_code = (
        "import sys, tkinter, openpyxl, PIL, numpy, requests, dotenv, "
        "rapidocr_onnxruntime, google.genai; "
        "print('PORTABLE PYTHON OK:', sys.executable)"
    )
    subprocess.run(
        [str(TARGET_PY_DIR / "python.exe"), "-c", check_code],
        check=True,
        cwd=str(BASE_DIR),
    )

    total_bytes = sum(f.stat().st_size for f in TARGET_PY_DIR.rglob("*") if f.is_file())
    print(f"Runtime portable listo en {TARGET_PY_DIR} ({total_bytes / (1024 * 1024):.1f} MB)")
    return TARGET_PY_DIR


if __name__ == "__main__":
    build_portable_runtime()
