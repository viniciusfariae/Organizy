"""Script de empacotamento PyInstaller otimizado para gerar 'Organizy.exe' leve (--noconsole)."""

from __future__ import annotations

import shutil
import subprocess
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent
EXE_NAME = "Organizy"
ICON_PATH = PROJECT_ROOT / "src" / "assets" / "app_icon.ico"


def build() -> Path:
    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onefile",
        "--noconsole",
        f"--name={EXE_NAME}",
        f"--icon={ICON_PATH}",
        f"--add-data={PROJECT_ROOT / 'src' / 'templates'};src/templates",
        f"--add-data={PROJECT_ROOT / 'src' / 'static'};src/static",
        f"--add-data={PROJECT_ROOT / 'src' / 'assets'};src/assets",
        "--collect-all=webview",
        "--collect-all=pythonnet",
        "--collect-all=clr_loader",
        "--hidden-import=webview.platforms.winforms",
        "--hidden-import=webview.platforms.edgechromium",
        "--hidden-import=openpyxl.cell._writer",
        # Exclui bibliotecas pesadas não utilizadas em runtime (reduz ~25 MB e acelera a abertura!)
        "--exclude-module=pandas",
        "--exclude-module=numpy",
        "--exclude-module=pytest",
        "--exclude-module=tkinter",
        "--exclude-module=matplotlib",
        "--exclude-module=scipy",
        "--exclude-module=PIL",
        str(PROJECT_ROOT / "src" / "main.py"),
    ]
    print("Executando PyInstaller (build otimizado)...")
    subprocess.run(cmd, cwd=str(PROJECT_ROOT), check=True)

    built_exe = PROJECT_ROOT / "dist" / f"{EXE_NAME}.exe"
    if not built_exe.exists():
        raise FileNotFoundError(f"Executável não encontrado em {built_exe}")

    root_exe = PROJECT_ROOT / f"{EXE_NAME}.exe"
    shutil.copy2(built_exe, root_exe)

    # Limpa artefatos temporários de build (evita gravar caminhos absolutos da máquina no .spec)
    for artifact in (PROJECT_ROOT / "build", PROJECT_ROOT / "dist", PROJECT_ROOT / f"{EXE_NAME}.spec"):
        try:
            if artifact.is_dir():
                shutil.rmtree(artifact, ignore_errors=True)
            elif artifact.is_file():
                artifact.unlink()
        except OSError:
            pass

    print(f"Executável salvo na pasta principal do app: {root_exe}")
    return root_exe


if __name__ == "__main__":
    build()
