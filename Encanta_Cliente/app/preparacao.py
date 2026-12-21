"""Prepara a abertura no Windows usando apenas a biblioteca padrao."""
import importlib
from importlib.metadata import PackageNotFoundError, version
import os
import subprocess
import sys
from pathlib import Path

WINDOWS = sys.platform == 'win32'
CHECAGEM = "import sys, tkinter, openpyxl; from PIL import Image, ImageTk, ImageWin; from importlib.metadata import version; assert (3,10) <= sys.version_info[:2] < (3,15); assert (3,1,5) <= tuple(map(int, version('openpyxl').split('.')[:3])) < (4,0,0); assert (10,4) <= tuple(map(int, version('Pillow').split('.')[:2])) < (13,0)"


def dependencias_prontas() -> bool:
    if not (3, 10) <= sys.version_info[:2] < (3, 15):
        return False
    try:
        for nome in ('tkinter', 'PIL.Image', 'PIL.ImageTk', 'PIL.ImageWin', 'openpyxl'):
            importlib.import_module(nome)
        excel = tuple(map(int, version('openpyxl').split('.')[:3]))
        imagem = tuple(map(int, version('Pillow').split('.')[:2]))
        return (3, 1, 5) <= excel < (4, 0, 0) and (10, 4) <= imagem < (13, 0)
    except (ImportError, OSError, ValueError, PackageNotFoundError):
        return False


def preparar_abertura(base: Path) -> bool:
    """False significa que o instalador ou o Python preparado foi aberto."""
    if not WINDOWS:
        return True
    python = base / '.venv' / 'Scripts' / 'python.exe'
    if python.is_file() and Path(sys.executable).resolve() != python.resolve():
        try:
            resultado = subprocess.run(
                [str(python), '-c', CHECAGEM],
                capture_output=True, timeout=30, creationflags=0x08000000,
            )
            if resultado.returncode == 0:
                subprocess.Popen([str(python), str(base / 'encanta_cliente.py')], cwd=str(base))
                return False
        except (OSError, subprocess.TimeoutExpired):
            pass
    if dependencias_prontas():
        return True
    instalador = base / 'INSTALAR_TUDO.bat'
    if not instalador.is_file():
        raise RuntimeError('Extraia o pacote completo: falta o arquivo INSTALAR_TUDO.bat.')
    os.startfile(str(instalador))
    return False
