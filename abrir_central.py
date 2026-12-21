"""Entrada comum dos atalhos novos e antigos, sem carregar dependências da GUI."""
from pathlib import Path
import os
import sys


def main():
    base = Path(__file__).resolve().parent
    if sys.platform == 'win32':
        # O BAT verifica o ambiente único antes de abrir a janela com as abas.
        # Não usamos o ambiente virtual antigo que veio junto do RAR.
        os.startfile(str(base / 'ABRIR.bat'))
        return
    from central_etiquetas import main as iniciar
    iniciar()


if __name__ == '__main__':
    main()
