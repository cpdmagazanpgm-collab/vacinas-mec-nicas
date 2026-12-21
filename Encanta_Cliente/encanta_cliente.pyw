"""Compatibilidade com o arquivo enviado no RAR: abre a central com as duas abas."""
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from abrir_central import main


if __name__ == '__main__':
    main()
