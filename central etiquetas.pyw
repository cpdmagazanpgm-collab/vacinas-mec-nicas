#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Abre a Central de etiquetas como aplicativo (sem janela de console no Windows).

No Windows passa pelo ABRIR.bat, que usa o ambiente da pasta (.venv) e instala o que faltar.
"""
import os
import sys
from pathlib import Path

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))

if __name__ == '__main__':
    if os.name == 'nt' and (BASE / 'ABRIR.bat').exists() and not os.environ.get('CENTRAL_DIRETO'):
        os.startfile(str(BASE / 'ABRIR.bat'))
    else:
        from central_etiquetas import main
        main()
