import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

BASE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE))
from app import preparacao
import encanta_cliente
import abrir_central


class PreparacaoTests(unittest.TestCase):
    def test_atalho_antigo_prepara_central_antes_de_carregar_interface(self):
        interface = SimpleNamespace(iniciar=Mock())
        with patch.object(abrir_central.sys, 'platform', 'win32'), \
                patch.object(abrir_central.os, 'startfile', create=True) as abrir, \
                patch.dict(sys.modules, {'app.interface': interface, 'openpyxl': None,
                                        'PIL': None, 'tkinter': None}):
            encanta_cliente.main()
            abrir.assert_called_once_with(str(BASE.parent / 'ABRIR.bat'))
            interface.iniciar.assert_not_called()

    def test_usa_o_python_preparado_mesmo_com_outro_python_no_pc(self):
        with tempfile.TemporaryDirectory(prefix='encanta com espacos ') as pasta:
            base = Path(pasta)
            python = base / '.venv' / 'Scripts' / 'python.exe'
            python.parent.mkdir(parents=True)
            python.touch()
            with patch.object(preparacao, 'WINDOWS', True), \
                    patch.object(preparacao.subprocess, 'run', return_value=SimpleNamespace(returncode=0)), \
                    patch.object(preparacao.subprocess, 'Popen') as executar, \
                    patch.object(preparacao.os, 'startfile', create=True) as abrir:
                self.assertFalse(preparacao.preparar_abertura(base))
                executar.assert_called_once_with([str(python), str(base / 'encanta_cliente.py')], cwd=str(base))
                abrir.assert_not_called()

    def test_ambiente_copiado_de_outro_pc_nao_impede_preparacao(self):
        with tempfile.TemporaryDirectory() as pasta:
            base = Path(pasta)
            python = base / '.venv' / 'Scripts' / 'python.exe'
            python.parent.mkdir(parents=True)
            python.touch()
            (base / 'INSTALAR_TUDO.bat').touch()
            with patch.object(preparacao, 'WINDOWS', True), \
                    patch.object(preparacao.subprocess, 'run', side_effect=OSError('Python base ausente')), \
                    patch.object(preparacao, 'dependencias_prontas', return_value=False), \
                    patch.object(preparacao.os, 'startfile', create=True) as abrir:
                self.assertFalse(preparacao.preparar_abertura(base))
                abrir.assert_called_once_with(str(base / 'INSTALAR_TUDO.bat'))

    def test_bibliotecas_instaladas_nao_abrem_instalador(self):
        with tempfile.TemporaryDirectory() as pasta, \
                patch.object(preparacao, 'WINDOWS', True), \
                patch.object(preparacao, 'dependencias_prontas', return_value=True), \
                patch.object(preparacao.os, 'startfile', create=True) as abrir:
            self.assertTrue(preparacao.preparar_abertura(Path(pasta)))
            abrir.assert_not_called()

    def test_versao_antiga_de_excel_tambem_pede_preparacao(self):
        with patch.object(preparacao.importlib, 'import_module', return_value=Mock()), \
                patch.object(preparacao, 'version', side_effect=lambda nome: '3.0.10' if nome == 'openpyxl' else '12.3.0'):
            self.assertFalse(preparacao.dependencias_prontas())

    def test_pacote_incompleto_exibe_qual_arquivo_falta(self):
        with tempfile.TemporaryDirectory() as pasta, \
                patch.object(preparacao, 'WINDOWS', True), \
                patch.object(preparacao, 'dependencias_prontas', return_value=False):
            with self.assertRaisesRegex(RuntimeError, 'INSTALAR_TUDO.bat'):
                preparacao.preparar_abertura(Path(pasta))


if __name__ == '__main__':
    unittest.main()
