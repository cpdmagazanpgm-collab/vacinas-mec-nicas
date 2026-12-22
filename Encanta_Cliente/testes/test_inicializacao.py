"""A inicialização tem um único ponto de entrada: ABRIR.bat."""
import re
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[2]
REMOVIDOS = ('INSTALAR_TUDO', 'CRIAR_ATALHO')
TEXTOS = ('*.py', '*.txt', '*.bat', 'Encanta_Cliente/*.html', 'Encanta_Cliente/app/*.py')


class InicializacaoTests(unittest.TestCase):
    def test_unico_bat(self):
        self.assertEqual([p.name for p in RAIZ.glob('*.bat')], ['ABRIR.bat'])

    def test_sem_citacao_aos_removidos(self):
        for padrao in TEXTOS:
            for arquivo in RAIZ.glob(padrao):
                texto = arquivo.read_text(encoding='utf-8')
                for nome in REMOVIDOS:
                    self.assertNotIn(nome, texto, arquivo.name)

    def test_bat_com_crlf_e_rotulos_validos(self):
        bruto = (RAIZ / 'ABRIR.bat').read_bytes()
        self.assertEqual(bruto.count(b'\n'), bruto.count(b'\r\n'))
        texto = bruto.decode('ascii')
        rotulos = set(re.findall(r'^:(\w+)', texto, re.M))
        self.assertLessEqual(set(re.findall(r'\bgoto :?(\w+)', texto)), rotulos)


if __name__ == '__main__':
    unittest.main()
