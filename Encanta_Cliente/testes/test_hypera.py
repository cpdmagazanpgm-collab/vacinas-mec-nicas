import sys
import unittest
from pathlib import Path
from unittest.mock import patch

from PIL import ImageOps

BASE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE))
from app.dados import ErroDados, importar, montar_produto, moeda
from app.etiquetas import ConfigEtiqueta, mensagem_promocao, para_zpl, renderizar
from app.impressoras import girar_imagem
from test_aplicativo import decode_zpl


# Controle independente dos 26 registros da planilha enviada.
# código, quantidade levada, paga (0 = combo comum), unitário, combo, cada.
EXPECTED = [
    ('34659420', 2, 0, '8,90', '11,80', '5,90'),
    ('34148469', 2, 0, '8,90', '13,80', '6,90'),
    ('31018491', 2, 0, '10,50', '15,80', '7,90'),
    ('30100860', 2, 0, '9,90', '17,40', '8,70'),
    ('33745161', 2, 0, '22,90', '39,92', '19,96'),
    ('31018688', 2, 0, '23,90', '37,92', '18,96'),
    ('33755078', 2, 0, '20,90', '36,12', '18,06'),
    ('31447490', 2, 0, '23,90', '38,28', '19,14'),
    ('33939543', 2, 0, '24,90', '39,66', '19,83'),
    ('33990492', 2, 0, '26,90', '43,34', '21,67'),
    ('33186952', 2, 0, '74,90', '115,90', '57,95'),
    ('33603600', 2, 0, '97,81', '158,80', '79,40'),
    ('33603553', 2, 0, '118,79', '192,86', '96,43'),
    ('33754896', 2, 0, '28,90', '47,72', '23,86'),
    ('33754934', 2, 0, '28,90', '47,72', '23,86'),
    ('546780', 3, 2, '8,50', '17,00', '5,67'),
    ('148717', 4, 3, '3,00', '9,00', '2,25'),
    ('30203090', 4, 3, '3,00', '9,00', '2,25'),
    ('2388022', 4, 3, '3,00', '9,00', '2,25'),
    ('30203112', 4, 3, '3,00', '9,00', '2,25'),
    ('3242463', 5, 4, '4,50', '18,00', '3,60'),
    ('3242455', 5, 4, '4,50', '18,00', '3,60'),
    ('153184', 5, 4, '4,50', '18,00', '3,60'),
    ('34889930', 6, 5, '4,50', '22,50', '3,75'),
    ('34889833', 3, 2, '158,90', '317,80', '105,93'),
    ('34889914', 3, 2, '158,90', '317,80', '105,93'),
]


def row(**kwargs):
    result = {'codigo': '000123', 'descricao': 'PRODUTO DE TESTE', 'unitario': '10,00',
              'acao': 'L3P2 (%)', 'fim': '31/10/2026'}
    result.update(kwargs)
    return result


class HyperaTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.importacao = importar(BASE / 'planilhas/HYPERA_OUTUBRO_ORIGINAL.xlsx')
        cls.produtos = cls.importacao.produtos

    def test_26_produtos_correspondem_as_regras_e_valores_da_planilha(self):
        self.assertEqual(self.importacao.erros, [])
        self.assertEqual(len(self.produtos), 26)
        for p, (codigo, taken, paid, normal, combo, each) in zip(self.produtos, EXPECTED):
            with self.subTest(codigo=codigo):
                self.assertEqual((p.codigo, p.quantidade, p.pague or 0), (codigo, taken, paid))
                self.assertEqual(p.tipo, 'LEVE_PAGUE' if paid else 'COMBO')
                self.assertEqual((moeda(p.unitario), moeda(p.combo), moeda(p.medio)), (normal, combo, each))
                self.assertEqual(p.copias, 1)
                self.assertEqual(p.fim.strftime('%d/%m/%Y'), '15/10/2026' if codigo == '30100860' else '31/10/2026')
                if paid:
                    self.assertEqual(mensagem_promocao(p), f'LEVE {taken} UNIDADES\nE PAGUE {paid}\n(R$ {each} CADA)')
                else:
                    self.assertEqual(mensagem_promocao(p), f'LEVE DUAS UNIDADES\nPOR R$ {each} CADA')

    def test_abreviaturas_genericas_preservam_leve_pague_e_copias(self):
        for taken in range(2, 7):
            for paid in range(1, taken):
                for action in (f'L{taken}P{paid} (%)', f'l {taken} p {paid}',
                               f'LEVE {taken} UNIDADES E PAGUE {paid}', f'LEVE {taken} PAGUE {paid}'):
                    with self.subTest(action=action):
                        p = montar_produto(row(acao=action, copias=7))
                        self.assertEqual((p.tipo, p.quantidade, p.pague, p.copias), ('LEVE_PAGUE', taken, paid, 7))
                        self.assertEqual(moeda(p.combo), f'{paid * 10},00')

    def test_combos_comuns_de_2_a_6_unidades(self):
        for taken, word in ((2, 'DUAS'), (3, 'TRÊS'), (4, 'QUATRO'), (5, 'CINCO'), (6, 'SEIS')):
            p = montar_produto(row(acao=f'LEVE {taken} UNIDADES POR (R$)',
                                  rebaixa=f'COMBO: {taken} UND POR R$ {taken * 8},00 - R$ 8,00 CADA',
                                  combo=taken * 8, medio=8))
            self.assertEqual((p.tipo, p.quantidade, p.pague), ('COMBO', taken, None))
            self.assertEqual(mensagem_promocao(p), f'LEVE {word} UNIDADES\nPOR R$ 8,00 CADA')
            renderizar(p)

    def test_regras_e_precos_contraditorios_nao_sao_impressos(self):
        cases = [row(quantidade=4), row(pague=1), row(rebaixa='COMBO: 4 UND POR R$ 20,00'),
                 row(rebaixa='L4P3'), row(acao='L3P2 e L4P3'), row(acao='L3PX'),
                 row(acao='L3P3'), row(combo=30), row(combo=20, medio=10),
                 row(combo=20, medio=0), row(combo=20, medio=-1)]
        for item in cases:
            with self.subTest(item=item), self.assertRaises(ErroDados):
                montar_produto(item)

    def test_arredondamento_independente_preserva_total_e_preco_cada(self):
        for item, total, each in (
            (row(unitario='8,50', combo='17,00', medio='5,67'), '17,00', '5,67'),
            (row(acao='COMBO', quantidade=6, combo='33,31', medio='5,55'), '33,31', '5,55'),
            (row(acao='COMBO', quantidade=2, combo='173,83', medio='86,91', unitario=100), '173,83', '86,91'),
        ):
            p = montar_produto(item)
            self.assertEqual((moeda(p.combo), moeda(p.medio)), (total, each))

    def test_26_etiquetas_12x6_preservam_pixels_textos_e_precos_no_zpl(self):
        from app.etiquetas import _texto, _preco
        for dpi, ppm in ((203, 8), (300, 12)):
            config = ConfigEtiqueta(dpi=dpi)
            for p in self.produtos:
                with self.subTest(dpi=dpi, codigo=p.codigo):
                    with patch('app.etiquetas._texto', wraps=_texto) as texts, patch('app.etiquetas._preco', wraps=_preco) as prices:
                        image = renderizar(p, config)
                    self.assertEqual(image.size, (120 * ppm, 60 * ppm))
                    self.assertIn(mensagem_promocao(p), [call.args[1] for call in texts.call_args_list])
                    self.assertIn(f'LEVE {p.quantidade} POR APENAS:', [call.args[1] for call in texts.call_args_list])
                    self.assertEqual([call.args[1] for call in prices.call_args_list], [p.unitario, p.combo])
                    for angle in (90, 270):
                        rotated = girar_imagem(image, angle)
                        decoded, _ = decode_zpl(para_zpl(rotated, 2))
                        self.assertEqual(decoded.tobytes(), rotated.tobytes())

    def test_todos_os_textos_encaixam_nos_tamanhos_e_modelos(self):
        for width, height in ((120, 60), (130, 70), (55, 35), (80, 40)):
            for dpi, ppm in ((203, 8), (300, 12)):
                for p in self.produtos:
                    for logo in (True, False):
                        with self.subTest(size=(width, height), dpi=dpi, codigo=p.codigo, logo=logo):
                            image = renderizar(p, ConfigEtiqueta(dpi=dpi, largura_mm=width, altura_mm=height,
                                                                mostrar_logo=logo, escala_percentual=80))
                            self.assertEqual(image.size, (width * ppm, height * ppm))
                            self.assertEqual(ImageOps.invert(image.convert('L')).getbbox(),
                                             (ppm, ppm, image.width - ppm, image.height - ppm))


if __name__ == '__main__':
    unittest.main()
