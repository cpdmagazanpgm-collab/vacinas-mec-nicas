import ctypes
import sys
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from PIL import Image, ImageOps

BASE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE))
from app.dados import importar
from app.etiquetas import ConfigEtiqueta, ErroEtiqueta, renderizar
from app.impressoras import WindowsPrinter, ErroImpressao, girar_imagem, DEVMODE
from test_aplicativo import decode_zpl


class TamanhoTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.produtos = importar(BASE / 'planilhas' / 'ISDIN_OUTUBRO_ORIGINAL.xlsx').produtos

    def test_12x6_todos_produtos_em_203_e_300_dpi(self):
        printer = object.__new__(WindowsPrinter)
        def enviar(_, chunks, *args):
            return list(chunks)
        printer.enviar_raw = enviar
        for dpi, ppm in ((203, 8), (300, 12)):
            config = ConfigEtiqueta(dpi=dpi)
            self.assertEqual(config.tamanho_rolo(), (60, 120))
            for produto in self.produtos:
                with self.subTest(dpi=dpi, codigo=produto.codigo):
                    image = renderizar(produto, config)
                    self.assertEqual(image.size, (120 * ppm, 60 * ppm))
                    payload = printer.enviar_zpl('Zebra', [(image, 2)], rotacao=config.rotacao_automatica)[0]
                    decoded, _ = decode_zpl(payload)
                    self.assertEqual(decoded.size, (60 * ppm, 120 * ppm))
                    self.assertEqual(decoded.tobytes(), girar_imagem(image, 90).tobytes())
                    self.assertIn(b'^PQ2,0,1,N', payload)

    def test_medidas_menores_personalizadas_e_orientacoes(self):
        printer = object.__new__(WindowsPrinter)
        printer.enviar_raw = lambda _, chunks, *args: list(chunks)
        for width, height in ((55, 35), (80.5, 40.5), (130, 70)):
            for dpi, ppm in ((203, 8), (300, 12)):
                config = ConfigEtiqueta(dpi=dpi, largura_mm=width, altura_mm=height)
                image = renderizar(self.produtos[0], config)
                self.assertEqual(image.size, (round(width * ppm), round(height * ppm)))
                for angle in (0, 90, 180, 270):
                    if (height if angle in (90, 270) else width) > 104:
                        with self.assertRaises(ErroEtiqueta):
                            config.tamanho_rolo(angle)
                        continue
                    decoded, _ = decode_zpl(printer.enviar_zpl('Zebra', [(image, 1)], rotacao=angle)[0])
                    rotated = girar_imagem(image, angle)
                    self.assertEqual(decoded.size, rotated.size)
                    self.assertEqual(decoded.tobytes(), rotated.tobytes())
        self.assertEqual(ConfigEtiqueta(largura_mm=55, altura_mm=35).rotacao_automatica, 0)

    def test_reduzir_arte_preserva_papel_borda_e_centraliza_conteudo(self):
        a = renderizar(self.produtos[0])
        b = renderizar(self.produtos[0], ConfigEtiqueta(escala_percentual=80))
        self.assertEqual(a.size, b.size)
        # A borda fica no papel; medimos a redução usando somente o conteúdo interno.
        self.assertEqual(ImageOps.invert(a.convert('L')).getbbox(), (8, 8, 952, 472))
        self.assertEqual(ImageOps.invert(b.convert('L')).getbbox(), (8, 8, 952, 472))
        inner = (20, 20, a.width - 20, a.height - 20)
        box_a = ImageOps.invert(a.crop(inner).convert('L')).getbbox()
        box_b = ImageOps.invert(b.crop(inner).convert('L')).getbbox()
        for axis in (0, 1):
            length_a, length_b = box_a[axis + 2] - box_a[axis], box_b[axis + 2] - box_b[axis]
            self.assertAlmostEqual(length_b / length_a, .8, delta=.02)
            center_a = (box_a[axis] + box_a[axis + 2]) / 2 + 20
            center_b = (box_b[axis] + box_b[axis + 2]) / 2 + 20
            self.assertAlmostEqual(center_b - b.size[axis] / 2,
                                   (center_a - a.size[axis] / 2) * .8, delta=2)
        for produto in self.produtos:
            self.assertEqual(renderizar(produto, ConfigEtiqueta(escala_percentual=80)).size, (960, 480))
        for width, height in ((120, 60), (130, 70), (55, 35), (80.5, 40.5)):
            for dpi, ppm in ((203, 8), (300, 12)):
                for percent in (100, 80, 25):
                    for margin in (0, 2):
                        with self.subTest(width=width, height=height, dpi=dpi, percent=percent, margin=margin):
                            image = renderizar(self.produtos[0], ConfigEtiqueta(
                                dpi=dpi, largura_mm=width, altura_mm=height,
                                escala_percentual=percent, margem_mm=margin))
                            ink = ImageOps.invert(image.convert('L')).getbbox()
                            inset = round((1 + margin) * ppm)
                            self.assertEqual(ink, (inset, inset, image.width - inset, image.height - inset))
                            x0, y0, x1, y1 = ink
                            for edge in (image.crop((x0, y0, x1, y0 + 1)), image.crop((x0, y1 - 1, x1, y1)),
                                         image.crop((x0, y0, x0 + 1, y1)), image.crop((x1 - 1, y0, x1, y1))):
                                self.assertEqual(edge.getextrema(), (0, 0))

    def test_medidas_e_escala_invalidas_nao_geram_etiqueta(self):
        for config in (ConfigEtiqueta(largura_mm=0), ConfigEtiqueta(altura_mm=-1),
                       ConfigEtiqueta(largura_mm=120, altura_mm=110),
                       ConfigEtiqueta(largura_mm=float('nan')), ConfigEtiqueta(escala_percentual=0),
                       ConfigEtiqueta(escala_percentual=101), ConfigEtiqueta(escala_percentual=float('inf'))):
            with self.subTest(config=config), self.assertRaises(ErroEtiqueta):
                renderizar(self.produtos[0], config)

    def test_driver_recebe_medidas_e_escala_100_do_papel(self):
        printer = object.__new__(WindowsPrinter)
        def properties(window, handle, name, output, source, flags):
            if flags == 0:
                return ctypes.sizeof(DEVMODE)
            if flags == 2:
                mode = ctypes.cast(output, ctypes.POINTER(DEVMODE)).contents
                mode.dmSize = ctypes.sizeof(DEVMODE)
                mode.dmScale = 150
            return 1
        printer.spool = Mock()
        printer.spool.DocumentPropertiesW.side_effect = properties
        for roll in ((60, 120), (35, 55)):
            result = printer._devmode(None, 'Zebra', roll)
            mode = ctypes.cast(result, ctypes.POINTER(DEVMODE)).contents
            self.assertEqual((mode.dmPaperWidth, mode.dmPaperLength), (roll[0] * 10, roll[1] * 10))
            self.assertEqual(mode.dmScale, 100)
            self.assertTrue(mode.dmFields & 0x10)

    def test_driver_desenha_no_tamanho_fisico_selecionado(self):
        printer = object.__new__(WindowsPrinter)
        printer._open = Mock(return_value=1)
        printer._devmode = Mock(return_value=None)
        printer.spool = Mock()
        printer.gdi = Mock()
        dpi = 203
        caps = {88: dpi, 90: dpi, 110: round(60 * dpi / 25.4), 111: round(120 * dpi / 25.4),
                112: 0, 113: 0, 8: round(60 * dpi / 25.4), 10: round(120 * dpi / 25.4)}
        printer.gdi.GetDeviceCaps.side_effect = lambda dc, index: caps[index]
        printer.gdi.StartDocW.return_value = 77
        printer.gdi.StartPage.return_value = 1
        printer.gdi.EndPage.return_value = 1
        printer.gdi.EndDoc.return_value = 1
        image = renderizar(self.produtos[0])
        with patch('PIL.ImageWin.Dib') as dib:
            job = printer.enviar_driver('Zebra', [(image, 1)], rotacao=90, tamanho_mm=(120, 60))
        self.assertEqual(job, 77)
        printer._devmode.assert_called_once_with(1, 'Zebra', (60, 120))
        self.assertEqual(dib.call_args.args[0].size, (480, 960))
        self.assertEqual(dib.return_value.draw.call_args.args[1], (0, 0, caps[110], caps[111]))

    def test_driver_nao_pode_ignorar_escala_100_e_ampliar(self):
        printer = object.__new__(WindowsPrinter)
        def properties(window, handle, name, output, source, flags):
            if flags == 0:
                return ctypes.sizeof(DEVMODE)
            if flags == 10:
                ctypes.cast(output, ctypes.POINTER(DEVMODE)).contents.dmScale = 150
            return 1
        printer.spool = Mock()
        printer.spool.DocumentPropertiesW.side_effect = properties
        with self.assertRaisesRegex(ErroImpressao, 'escala diferente de 100%'):
            printer._devmode(None, 'Zebra', (60, 120))

    def test_driver_que_ignora_medida_nao_amplia_para_a4(self):
        printer = object.__new__(WindowsPrinter)
        printer._open = Mock(return_value=1)
        printer._devmode = Mock(return_value=None)
        printer.spool = Mock()
        printer.gdi = Mock()
        caps = {88: 300, 90: 300, 110: round(210 * 300 / 25.4), 111: round(297 * 300 / 25.4)}
        printer.gdi.GetDeviceCaps.side_effect = lambda dc, index: caps[index]
        with self.assertRaisesRegex(ErroImpressao, '60 × 120 mm'):
            printer.enviar_driver('Zebra', [(renderizar(self.produtos[0]), 1)], rotacao=90, tamanho_mm=(120, 60))
        printer.gdi.StartDocW.assert_not_called()
        printer.spool.ClosePrinter.assert_called_once()


if __name__ == '__main__':
    unittest.main()
