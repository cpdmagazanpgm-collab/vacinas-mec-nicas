import csv
import ctypes
import os
import re
import sys
import tempfile
import unittest
import zipfile
from dataclasses import replace
from datetime import date
from decimal import Decimal
from pathlib import Path
from unittest.mock import Mock, patch
from xml.etree import ElementTree as ET

from PIL import Image, ImageChops

BASE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE))
from app.dados import importar, montar_produto, numero, moeda, identificador, ErroDados, Produto
from app.etiquetas import renderizar, para_zpl, ConfigEtiqueta, mensagem_promocao, ErroEtiqueta
from app.impressoras import WindowsPrinter, ErroImpressao


def produto():
    return Produto('34640380', 'DIPIRONA PRATI 1G C/4CPR (G)', Decimal('3.90'), 'LEVE_PAGUE',
                   quantidade=3, pague=2, combo=Decimal('7.80'), fim=date(2026, 1, 18))


def decode_zpl(payload):
    text = payload.decode('ascii')
    width = int(re.search(r'\^PW(\d+)', text).group(1))
    height = int(re.search(r'\^LL(\d+)', text).group(1))
    image = Image.new('1', (width, height), 1)
    fragments = re.findall(r'\^FO0,(\d+)\^GFA,(\d+),(\d+),(\d+),([0-9A-F]+)\^FS', text)
    assert fragments
    covered = 0
    for y, n, count, row_bytes, raw in fragments:
        y, n, count, row_bytes = int(y), int(n), int(count), int(row_bytes)
        data = bytes.fromhex(raw)
        assert len(data) == n == count <= 99999
        assert y == covered
        assert row_bytes == (width + 7) // 8
        assert len(data) % row_bytes == 0
        decoded = Image.frombytes('1', (row_bytes * 8, n // row_bytes), bytes(255 - b for b in data))
        image.paste(decoded.crop((0, 0, width, decoded.height)), (0, y))
        covered += decoded.height
    assert covered == height
    return image, len(fragments)


class DadosTests(unittest.TestCase):
    def test_planilha_original_todos_os_blocos(self):
        path = BASE / 'planilhas' / 'ISDIN_OUTUBRO_ORIGINAL.xlsx'
        r = importar(path)
        self.assertEqual(len(r.produtos), 14)
        self.assertEqual(r.erros, [])
        self.assertEqual(len({p.codigo for p in r.produtos}), 14)
        self.assertEqual(r.produtos[0].codigo, '32556306')
        self.assertEqual(r.produtos[0].ean, '8429420197985')
        self.assertEqual(moeda(r.produtos[0].unitario), '99,90')
        self.assertEqual(moeda(r.produtos[0].combo), '173,83')
        self.assertEqual(moeda(r.produtos[0].medio), '86,91')
        self.assertEqual(r.produtos[0].quantidade, 2)
        self.assertEqual(r.produtos[-1].tipo, 'OFERTA')
        self.assertEqual(moeda(r.produtos[-1].oferta), '44,95')
        self.assertTrue(all(p.fim == date(2026, 10, 31) for p in r.produtos))
        self.assertEqual([p.tipo for p in r.produtos].count('SEGUNDA_UNIDADE'), 13)

    def test_modelo_exportado_preserva_preco_codigo_data(self):
        original = importar(BASE / 'planilhas' / 'ISDIN_OUTUBRO_ORIGINAL.xlsx').produtos
        converted = importar(BASE / 'planilhas' / 'MODELO_ENCANTA_CLIENTE.xlsx')
        self.assertEqual(converted.erros, [])
        self.assertEqual(len(original), len(converted.produtos))
        for a, b in zip(original, converted.produtos):
            self.assertEqual((a.codigo, a.ean, a.descricao, a.fim, a.inicio, a.tipo),
                             (b.codigo, b.ean, b.descricao, b.fim, b.inicio, b.tipo))
            for field in ('unitario', 'combo', 'medio', 'oferta'):
                left, right = getattr(a, field), getattr(b, field)
                self.assertEqual(moeda(left) if left is not None else None, moeda(right) if right is not None else None)

    def test_valores_brasileiros_e_arredondamento(self):
        self.assertEqual(numero('R$ 1.234,56'), Decimal('1234.56'))
        self.assertEqual(numero('1.234'), Decimal('1234'))
        self.assertEqual(moeda(Decimal('99.517')), '99,52')
        self.assertEqual(moeda(Decimal('173.82600000000002')), '173,83')
        self.assertEqual(moeda(Decimal('7.8')), '7,80')
        self.assertEqual(identificador(8429420197985), '8429420197985')
        self.assertEqual(identificador(1234, '00000000'), '00001234')
        self.assertEqual(identificador('001234'), '001234')
        for val in ('NaN', 'Infinity', '', 'erro'):
            with self.assertRaises(ErroDados):
                numero(val, 'Preço', True)

    def test_leve_pague_nao_confunde_quantidade_com_copias(self):
        p = montar_produto({'codigo':'34640380','descricao':'DIPIRONA PRATI 1G C/4CPR (G)',
            'unitario':'3,90','acao':'Leve 3 Unidades e Pague 2','fim':'18/01/2026'})
        self.assertEqual(p.combo, Decimal('7.80'))
        self.assertEqual((p.quantidade, p.pague, p.copias), (3, 2, 1))
        self.assertEqual(mensagem_promocao(p), 'LEVE 3 UNIDADES\nE PAGUE 2')

    def test_combo_padroes_das_imagens(self):
        p = montar_produto({'codigo':'32497857','descricao':'PROBID C/30 CPS','unitario':'105,90',
            'acao':'COMBO','quantidade':2,'combo':'179,80','medio':'89,90','fim':'31/10/2026'})
        self.assertEqual(p.tipo, 'COMBO')
        self.assertEqual(mensagem_promocao(p), 'LEVE DUAS UNIDADES\nPOR R$ 89,90 CADA')

    def test_sem_validade_de_oferta_ou_combo_contraditorio(self):
        with self.assertRaises(ErroDados):
            montar_produto({'codigo':'123','descricao':'PRODUTO','unitario':10,'acao':'REBAIXA','rebaixa':5})
        with self.assertRaises(ErroDados):
            replace(produto(), combo=Decimal('11.70')).validar()
        with self.assertRaises(ErroDados):
            montar_produto({'codigo':'123','descricao':'PRODUTO','unitario':10,'acao':'COMBO','combo':15,'fim':'31/10/2026'})
        with self.assertRaises(ErroDados):
            montar_produto({'codigo':'123','descricao':'PRODUTO','unitario':10,'acao':'MISTERIOSA','fim':'31/10/2026'})

    def test_periodo_inclusive(self):
        p = produto()
        self.assertEqual(p.situacao(date(2026, 1, 18)), 'Vigente')
        self.assertEqual(p.situacao(date(2026, 1, 19)), 'Vencida')
        p.inicio = date(2026, 1, 17)
        self.assertEqual(p.situacao(date(2026, 1, 16)), 'Programada')
        p.inicio = date(2026, 1, 19)
        with self.assertRaises(ErroDados):
            p.validar()

    def test_csv_acento_repeticao_e_linha_invalida(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp)/'entrada.csv'
            headers = ['CÓDIGO','DESCRIÇÃO','PV ATUAL','TIPO PROMOÇÃO','PREÇO REBAIXA','PERÍODO FINAL','ETIQUETAS']
            with path.open('w',encoding='utf-8-sig',newline='') as f:
                w = csv.writer(f,delimiter=';')
                w.writerow(headers)
                w.writerow(['000123','PRODUTO A','10,00','OFERTA','8,50','31/10/2026','2'])
                w.writerow(headers)
                w.writerow(['BAD','PRODUTO B','erro','OFERTA','8,00','31/10/2026','1'])
                w.writerow(['000123','PRODUTO C','10,00','OFERTA','8,00','31/10/2026','1'])
            r=importar(path)
            self.assertEqual((len(r.produtos),len(r.erros),len(r.avisos)),(2,1,1))
            self.assertEqual((r.produtos[0].codigo,r.produtos[0].copias),('000123',2))

    def test_formula_sem_cache_aparece_em_relatorio(self):
        source=BASE/'planilhas'/'MODELO_ENCANTA_CLIENTE.xlsx'
        with tempfile.TemporaryDirectory() as temp:
            dest=Path(temp)/'sem_cache.xlsx'
            ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
            with zipfile.ZipFile(source) as z, zipfile.ZipFile(dest,'w') as out:
                for item in z.infolist():
                    raw=z.read(item.filename)
                    if item.filename=='xl/worksheets/sheet1.xml':
                        root=ET.fromstring(raw)
                        cell=root.find('.//m:c[@r="D6"]',ns)
                        for child in list(cell):cell.remove(child)
                        cell.attrib.pop('t',None)
                        ET.SubElement(cell,'{'+ns['m']+'}f').text='99.9'
                        raw=ET.tostring(root,encoding='utf-8',xml_declaration=True)
                    out.writestr(item,raw)
            r=importar(dest)
            self.assertEqual(len(r.produtos),13)
            self.assertTrue(any('fórmula sem resultado salvo' in e for e in r.erros))


class ImpressaoTests(unittest.TestCase):
    def test_arte_e_zpl_cabem_na_zt231_e_preservam_todos_os_pixels(self):
        products=importar(BASE/'planilhas'/'ISDIN_OUTUBRO_ORIGINAL.xlsx').produtos+[produto()]
        for dpi,ppm in ((203,8),(300,12)):
            for p in products:
                with self.subTest(dpi=dpi,codigo=p.codigo):
                    image=renderizar(p,ConfigEtiqueta(dpi=dpi, largura_mm=130, altura_mm=70))
                    self.assertEqual(image.size,(130*ppm,70*ppm))
                    self.assertGreater(image.convert('L').getextrema()[1],0)
                    for angle in (Image.Transpose.ROTATE_90,Image.Transpose.ROTATE_270):
                        rotated=image.transpose(angle)
                        payload=para_zpl(rotated,3)
                        decoded,fields=decode_zpl(payload)
                        self.assertEqual(decoded.size,(70*ppm,130*ppm))
                        self.assertLessEqual(decoded.width,104*ppm)
                        self.assertEqual(rotated.tobytes(),decoded.tobytes())
                        self.assertEqual(fields,1 if dpi==203 else 2)
                        self.assertIn(b'^PQ3,0,1,N',payload)

    def test_zpl_bit_padding_e_tipos_de_midia(self):
        image=Image.new('1',(13,5),1)
        image.putpixel((0,0),0)
        image.putpixel((12,4),0)
        for name,cmd in [('Configurada na impressora',None),('Intervalo entre etiquetas (GAP)',b'^MNY'),('Marca preta',b'^MNM'),('Contínua',b'^MNN')]:
            payload=para_zpl(image,1,name)
            decoded,_=decode_zpl(payload)
            self.assertEqual(image.tobytes(),decoded.tobytes())
            if cmd:self.assertIn(cmd,payload)
            else:self.assertNotIn(b'^MN',payload)

    def test_layout_erro_legivel_e_modelo_sem_logo(self):
        p=produto()
        a=renderizar(p)
        b=renderizar(p,ConfigEtiqueta(mostrar_logo=False))
        self.assertIsNotNone(ImageChops.difference(a,b).getbbox())
        for config in (ConfigEtiqueta(dpi=600),ConfigEtiqueta(margem_mm=6),ConfigEtiqueta(deslocamento_x_mm=float('nan')),ConfigEtiqueta(largura_mm=130, altura_mm=70, deslocamento_x_mm=5)):
            with self.assertRaises(ErroEtiqueta):renderizar(p,config)
        with self.assertRaises(ErroEtiqueta):renderizar(replace(p,descricao='W'*180))

    def test_spooler_nao_reenvia_lote_e_trata_escrita_parcial(self):
        class Spool:
            def __init__(self,fail=False):self.data=bytearray();self.aborted=False;self.closed=False;self.fail=fail
            def OpenPrinterW(self,*args):return 1
            def StartDocPrinterW(self,*args):return 123
            def StartPagePrinter(self,*args):return 1
            def WritePrinter(self,handle,buf,count,written):
                if self.fail:return 0
                n=min(count,7)
                ctypes.cast(written,ctypes.POINTER(ctypes.c_ulong)).contents.value=n
                self.data.extend(ctypes.string_at(buf,n))
                return 1
            def EndPagePrinter(self,*args):return 1
            def EndDocPrinter(self,*args):return 1
            def AbortPrinter(self,*args):self.aborted=True;return 1
            def ClosePrinter(self,*args):self.closed=True;return 1
        printer=object.__new__(WindowsPrinter)
        printer.spool=Spool()
        payload=b'X'*80000+b'END'
        self.assertEqual(printer.enviar_raw('Zebra',[payload]),123)
        self.assertEqual(printer.spool.data,payload)
        self.assertTrue(printer.spool.closed)
        printer.spool=Spool(fail=True)
        with patch.object(printer,'_error',return_value=ErroImpressao('falha de envio')):
            with self.assertRaises(ErroImpressao):printer.enviar_raw('Zebra',[b'ABC'])
        self.assertTrue(printer.spool.aborted)
        self.assertTrue(printer.spool.closed)

    def test_driver_assinaturas_em_windows(self):
        if os.name!='nt':self.skipTest('Requer Windows para conferir estruturas nativas')
        from app.impressoras import DEVMODE
        self.assertEqual(ctypes.sizeof(DEVMODE),220)
        self.assertEqual(DEVMODE.dmFields.offset,72)
        self.assertEqual(DEVMODE.dmPaperWidth.offset,82)


if __name__=='__main__':
    unittest.main(verbosity=2)
