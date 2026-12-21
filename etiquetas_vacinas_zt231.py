#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Etiquetas de vacinas FarmaLÍDER para Zebra ZT231 de 203 dpi (8 pontos/mm).

Aplicativo independente. Não depende do pacote app do Encanta Cliente.
Lê Excel, LibreOffice e CSV sem alterar a planilha. Dependências: Pillow e xlrd para XLS.
Uso: python etiquetas_vacinas_zt231.py [--planilha arquivo.xlsx]
"""
from __future__ import annotations

import argparse
import base64
import copy
import csv
import dataclasses
import datetime as dt
import io
import itertools
import json
import math
import os
from pathlib import Path
import posixpath
import queue
import re
import socket
import sys
import threading
import traceback
import unicodedata
import uuid
import zipfile
import xml.etree.ElementTree as ET
from functools import lru_cache

APP_DIR = Path(__file__).resolve().parent
APP_NAME = 'Etiquetas Vacinas ZT231'
VERSION = '1.3'
DOTS_MM = 8
PRINT_DPI = DOTS_MM * 25.4
RENDER_SCALE = 3
MAX_WIDTH_DOTS = 832  # 104 mm, especificação da ZT231 de 203 dpi.
LOGO_PNG_B64 = 'iVBORw0KGgoAAAANSUhEUgAAAQQAAAA2CAAAAAAEprjEAAAI90lEQVR4nNVba4xVVxX+1j73zgyvGQboTLFAoC1ISaEpxraAYFTKo1qN1pZGaqIFawhp9YeNaaw21mgCQjVCsElD6gPrqzSorZrSEGpKY4gNDGCLfVgKqa1AKe/HvXfO549zzn6cu8+9587cmYzf/Lj77LX2Xmt9+73PGSH6AKuQ9KX8EINquMQ9E0SURjAAPuXCnkrz6io0pH1wVrl5pmtgZ0sYdTY1zxXsOxX9BuURhSB8bKWn7K7Qk6kKNwJ7ykAIqCJbpCC97WPbEjHzowRJd34530D5/NDVS0pg7H+XnAlBcCSl8YafVkUSEvkf934lEBWZy+/ZlsQDawilnWwSjIGUQBJybi2T/BYAiFpia3zKT8II8jmvgGyEhDUCQNrHPdHvEOtip+a4igQRGf0H8tHRJMnJOpZ1WsNPwnSy2ysQNkBCDwSQy5oSZD1crV1c5Qp+upr8xwKLHR2KQD7wup1T3eB+gbTnJ6FXAKh/Ny/QWjAunnUFd0u8JOsu4gSk8IWsNSOt6ojyktANAEubGGgtOL7bMH398Tjn6qqYGibhPCXnZkkAZ480oAiSVS5INaxKPFCVhI/amzUdHvHbO61cO+xj43JulhYIgIfz6fYbD+iVPs26fjZ9IpOEa0kyNJ3rPiMKGRbNU0fefUJkeZBgdiM9rmCVdtwszd+swWZw3Cpsst8m+YLFbN45AZ7lyq0ZgtnlKPP3cUawIK1jWq/1uiRiK1uuuNcpIBXXWquWTPG64MPNVXqKJO9unISPA1CPVOeXUhYnkCQ7TVTnHC9NwCKC/6RJQMy0ecqk/LncJAAInnEMCcmT5mlZXhIEAEZ3doxyIOc3utakGGlbgZHnTfDuaSvwxrDeYjaTBPFl1sCwkPfbftrdj3lJ8Fft+Bg+CgBvxdot5dKJggKE7AYkHidHABwiyTOTAAQXUlYOCiCKH9MGul3528Z0AyQIFpHksAzxnLwkHM1BQjRvHI0TKxL3ouxY44Oi3RdAzqXtbALkCiuqV12xab8gJwkiwI4aaoIO5iVhit/EyioSQJITAVS8JCQaUVKV03a2ALI6e6tkBPfmJAHzaqvJLcxNgiCJqxYSt2ENd2EIYIEVeZIUz5K7TAFlq8EzSSh7c1MBOufwMx6NlvakijqRnUzs1D80GxIkIkGA2/grBZQihVMA7jPKqroGAfiWdjJIi33svOlnAHJNaJed7lPSFdcKKx60awBgTWbgFrpIliVpegUcJUQbW2bbBQokybmiN63R1lzfdck9rq1tXhJGeknA7hqO6q5Wn4RQHxlVyq7G31J7VtlK8g6pWsHiZNGQcAjAd0iW0rve2dZ6nhqAM6qbkFmjoaqXGdGMm3TypTok2MtXFgkXojZUIkopSZQE6RWs2yQTyecSZYGIElUQESVAy/PupsYfx0aTOcJPQtXgNSJrlSnWJGG1M54EUL7bFABywHmKtS0Xngaw1mgkm9hYKQDEnM/HA8KLmYFo35XpIum+mODBVNmn7VrHpC34jtKbVziPkw8T+PuNVWp//Awwd5epHRhxFoAiWi7p3JkH9Nlv02qgZ1YcByEhEIQQczmsCAk3fyXxSCYqScrKhk+ac7R1uJSMq4CVHQFACAjhRz6Nqa/rEiH+Nd2k4wpTOH9lOqcV/rVBOaXPAbif5J8B/NKrZI2TCoAV5GcF2OY0dRszzvbklz3jxDmNdNW4WjN6v7Cf1sfVpCILQqbh2nXzzdPkeDaaVDVvebZK3wbQ65s+vpQdSJv9EDtrsuRxZl6yMr26aqJH+EjQ86WF/cMB+Z6HBHfwt0HPi8Ndpa/rpHRZ3pMsAPiTVp0KoJSxsxP79HQyLvAhndPaS5IbMglMkZDejtlvoGb3+FyYCYAPZlQ/avl1BVG9gEomNAIXjMItQQVro+S7Qvwwzo7H4vDTwK0zHiqXiLAQvgag2Ou3A/umrCP6ve2lOOMHD0S/a/1OCrDJnTq6/pukwqhT6Ib4q2rzNDeJom+HS3J9+n1UC6MN3GNGZ7joJXuiSRIIZpI8kfZX8XZ/HMtZTk8J10QPo5xe58Pn7aaeQlrbLokuQHR4baiaEUmSZwGg3SsKIhYEIgIRvEfyehF7oyJiXY7r5G4Au0iyRyCASPR+TIpzONIXiciznKYF0W56AQBRX7T98XMg75CBLlyy6UqcizkKCwz8b/GmAsCrXlEFu7btrVxAoMAKiqUxADrnOVcn8yCL4+QNEiTXYz+5qVCeCwCzwpd/c+BY7J6oyouYXKgeEEUUb0ZXe1iObkfnAEBLBRhzZLijN9vrZfFy4KoCQgaAXIyqmBagNwAYX7dGg+XwlFB8L3OHLESw9hvNq40AjnVh8F4qNAGnRxfSt5v9QgEAugF8uJm1DizGLm1yry0ACITA6ebWO3A43v5eXtVzGcerNBSwQ4XImvuGIMa15NHad9WkS8jJARTwUC8A8Nk+uzW00PtzVZTbZ71xuLW+bgyzjVi8/9qB8Gkw8eRX3ycw4eC0BsspoCNaF2TmnXV0hzA2dioJZNmJaS+QRxrlAELrzk3e8X/SMoRR/vWP9kr0qnTpzy7ray0kXzYsFAbhi6QmYdXlOgbB9Zf6UxVIcqtFSnymGMLYvDCOPGq75e/2u8b4TOO8Ki3KU/2udwDwfOd4HXmEr+1tTs3Wwc49vxVfa46B/qLy5pPznI+PBUBhdlM/ITM3Baec273o08+uHzfTViOo7LzDnH+d5tlysenGnCuX7YvTxyihABOXPDw4q0b5+8f3vRhSfIc5mXTXXb53ac1A+sr6/Y/u999iC9g6vWPjjOZ+1l45fGjDkQuv+M+wQiGEs6ZvKXqkTYQ34kXbAUBqH6/HqA0LA2kZlvMfHlhBqRTueebkuHXFmp/KRx4JZNwjy/NV3X9kjZMzvxufK7zkpqr6WzoBgCDREHH0M1Fc+NShul8BNBn1Pubc8Zd1dXpEfyEUClbO7140gEbquZBTsWfX1ldOXJLk9lv801duax1jOz8xf35HwzUMCHKTkML23TcsAZGnk0QjZeQ/J/TN0iCgryS4YPyXVBr//b/gf5mklTfIbJD3AAAAAElFTkSuQmCC'
PRESETS = {
    'cada_40x25': 'Cada adesivo 40 × 25 mm · duas colunas',
    'par_40x25': 'Par inteiro 40 × 25 mm · duas metades',
}
ORIENTATIONS = {'horizontal': 'Horizontal', 'vertical': 'Vertical'}
NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

try:
    from PIL import Image, ImageDraw, ImageFont, ImageOps
except ImportError:
    Image = ImageDraw = ImageFont = ImageOps = None


def need_pillow():
    if Image is None:
        raise RuntimeError('Pillow não está instalado. Execute INSTALAR_TUDO.bat primeiro.')


def normalized(value):
    text = unicodedata.normalize('NFKD', str(value or ''))
    return re.sub(r'[^A-Z0-9]+', ' ', ''.join(c for c in text if not unicodedata.combining(c)).upper()).strip()


def clean_text(value):
    return re.sub(r'\s+', ' ', str(value if value is not None else '')).strip()


def cell_text(value):
    if value is None:
        return ''
    if isinstance(value, (dt.date, dt.datetime)):
        return value.strftime('%d/%m/%Y')
    if isinstance(value, (int, float)):
        return str(int(value)) if float(value).is_integer() else str(value)
    return clean_text(value)


def parse_month(value, date1904=False):
    """Retorna MM/AA; não calcula fabricação a partir da validade."""
    if value is None or value == '':
        return ''
    if isinstance(value, (dt.datetime, dt.date)):
        return value.strftime('%m/%y')
    if isinstance(value, (int, float)):
        epoch = dt.datetime(1904, 1, 1) if date1904 else dt.datetime(1899, 12, 30)
        if not 1 <= value <= 100000:
            raise ValueError('Data numérica fora do intervalo esperado.')
        return (epoch + dt.timedelta(days=value)).strftime('%m/%y')
    text = clean_text(value)
    if re.fullmatch(r'\d{5}(?:\.0+)?', text):
        return parse_month(float(text), date1904)
    try:
        return dt.datetime.fromisoformat(text.replace('Z', '+00:00')).strftime('%m/%y')
    except ValueError:
        pass
    month_names = {'JAN': 1, 'FEV': 2, 'FEB': 2, 'MAR': 3, 'ABR': 4, 'APR': 4,
                   'MAI': 5, 'MAY': 5, 'JUN': 6, 'JUL': 7, 'AGO': 8, 'AUG': 8,
                   'SET': 9, 'SEP': 9, 'OUT': 10, 'OCT': 10, 'NOV': 11, 'DEZ': 12,
                   'DEC': 12, 'DIC': 12, 'ENE': 1}
    named = re.fullmatch(r'([A-Za-zÀ-ÿ]+)[\s./-]+(\d{2}|\d{4})', text)
    if named and normalized(named.group(1))[:3] in month_names:
        month = month_names[normalized(named.group(1))[:3]]
        return f'{month:02d}/{int(named.group(2)) % 100:02d}'
    for fmt in ('%d/%m/%Y', '%d/%m/%y', '%Y-%m-%d', '%Y-%m-%d %H:%M:%S',
                '%m/%Y', '%m/%y', '%m-%Y', '%m-%y', '%Y-%m', '%Y/%m',
                '%d.%m.%Y', '%d-%m-%Y', '%m.%Y', '%m.%y'):
        try:
            return dt.datetime.strptime(text, fmt).strftime('%m/%y')
        except ValueError:
            pass
    raise ValueError('Use MM/AA, MM/AAAA ou DD/MM/AAAA.')


def valid_month(value):
    try:
        return bool(parse_month(value))
    except (ValueError, OverflowError):
        return False


def month_number(value):
    month, year = parse_month(value).split('/')
    return 2000 * 12 + int(year) * 12 + int(month)


def parse_qty(value):
    if value is None or clean_text(value) == '':
        return 0
    if isinstance(value, str) and re.fullmatch(r'[1-9]\d{0,2}(?:[.,]\d{3})+', value.strip()):
        raise ValueError('Quantidade com separador ambíguo. Use um inteiro sem separador de milhar, por exemplo 1000.')
    try:
        n = float(str(value).replace(',', '.'))
    except ValueError as exc:
        raise ValueError('Quantidade deve ser um número inteiro.') from exc
    if not math.isfinite(n) or n < 0 or not n.is_integer():
        raise ValueError('Quantidade deve ser um inteiro maior ou igual a zero.')
    return int(n)


@dataclasses.dataclass
class Record:
    id: str = dataclasses.field(default_factory=lambda: uuid.uuid4().hex)
    aba: str = ''
    linha: int = 0
    rms: str = ''
    ean: str = ''
    descricao: str = ''
    nome: str = ''
    complemento: str = ''
    fabricante: str = ''
    fabricacao: str = ''
    validade: str = ''
    lote: str = ''
    quantidade: int = 0
    incluir: bool = False
    conferido: bool = False
    data_aplicacao: str = ''
    assinatura: str = ''
    observacao: str = ''
    validade_origem: str = ''
    quantidade_origem: str = ''
    modelo: str = 'completo'


@dataclasses.dataclass
class Config:
    preset: str = 'cada_40x25'
    intervalo_mm: float = 2.0
    deslocamento_x_mm: float = 0.0
    deslocamento_y_mm: float = 0.0
    vias: int = 2
    contorno: bool = True
    cidade: str = 'PARAGOMINAS - PARÁ'
    logo_path: str = ''
    conexao: str = 'Windows / USB'
    impressora: str = ''
    ip: str = ''
    porta: int = 9100
    orientacao: str = 'horizontal'
    fonte_pt: float = 5.0
    fonte_negrito: bool = False
    exigir_dados_completos: bool = False

    def dimensions(self):
        rotated = self.orientacao == 'vertical'
        if self.preset == 'par_40x25':
            return 160, 200, 0, rotated
        if self.preset != 'cada_40x25':
            raise ValueError('Modelo de bobina desconhecido.')
        return 320, 200, int(round(self.intervalo_mm * DOTS_MM)), rotated

    def check(self):
        if self.orientacao not in ORIENTATIONS:
            raise ValueError('Escolha a orientação Horizontal ou Vertical.')
        vals = (self.intervalo_mm, self.deslocamento_x_mm, self.deslocamento_y_mm, self.fonte_pt)
        if not all(math.isfinite(v) for v in vals):
            raise ValueError('Informe apenas números finitos nos ajustes.')
        if not 0 <= self.intervalo_mm <= 20:
            raise ValueError('O espaço entre colunas deve estar entre 0 e 20 mm.')
        if not -5 <= self.deslocamento_x_mm <= 5 or not -5 <= self.deslocamento_y_mm <= 5:
            raise ValueError('Os deslocamentos devem estar entre -5 e 5 mm.')
        if self.vias not in (1, 2):
            raise ValueError('Escolha uma ou duas vias por unidade.')
        if not 2 <= self.fonte_pt <= 24:
            raise ValueError('O tamanho da fonte deve estar entre 2 e 24 pontos. Padrão: Arial 5 pt.')
        w, h, gap, rotated = self.dimensions()
        if 2 * w + gap > MAX_WIDTH_DOTS:
            raise ValueError('A largura total ultrapassa os 104 mm da ZT231 de 203 dpi.')
        if not 1 <= self.porta <= 65535:
            raise ValueError('Porta de rede inválida.')
        return w, h, gap, rotated


def is_subtitle_model(record):
    return record.modelo == 'complemento' or (record.modelo == 'automatico' and bool(record.complemento))


def missing_fields(record, require_review=True):
    missing = []
    if not record.nome.strip():
        missing.append('nome da vacina/produto')
    if not record.fabricante.strip():
        missing.append('fabricante')
    if not record.lote.strip():
        missing.append('lote')
    for key, label in (('nome', 'nome'), ('fabricante', 'fabricante'), ('lote', 'lote')):
        if str(getattr(record, key)).lstrip().startswith('#'):
            missing.append(label + ' com erro na planilha')
    if not valid_month(record.validade):
        missing.append('validade')
    if not is_subtitle_model(record) and not valid_month(record.fabricacao):
        missing.append('fabricação')
    if record.fabricacao and not valid_month(record.fabricacao):
        if 'fabricação' not in missing:
            missing.append('fabricação inválida')
    if valid_month(record.fabricacao) and valid_month(record.validade):
        if month_number(record.fabricacao) > month_number(record.validade):
            missing.append('fabricação posterior à validade')
    if record.quantidade <= 0:
        missing.append('quantidade')
    if require_review and not record.conferido:
        missing.append('conferência dos dados')
    return missing


# O leitor detecta os formatos e associa os campos pelo cabeçalho, sem usar o nome do arquivo.
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))
from leitura_planilhas import (FIELDS as IMPORT_FIELDS, FILE_TYPES, HEADER_ALIASES,
                              find_header, mapping_from_row, header_field,
                              validate_mapping, read_xlsx, read_workbook, read_csv, column_index)

MODEL_OPTIONS = {'completo': 'Completo · modelo da foto',
                 'fabricacao': 'Fabricante + fabricação',
                 'complemento': 'Complemento + fabricante (foto BEXSERO)',
                 'automatico': 'Automático (modelos anteriores)'}


def description_fields(description):
    """Sugere texto exclusivamente a partir da descrição. Usuário deve conferir."""
    text = clean_text(description).upper()
    # Grafias já presentes na planilha, sem consulta a cadastros externos.
    match = re.search(r'\b(MERCK\s+SHARP|SANOFI|PFIZER|PZIFER|GSK|MSD|MDS|ABBOT|TAKEDA|MDLVSHN|BIOCON|CEPALAB|WAMA)(?=\s|\+|$)', text)
    manufacturer = match.group(0) if match else ''
    title = re.split(r'(?<![A-Z])VAC\b|\bVA\s+C\b', text, maxsplit=1)[0].strip()
    if title == text:
        title = re.sub(r'\s*\+\s*GV.*$', '', text)
        if manufacturer:
            title = title.rsplit(manufacturer, 1)[0].strip()
    subtitle = ''
    # No modelo BEXSERO, o complemento também está na descrição, com erro de digitação.
    if re.search(r'\bMENI[N]?GITE\s+B\b', text):
        subtitle = 'MENINGITE B'
    return title, manufacturer, subtitle


def records_from_sheet(sheet_name, rows, date1904=False, *, header_row=None, mapping=None,
                       data_start=None, data_end=None):
    if mapping is None:
        header_row, mapping = find_header(rows)
    if not mapping:
        raise ValueError('Não foi possível identificar as colunas. Use Associar colunas no importador.')
    validate_mapping(mapping)
    header_row = header_row or 0
    first = data_start if data_start is not None else header_row + 1
    if first < 1 or (data_end and data_end < first):
        raise ValueError('Confira a primeira e a última linha de dados.')
    records = []
    notices = []
    for rn, cells in rows:
        if rn < first or (data_end and rn > data_end):
            continue
        raw = {key: cells.get(col, '') for key, col in mapping.items()}
        # Cabeçalhos repetidos entre páginas não se tornam produtos.
        if sum(header_field(value) == key for key, value in raw.items()) >= 2:
            continue
        if not any(v != '' for v in raw.values()):
            continue
        description = cell_text(raw.get('descricao'))
        if normalized(description).startswith(('TOTAL', 'RESPONSAVEIS', 'FARMACEUTICO')):
            continue
        name, maker, subtitle = description_fields(description)
        note = []
        if 'quantidade' not in mapping:
            note.append('Coluna de quantidade não informada. Preencha a quantidade antes de imprimir.')
        explicit_maker = cell_text(raw.get('fabricante'))
        if explicit_maker and maker and normalized(explicit_maker) != normalized(maker):
            note.append(f'Fabricante da coluna ({explicit_maker}) difere da descrição ({maker}). Confira com a embalagem.')
        if (explicit_maker or maker) in ('PZIFER', 'MDS', 'ABBOT'):
            note.append('Grafia do fabricante na planilha: ' + (explicit_maker or maker) + '. Confira antes de imprimir.')
        try:
            quantity = parse_qty(raw.get('quantidade'))
        except ValueError as exc:
            quantity = 0
            note.append(str(exc))
        expiry, manufacturing = '', ''
        for field in ('validade', 'fabricacao'):
            val = raw.get(field, '')
            try:
                parsed = parse_month(val, date1904)
            except (ValueError, OverflowError):
                parsed = cell_text(val)
                note.append(field + ' não reconhecida: ' + parsed)
            if field == 'validade':
                expiry = parsed
            else:
                manufacturing = parsed
        if not description and not cell_text(raw.get('nome')):
            name = ''
            note.append('Linha com dados de estoque, mas sem identificação do produto. Não foi associada à linha anterior.')
        if raw.get('quantidade', '') == '':
            note.append('QTD vazia na planilha. Não foi presumida quantidade 1.')
        record = Record(
            aba=sheet_name, linha=rn, rms=cell_text(raw.get('rms')), ean=cell_text(raw.get('ean')),
            descricao=description, nome=cell_text(raw.get('nome')) or name,
            complemento=cell_text(raw.get('complemento')) or subtitle,
            fabricante=explicit_maker or maker,
            fabricacao=manufacturing, validade=expiry, lote=cell_text(raw.get('lote')),
            quantidade=quantity, incluir=bool((description or raw.get('nome')) and quantity > 0),
            observacao=' '.join(note), validade_origem=cell_text(raw.get('validade')),
            quantidade_origem=cell_text(raw.get('quantidade')),
            data_aplicacao=cell_text(raw.get('data_aplicacao')), assinatura=cell_text(raw.get('assinatura')),
        )
        records.append(record)
        if note:
            notices.append(f'{sheet_name}, linha {rn}: ' + ' '.join(note))
    return records, notices


def split_record(records, record_id, quantity):
    original = next(r for r in records if r.id == record_id)
    if not 1 <= quantity < original.quantidade:
        raise ValueError('Separe pelo menos 1 unidade e deixe pelo menos 1 na linha original.')
    new = copy.deepcopy(original)
    new.id = uuid.uuid4().hex
    new.quantidade = quantity
    new.lote = ''
    new.fabricacao = ''
    new.conferido = False
    new.observacao = ('Lote separado da mesma linha de origem. Confira a validade deste lote. ' + new.observacao).strip()
    original.quantidade -= quantity
    original.conferido = False
    records.insert(records.index(original) + 1, new)
    return new


def storage_dir():
    folder = Path(os.environ.get('LOCALAPPDATA', str(Path.home()))) / 'EtiquetasVacinasZT231'
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def write_session(path, records, config, source=''):
    target = Path(path)
    payload = {'app': APP_NAME, 'versao': VERSION, 'planilha_origem': str(source),
               'configuracao': dataclasses.asdict(config),
               'registros': [dataclasses.asdict(r) for r in records]}
    temp = target.with_name(target.name + '.tmp')
    temp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding='utf-8')
    os.replace(temp, target)


def read_session(path):
    data = json.loads(Path(path).read_text(encoding='utf-8-sig'))
    if data.get('app') != APP_NAME or not isinstance(data.get('registros'), list):
        raise ValueError('Este arquivo não é uma sessão deste aplicativo.')
    rf = {f.name for f in dataclasses.fields(Record)}
    cf = {f.name for f in dataclasses.fields(Config)}
    records = [Record(**{k: v for k, v in item.items() if k in rf}) for item in data['registros']]
    ids = set()
    for record in records:
        record.quantidade = parse_qty(record.quantidade)
        if data.get('versao') in ('1.0', '1.1', '1.2') and record.modelo == 'automatico':
            record.modelo = 'completo'
        if record.id in ids:
            record.id = uuid.uuid4().hex
        ids.add(record.id)
    config = Config(**{k: v for k, v in data.get('configuracao', {}).items() if k in cf})
    config.check()
    return records, config, data.get('planilha_origem', '')


@lru_cache(maxsize=1)
def default_logo():
    need_pillow()
    return Image.open(io.BytesIO(base64.b64decode(LOGO_PNG_B64))).convert('L')


def label_font_source(bold=False):
    need_pillow()
    windows = Path(os.environ.get('WINDIR', 'C:/Windows')) / 'Fonts'
    arial = 'arialbd.ttf' if bold else 'arial.ttf'
    fallback = 'DejaVuSans-Bold.ttf' if bold else 'DejaVuSans.ttf'
    candidates = [(windows / arial, 'Arial'), (windows / arial.upper(), 'Arial'),
                  (APP_DIR / 'assets' / arial, 'Arial'),
                  (APP_DIR / 'assets' / fallback, 'DejaVu Sans'),
                  (Path('/usr/share/fonts/truetype/dejavu') / fallback, 'DejaVu Sans')]
    for candidate, family in candidates:
        if candidate.is_file():
            return str(candidate), family
    try:
        found = ImageFont.truetype(arial, 12)
        return found.path, 'Arial'
    except OSError as exc:
        raise RuntimeError('Fonte não encontrada. Extraia a pasta assets do ZIP junto com o aplicativo.') from exc


@lru_cache(maxsize=160)
def label_font(size, bold=False):
    return ImageFont.truetype(label_font_source(bold)[0], size)


def point_pixels(points, scale=1):
    return max(1, int(round(float(points) * PRINT_DPI / 72 * scale)))


def put_text(draw, xy, text, max_width, *, dimensions, points, bold=False, center=False, wrap=False, row_height=39):
    """Desenha pontos tipográficos reais. Não estica, não corta nem reduz a fonte escolhida."""
    text = clean_text(text).upper()
    width, height = dimensions
    font = label_font(point_pixels(points, RENDER_SCALE), bold)
    allowed = max_width * width / 454 * RENDER_SCALE
    lines = [text]
    if draw.textlength(text, font=font) > allowed:
        lines = []
        current = ''
        for word in text.split():
            candidate = (current + ' ' + word).strip()
            if draw.textlength(candidate, font=font) <= allowed:
                current = candidate
            else:
                if not current or not wrap:
                    raise ValueError(f'O texto “{text}” não cabe com fonte {points:g} pt. Diminua o tamanho ou edite o texto.')
                lines.append(current)
                current = word
        if current:
            lines.append(current)
        if len(lines) > 2 or any(draw.textlength(line, font=font) > allowed for line in lines):
            raise ValueError(f'O texto “{text}” não cabe com fonte {points:g} pt. Diminua o tamanho ou edite o texto.')
    x = xy[0] * width / 454 * RENDER_SCALE
    y = xy[1] * height / 360 * RENDER_SCALE
    x, y = round(x), round(y)
    font_bbox = draw.textbbox((0, 0), 'Ag', font=font, anchor='lt')
    line_step = font_bbox[3] - font_bbox[1] + 2 * RENDER_SCALE
    placements = []
    for index, line in enumerate(lines):
        lx = round(x - draw.textlength(line, font=font) / 2) if center else x
        ly = y + index * line_step
        bbox = draw.textbbox((lx, ly), line, font=font, anchor='lt')
        if bbox[0] < 0 or bbox[1] < 0 or bbox[2] > width * RENDER_SCALE or bbox[3] > height * RENDER_SCALE:
            raise ValueError(f'A fonte {points:g} pt ultrapassa a área da etiqueta. Diminua o tamanho.')
        if xy[1] >= 116 and bbox[3] > min(height * RENDER_SCALE - 3, (xy[1] + row_height) * height / 360 * RENDER_SCALE):
            raise ValueError(f'A fonte {points:g} pt não cabe na altura das linhas. Diminua o tamanho.')
        placements.append((lx, ly, line))
    for lx, ly, line in placements:
        draw.text((lx, ly), line, fill=0, font=font, anchor='lt')


def render_label(record, config):
    """Mantém a disposição do modelo, com Arial em pontos reais e letras sem deformação."""
    need_pillow()
    w, h, gap, rotated = config.check()
    ref_w, ref_h = 454, 360
    canvas = Image.new('L', (ref_w * 3, ref_h * 3), 255)
    logo = default_logo().copy()
    if config.logo_path:
        with Image.open(config.logo_path).convert('RGBA') as rgba:
            bg = Image.new('RGBA', rgba.size, 'white')
            bg.alpha_composite(rgba)
            logo = bg.convert('L')
    logo.thumbnail((260 * 3, 54 * 3), Image.Resampling.LANCZOS)
    # Aumenta também a imagem de referência, cuja resolução é menor que a área de trabalho.
    ratio = min(260 * 3 / logo.width, 54 * 3 / logo.height)
    logo = logo.resize((round(logo.width * ratio), round(logo.height * ratio)), Image.Resampling.LANCZOS)
    canvas.paste(logo, ((canvas.width - logo.width) // 2, 40 * 3))
    upright_size = (h, w) if rotated else (w, h)
    canvas = canvas.resize((upright_size[0] * RENDER_SCALE, upright_size[1] * RENDER_SCALE), Image.Resampling.LANCZOS)
    draw = ImageDraw.Draw(canvas)
    def text(xy, value, width=412, center=False, size=None, wrap=False):
        put_text(draw, xy, value, width, dimensions=upright_size,
                 points=size if size is not None else config.fonte_pt,
                 bold=config.fonte_negrito, center=center, wrap=wrap,
                 row_height=32 if record.modelo == 'completo' and record.complemento else 39)
    # Na referência a cidade é menor que os dados. O tamanho dos dados continua
    # em pontos físicos e não é reduzido silenciosamente para caber.
    text((227, 105), config.cidade, 440, center=True, size=config.fonte_pt * 0.65)
    extra = record.modelo == 'completo' and bool(record.complemento)
    name_y, maker_y, dates_y, lot_y, application_y, signature_y = (
        (132, 198, 231, 264, 297, 330) if extra else (137, 177, 217, 258, 298, 331))
    text((24, name_y), 'VACINA: ' + (record.nome or '________'), wrap=True)
    if extra:
        text((24, 165), record.complemento, wrap=True)
    if is_subtitle_model(record):
        text((24, maker_y), record.complemento or '________', wrap=True)
        left = 'FAB.: ' + (record.fabricante or '_____')
    else:
        text((24, maker_y), 'FABRICANTE: ' + (record.fabricante or '_____'), wrap=True)
        left = 'FAB.: ' + (parse_month(record.fabricacao) if valid_month(record.fabricacao) else '__/__')
    text((24, dates_y), left, 212)
    val = parse_month(record.validade) if valid_month(record.validade) else '__/__'
    text((236, dates_y), 'VAL.: ' + val, 210)
    text((24, lot_y), 'LOTE: ' + (record.lote or '________'))
    if record.data_aplicacao:
        text((24, application_y), 'DATA: ' + record.data_aplicacao)
    else:
        text((24, application_y), 'DATA:', 146)
        text((184, application_y), '/', 50)
        text((261, application_y), '/', 50)
    text((24, signature_y), 'ASS.: ' + record.assinatura)
    canvas = canvas.resize(upright_size, Image.Resampling.LANCZOS)
    if rotated:
        canvas = canvas.transpose(Image.Transpose.ROTATE_90)
    return canvas.point(lambda v: 255 if v >= 165 else 0, mode='1')


def move_without_crop(image, dx, dy):
    """Deslocamento que recusa cortar qualquer pixel preto do conteúdo."""
    bbox = ImageOps.invert(image.convert('L')).getbbox()
    if bbox and (bbox[0] + dx < 0 or bbox[1] + dy < 0 or
                 bbox[2] + dx > image.width or bbox[3] + dy > image.height):
        raise ValueError('O deslocamento cortaria conteúdo. Diminua o ajuste ou calibre a impressora.')
    moved = Image.new('1', image.size, 1)
    moved.paste(image, (dx, dy))
    return moved


def render_pair(pair, config, alignment=False):
    w, h, gap, rotated = config.check()
    image = Image.new('1', (2 * w + gap, h), 1)
    for i, record in enumerate(pair):
        if record is None:
            continue
        label = render_label(record, config)
        dx = round(config.deslocamento_x_mm * DOTS_MM)
        dy = round(config.deslocamento_y_mm * DOTS_MM)
        label = move_without_crop(label, dx, dy)
        image.paste(label, (i * (w + gap), 0))
    draw = ImageDraw.Draw(image)
    if config.contorno:
        if config.preset == 'par_40x25':
            draw.rounded_rectangle((1, 1, image.width - 2, h - 2), radius=8, outline=0, width=1)
        else:
            for i, record in enumerate(pair):
                if record is not None:
                    x = i * (w + gap)
                    draw.rounded_rectangle((x + 1, 1, x + w - 2, h - 2), radius=8, outline=0, width=1)
    return image


def render_alignment(config):
    need_pillow()
    w, h, gap, rotated = config.check()
    image = Image.new('1', (2 * w + gap, h), 1)
    draw = ImageDraw.Draw(image)
    font = label_font(12)
    for i in range(2):
        x = i * (w + gap)
        draw.rectangle((x + 4, 4, x + w - 5, h - 5), outline=0)
        draw.line((x + w // 2, 10, x + w // 2, h - 11), fill=0)
        draw.line((x + 10, h // 2, x + w - 11, h // 2), fill=0)
        draw.rectangle((x + 12, 12, x + w - 13, 52), fill=1)
        draw.text((x + 16, 16), 'TESTE ' + str(i + 1), font=font, fill=0)
        draw.text((x + 16, 33), f'{w // 8} x {h // 8} mm', font=font, fill=0)
    return image


def active_records(records):
    return [r for r in records if r.incluir and r.quantidade > 0]


def iter_pairs(records, config):
    """QTD é estoque de unidades. Vias é multiplicador explícito; última coluna ímpar fica vazia."""
    pending = []
    for record in active_records(records):
        for _ in range(record.quantidade * config.vias):
            pending.append(record)
            if len(pending) == 2:
                yield tuple(pending)
                pending = []
    if pending:
        yield pending[0], None


def validate_job(records, config):
    config.check()
    selected = active_records(records)
    if not selected:
        raise ValueError('Marque pelo menos um produto com quantidade maior que zero.')
    included_zero = [r for r in records if r.incluir and r.quantidade <= 0]
    if included_zero:
        raise ValueError('Há linhas marcadas com quantidade zero. Corrija ou desmarque essas linhas.')
    problems = []
    for r in selected:
        if config.exigir_dados_completos:
            missing = missing_fields(r)
        else:
            # O preenchimento dos campos e a conferência são opcionais. Valores
            # fornecidos continuam sendo verificados para não sair uma data
            # inválida, um erro de fórmula ou texto cortado na etiqueta.
            missing = []
            for key, label in (('validade', 'validade'), ('fabricacao', 'fabricação')):
                if getattr(r, key) and not valid_month(getattr(r, key)):
                    missing.append(label + ' inválida; corrija ou deixe em branco')
            for key, label in (('nome', 'nome'), ('fabricante', 'fabricante'), ('lote', 'lote')):
                if str(getattr(r, key)).lstrip().startswith('#'):
                    missing.append(label + ' contém erro da planilha; corrija ou deixe em branco')
            if not r.nome.strip():
                missing.append('identificação do produto')
            if valid_month(r.fabricacao) and valid_month(r.validade) and month_number(r.fabricacao) > month_number(r.validade):
                missing.append('fabricação posterior à validade; confira as datas')
        if missing:
            problems.append(f'{r.nome or "Sem nome"} ({r.aba}, linha {r.linha}): ' + ', '.join(missing))
    if problems:
        title = 'Complete os dados antes de gerar a impressão:' if config.exigir_dados_completos else 'Confira os valores informados antes de imprimir:'
        raise ValueError(title + '\n\n' + '\n'.join(problems[:12]) +
                         (f'\n... e mais {len(problems) - 12} linha(s).' if len(problems) > 12 else ''))
    # Valida todos os textos e ajustes antes de enviar o primeiro byte à impressora.
    for r in selected:
        render_pair((r, r), config)
    return selected


def image_to_zpl(image):
    """^GFA ASCII: bits 1 representam pontos pretos; preenche bits de sobra com branco."""
    image = image.convert('1')
    width, height = image.size
    if not 1 <= width <= MAX_WIDTH_DOTS:
        raise ValueError('Largura ZPL inválida.')
    row_bytes = (width + 7) // 8
    raw = bytearray(b ^ 255 for b in image.tobytes())
    if width % 8:
        mask = (255 << (8 - width % 8)) & 255
        for y in range(height):
            raw[y * row_bytes + row_bytes - 1] &= mask
    count = len(raw)
    header = f'^XA\n^PON^PMN^LRN^LH0,0^LS0^LT0\n^MNW\n^PW{width}\n^LL{height}\n^PR2\n'
    graphic = f'^FO0,0^GFA,{count},{count},{row_bytes},' + raw.hex().upper() + '^FS\n'
    return (header + graphic + '^PQ1,0,1,N\n^XZ\n').encode('ascii')


def job_chunks(records, config):
    cache = {}
    for pair in iter_pairs(records, config):
        key = tuple(r.id if r else None for r in pair)
        if key not in cache:
            cache[key] = image_to_zpl(render_pair(pair, config))
        yield cache[key]


def export_zpl(path, records, config):
    validate_job(records, config)
    target = Path(path)
    temp = target.with_name(target.name + '.tmp')
    count = 0
    try:
        with temp.open('wb') as stream:
            for block in job_chunks(records, config):
                stream.write(block)
                count += 1
        os.replace(temp, target)
    finally:
        if temp.exists():
            temp.unlink()
    return count


def windows_api():
    if os.name != 'nt':
        raise RuntimeError('Impressão por fila Windows disponível apenas no Windows. Exporte ZPL ou use rede.')
    import ctypes as C
    from ctypes import wintypes as W
    api = C.WinDLL('winspool.drv', use_last_error=True)
    api.OpenPrinterW.argtypes = [W.LPWSTR, C.POINTER(W.HANDLE), W.LPVOID]
    api.OpenPrinterW.restype = W.BOOL
    api.ClosePrinter.argtypes = [W.HANDLE]
    api.ClosePrinter.restype = W.BOOL
    api.StartDocPrinterW.argtypes = [W.HANDLE, W.DWORD, W.LPVOID]
    api.StartDocPrinterW.restype = W.DWORD
    api.StartPagePrinter.argtypes = [W.HANDLE]
    api.StartPagePrinter.restype = W.BOOL
    api.EndPagePrinter.argtypes = [W.HANDLE]
    api.EndPagePrinter.restype = W.BOOL
    api.EndDocPrinter.argtypes = [W.HANDLE]
    api.EndDocPrinter.restype = W.BOOL
    api.AbortPrinter.argtypes = [W.HANDLE]
    api.AbortPrinter.restype = W.BOOL
    api.WritePrinter.argtypes = [W.HANDLE, W.LPVOID, W.DWORD, C.POINTER(W.DWORD)]
    api.WritePrinter.restype = W.BOOL
    api.EnumPrintersW.argtypes = [W.DWORD, W.LPWSTR, W.DWORD, W.LPVOID, W.DWORD,
                                 C.POINTER(W.DWORD), C.POINTER(W.DWORD)]
    api.EnumPrintersW.restype = W.BOOL
    return C, W, api


def list_printers():
    if os.name != 'nt':
        return []
    C, W, api = windows_api()
    class Info4(C.Structure):
        _fields_ = [('pPrinterName', W.LPWSTR), ('pServerName', W.LPWSTR), ('Attributes', W.DWORD)]
    needed, returned = W.DWORD(), W.DWORD()
    api.EnumPrintersW(6, None, 4, None, 0, C.byref(needed), C.byref(returned))
    if not needed.value:
        return []
    buf = C.create_string_buffer(needed.value)
    if not api.EnumPrintersW(6, None, 4, buf, len(buf), C.byref(needed), C.byref(returned)):
        raise C.WinError(C.get_last_error())
    items = C.cast(buf, C.POINTER(Info4))
    return sorted(items[i].pPrinterName for i in range(returned.value))


def send_windows(printer, chunks):
    C, W, api = windows_api()
    class DocInfo(C.Structure):
        _fields_ = [('pDocName', W.LPWSTR), ('pOutputFile', W.LPWSTR), ('pDatatype', W.LPWSTR)]
    handle = W.HANDLE()
    if not api.OpenPrinterW(printer, C.byref(handle), None):
        raise C.WinError(C.get_last_error())
    started = False
    try:
        info = DocInfo(APP_NAME, None, 'RAW')
        job_id = api.StartDocPrinterW(handle, 1, C.byref(info))
        if not job_id:
            raise C.WinError(C.get_last_error())
        started = True
        if not api.StartPagePrinter(handle):
            raise C.WinError(C.get_last_error())
        for chunk in chunks:
            offset = 0
            while offset < len(chunk):
                block = chunk[offset:offset + 65536]
                buf = C.create_string_buffer(block)
                written = W.DWORD()
                if not api.WritePrinter(handle, buf, len(block), C.byref(written)):
                    raise C.WinError(C.get_last_error())
                if written.value == 0:
                    raise OSError('A fila não recebeu mais bytes. Verifique a impressora antes de reenviar.')
                offset += written.value
        if not api.EndPagePrinter(handle) or not api.EndDocPrinter(handle):
            raise C.WinError(C.get_last_error())
        started = False
        return f'Enviado à fila {printer}. Trabalho nº {job_id}.'
    except Exception as exc:
        if started:
            api.AbortPrinter(handle)
        raise RuntimeError(str(exc) + '\nO envio pode ter sido parcial. Confira a fila antes de tentar novamente.') from exc
    finally:
        api.ClosePrinter(handle)


def send_network(host, port, chunks):
    if not host.strip() or any(ch in host for ch in '/\\\r\n'):
        raise ValueError('Informe somente o IP ou nome da impressora, sem http://.')
    started = False
    try:
        with socket.create_connection((host.strip(), port), timeout=10) as sock:
            sock.settimeout(20)
            for chunk in chunks:
                started = True
                sock.sendall(chunk)
    except OSError as exc:
        extra = '\nO envio pode ter sido parcial. Confira a impressora antes de reenviar.' if started else ''
        raise RuntimeError('Falha na conexão com a impressora: ' + str(exc) + extra) from exc
    return f'Enviado para {host}:{port}. Confira a saída da impressora.'


def export_review_csv(path, records):
    keys = ['aba', 'linha', 'rms', 'ean', 'descricao', 'nome', 'complemento', 'fabricante',
            'fabricacao', 'validade', 'lote', 'quantidade', 'incluir', 'conferido',
            'data_aplicacao', 'assinatura', 'observacao', 'validade_origem', 'quantidade_origem']
    with open(path, 'w', encoding='utf-8-sig', newline='') as stream:
        writer = csv.DictWriter(stream, fieldnames=keys + ['pendencias'], delimiter=';')
        writer.writeheader()
        for record in records:
            row = {key: getattr(record, key) for key in keys}
            # Evita que textos de lote/descrição sejam interpretados como fórmulas no Excel.
            for key, val in row.items():
                if isinstance(val, str) and val.startswith(('=', '+', '-', '@')):
                    row[key] = "'" + val
            row['pendencias'] = ', '.join(missing_fields(record))
            writer.writerow(row)


def pair_at(records, config, page_index):
    selected = active_records(records)
    result = []
    for wanted in (page_index * 2, page_index * 2 + 1):
        start = 0
        found = None
        for record in selected:
            end = start + record.quantidade * config.vias
            if start <= wanted < end:
                found = record
                break
            start = end
        result.append(found)
    return tuple(result)


def preview_dimensions(image_size, viewport_size, padding=12):
    """Cabe no espaço disponível, preservando a proporção e sem alterar a arte de impressão."""
    iw, ih = image_size
    vw, vh = viewport_size
    aw, ah = max(1, int(vw) - 2 * padding), max(1, int(vh) - 2 * padding)
    scale = min(aw / iw, ah / ih)
    return max(1, min(aw, round(iw * scale))), max(1, min(ah, round(ih * scale)))


def bounded_window_size(work_size, preferred=(1360, 890)):
    width, height = work_size
    return min(preferred[0], max(200, width - 24)), min(preferred[1], max(200, height - 60))


def fit_window(window, preferred=(1360, 890)):
    left, top = 0, 0
    width, height = window.winfo_screenwidth(), window.winfo_screenheight()
    if os.name == 'nt':
        try:
            import ctypes as C
            from ctypes import wintypes as W
            class MonitorInfo(C.Structure):
                _fields_ = [('cbSize', W.DWORD), ('rcMonitor', W.RECT), ('rcWork', W.RECT), ('dwFlags', W.DWORD)]
            api = C.WinDLL('user32', use_last_error=True)
            api.MonitorFromWindow.argtypes = [W.HWND, W.DWORD]
            api.MonitorFromWindow.restype = W.HANDLE
            api.GetMonitorInfoW.argtypes = [W.HANDLE, C.POINTER(MonitorInfo)]
            api.GetMonitorInfoW.restype = W.BOOL
            info = MonitorInfo()
            info.cbSize = C.sizeof(info)
            handle = api.MonitorFromWindow(window.winfo_id(), 2)
            if api.GetMonitorInfoW(handle, C.byref(info)):
                left, top = info.rcWork.left, info.rcWork.top
                width, height = info.rcWork.right - left, info.rcWork.bottom - top
        except (AttributeError, OSError):
            pass
    ww, wh = bounded_window_size((width, height), preferred)
    x, y = left + max(0, (width - ww) // 2), top + max(0, (height - wh) // 2 - 15)
    window.geometry(f'{ww}x{wh}{x:+d}{y:+d}')
    window.minsize(min(460, ww), min(320, wh))


def font_caption(config):
    family = label_font_source(config.fonte_negrito)[1]
    description = f'{family} {config.fonte_pt:g} pt'
    if config.fonte_negrito:
        description += ' · negrito'
    return description


def start_gui(initial_path=None, *, run_loop=True, parent=None, on_close=None):
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox, simpledialog
    from PIL import ImageTk

    class FlowFrame(ttk.Frame):
        """Mantém botões acessíveis, passando automaticamente para outra linha."""
        def __init__(self, parent, **kwargs):
            super().__init__(parent, **kwargs)
            self.items = []
            self.last_layout = None
            self.bind('<Configure>', lambda _: self.after_idle(self.arrange))

        def add(self, widget):
            self.items.append(widget)
            self.after_idle(self.arrange)
            return widget

        def arrange(self):
            if not self.winfo_exists():
                return
            available = max(1, self.winfo_width() - 12)
            x, y, row_height = 6, 6, 0
            positions = []
            for widget in self.items:
                width = min(available, widget.winfo_reqwidth())
                height = widget.winfo_reqheight()
                if x > 6 and x + width > available + 6:
                    y, x, row_height = y + row_height + 6, 6, 0
                positions.append((x, y, width, height))
                x += width + 7
                row_height = max(row_height, height)
            key = tuple(positions)
            if key == self.last_layout:
                return
            self.last_layout = key
            for widget, (x, y, width, height) in zip(self.items, positions):
                widget.place(x=x, y=y, width=width, height=height)
            self.configure(height=y + row_height + 6)

    class ScrollPanel(ttk.Frame):
        def __init__(self, parent, **kwargs):
            super().__init__(parent)
            self.canvas = tk.Canvas(self, bg='#edf1f7', highlightthickness=0, width=1, height=1)
            self.scrollbar = ttk.Scrollbar(self, orient='vertical', command=self.canvas.yview)
            self.canvas.configure(yscrollcommand=self.scrollbar.set)
            self.canvas.pack(side='left', fill='both', expand=True)
            self.scrollbar.pack(side='right', fill='y')
            self.inner = ttk.Frame(self.canvas, **kwargs)
            self.item = self.canvas.create_window((0, 0), window=self.inner, anchor='nw')
            self.on_width = None
            self.inner.bind('<Configure>', lambda _: self.canvas.configure(scrollregion=self.canvas.bbox('all')))
            self.canvas.bind('<Configure>', self.resize)

        def resize(self, event):
            self.canvas.itemconfigure(self.item, width=max(1, event.width))
            if self.on_width:
                self.on_width(event.width)

    class App:
        def __init__(self, root):
            self.root = root
            self.window = root.winfo_toplevel()
            self.embedded = parent is not None
            self.records = []
            self.config = Config()
            self.source = ''
            self.current_id = None
            self.loading = False
            self.busy = False
            self.compact_ui = False
            self.messages = queue.Queue()
            self.preview_after = None
            self.paint_after = None
            self.preview_layout_after = None
            self.font_after = None
            self.last_preview = None
            self.vars = {}
            self.print_buttons = []
            self.orientation_var = tk.StringVar(value=self.config.orientacao)
            self.font_size_var = tk.StringVar(value='5')
            self.font_bold_var = tk.BooleanVar(value=False)
            self.require_complete_var = tk.BooleanVar(value=False)
            self.font_notice = tk.StringVar(value='')
            self.font_size_var.trace_add('write', self.font_edited)
            if not self.embedded:
                root.title(APP_NAME + '  |  FarmaLÍDER  |  v' + VERSION)
                fit_window(root)
            root.configure(bg='#edf1f7')
            if self.embedded:
                self.style_engine = ttk.Style(self.window)
            else:
                self.style()
            self.build()
            root.bind('<Configure>', self.root_resized, add='+')
            root.bind_all('<MouseWheel>', self.scroll_wheel, add='+')
            root.bind_all('<Button-4>', self.scroll_wheel, add='+')
            root.bind_all('<Button-5>', self.scroll_wheel, add='+')
            if os.name == 'nt' and not self.embedded:
                root.after_idle(lambda: root.state('zoomed'))
            if not self.embedded:
                root.protocol('WM_DELETE_WINDOW', self.close)
            root.after(100, self.poll)
            self.initial_after = root.after(150, lambda: self.initial_load(initial_path))

        def style(self):
            style = ttk.Style()
            self.style_engine = style
            style.theme_use('clam')
            style.configure('.', font=('Segoe UI', 10), background='#edf1f7', foreground='#18243b')
            style.configure('TFrame', background='#edf1f7')
            style.configure('Card.TFrame', background='white')
            style.configure('TLabel', background='#edf1f7')
            style.configure('Card.TLabel', background='white')
            style.configure('Card.TLabelframe', background='white', borderwidth=1, relief='solid')
            style.configure('Card.TLabelframe.Label', background='white', foreground='#18243b',
                            font=('Segoe UI', 10, 'bold'))
            style.configure('Card.TCheckbutton', background='white', padding=3)
            style.configure('TButton', padding=(10, 5), background='#e2e8f2', borderwidth=0)
            style.map('TButton', background=[('active', '#d0dcec')])
            style.configure('Primary.TButton', foreground='white', background='#235cce', padding=(12, 6))
            style.map('Primary.TButton', background=[('active', '#1b4bac'), ('disabled', '#aab5c7')])
            style.configure('TEntry', padding=4, fieldbackground='white')
            style.configure('TCombobox', padding=4, fieldbackground='white')
            style.configure('Treeview', rowheight=31, background='white', fieldbackground='white', borderwidth=0)
            style.configure('Treeview.Heading', background='#e5ebf5', padding=7, font=('Segoe UI', 10, 'bold'))
            style.map('Treeview', background=[('selected', '#d6e6ff')], foreground=[('selected', '#163f83')])
            style.configure('TLabelframe', background='#edf1f7')
            style.configure('TLabelframe.Label', font=('Segoe UI', 10, 'bold'))
            style.configure('TNotebook', borderwidth=0)
            style.configure('TNotebook.Tab', padding=(18, 9))
            style.map('TNotebook.Tab', background=[('selected', 'white'), ('active', '#e2e8f2')],
                      foreground=[('selected', '#235cce')])
            style.configure('TCheckbutton', padding=3)
            # Controles em formato de botões: o selecionado permanece destacado.
            style.layout('Orientation.TRadiobutton', [
                ('Button.border', {'sticky': 'nswe', 'children': [
                    ('Button.padding', {'sticky': 'nswe', 'children': [
                        ('Button.label', {'sticky': 'nswe'})]})]})])
            style.configure('Orientation.TRadiobutton', padding=(13, 8), borderwidth=0,
                            background='#edf1f7', foreground='#536078', font=('Segoe UI', 10, 'bold'))
            style.map('Orientation.TRadiobutton',
                      background=[('selected', '#235cce'), ('active', '#dce7fa')],
                      foreground=[('selected', 'white'), ('active', '#1b4bac')])

        def button(self, parent, text, command, primary=False, printing=False):
            button = ttk.Button(parent, text=text, command=command,
                                style='Primary.TButton' if primary else 'TButton')
            if printing:
                self.print_buttons.append(button)
            return button

        def orientation_controls(self, parent):
            group = FlowFrame(parent, style='Card.TFrame')
            group.add(ttk.Label(group, text='Orientação dos textos', style='Card.TLabel'))
            for value, label in ORIENTATIONS.items():
                group.add(ttk.Radiobutton(group, text=label, value=value, variable=self.orientation_var,
                                         command=self.change_orientation, style='Orientation.TRadiobutton'))
            if parent.winfo_toplevel() == self.window:
                group.add(self.button(group, 'Modelo da foto', self.apply_photo_model))
            return group

        def apply_photo_model(self):
            """A imagem enviada mostra um par 40 × 25 com os dois conteúdos girados."""
            try:
                self.store_editor()
                for record in self.records:
                    record.modelo = 'completo'
                self.config.preset = 'par_40x25'
                self.config.orientacao = 'vertical'
                self.config.fonte_pt = 5.0
                self.config.fonte_negrito = True
                self.config.contorno = True
                self.load_config_controls()
                if self.current():
                    self.load_editor(self.current_id)
                self.refresh_tree()
                self.update_summary()
                self.draw_current()
                self.autosave()
                self.status.configure(text='Modelo da foto aplicado: par de 40 × 25 mm, duas metades de 20 × 25 mm. Os dados foram preservados.')
            except Exception as exc:
                self.error(exc)

        def font_controls(self, parent):
            group = ttk.Frame(parent, style='Card.TFrame')
            flow = FlowFrame(group, style='Card.TFrame')
            flow.pack(fill='x')
            flow.add(ttk.Label(flow, text='Arial', style='Card.TLabel', font=('Segoe UI', 10, 'bold')))
            flow.add(ttk.Label(flow, text='Tamanho (pt)', style='Card.TLabel'))
            size = ttk.Spinbox(flow, textvariable=self.font_size_var, from_=2, to=24, increment=0.5,
                               width=5, command=lambda: self.change_font(True))
            flow.add(size)
            size.bind('<Return>', lambda _: self.change_font())
            size.bind('<FocusOut>', lambda _: self.change_font(True))
            flow.add(ttk.Checkbutton(flow, text='Negrito', variable=self.font_bold_var,
                                     command=self.change_font, style='Card.TCheckbutton'))
            flow.add(self.button(flow, 'Aplicar fonte', self.change_font))
            ttk.Label(group, textvariable=self.font_notice, style='Card.TLabel', foreground='#855b1d',
                      wraplength=350).pack(anchor='w', padx=6, pady=(0, 4))
            return group

        def build(self):
            head = tk.Frame(self.root, bg='#14233c', padx=16, pady=10)
            if not self.embedded:
                head.pack(fill='x')
            self.header_title = tk.Label(head, text='FarmaLÍDER  /  Etiquetas de vacinas', bg='#14233c', fg='white',
                                         font=('Segoe UI', 18, 'bold'))
            self.header_title.pack(anchor='w')
            self.header_subtitle = tk.Label(head, text='Planilha → edição → prévia → impressão  ·  Zebra ZT231 / 203 dpi',
                                            bg='#14233c', fg='#bac9e4', font=('Segoe UI', 10))
            self.header_subtitle.pack(anchor='w', pady=(4, 0))
            toolbar_shell = ttk.Frame(self.root)
            toolbar_shell.pack(fill='x')
            toolbar = FlowFrame(toolbar_shell)
            toolbar.pack(fill='x')
            actions = [('Abrir planilha', self.open_workbook), ('Salvar preenchimento', self.save_session),
                       ('Abrir preenchimento', self.open_session), ('Exportar conferência CSV', self.review_csv)]
            self.full_toolbar = toolbar
            self.compact_toolbar = ttk.Menubutton(toolbar_shell, text='Arquivos')
            menu = tk.Menu(self.compact_toolbar, tearoff=False)
            for text, command in actions:
                toolbar.add(self.button(toolbar, text, command))
                menu.add_command(label=text, command=command)
            self.compact_toolbar.configure(menu=menu)
            self.summary = ttk.Label(self.root, text='Abra uma planilha para começar.', padding=(19, 1, 19, 8))
            self.summary.pack(fill='x')
            self.tabs = ttk.Notebook(self.root)
            self.tabs.pack(fill='both', expand=True, padx=16)
            self.products_page = ScrollPanel(self.tabs, padding=10)
            self.settings_page = ScrollPanel(self.tabs, padding=12)
            products = self.products_page.inner
            settings = self.settings_page.inner
            self.tabs.add(self.products_page, text='Dados e etiqueta')
            self.tabs.add(self.settings_page, text='Medidas e impressão')
            products.columnconfigure(0, weight=1)
            products.columnconfigure(1, weight=1, minsize=0)
            products.rowconfigure(0, weight=1)
            left = ttk.Frame(products)
            left.grid(row=0, column=0, sticky='nsew', padx=(0, 12))
            searchbar = ttk.Frame(left)
            searchbar.pack(fill='x', pady=(0, 8))
            ttk.Label(searchbar, text='Buscar produto / lote:').pack(side='left')
            self.search = tk.StringVar()
            search = self.search_entry = ttk.Entry(searchbar, textvariable=self.search)
            search.pack(side='left', fill='x', expand=True, padx=(8, 0))
            self.search.trace_add('write', lambda *_: self.refresh_tree())
            self.filter_bar = ttk.Frame(left)
            self.filter_bar.pack(fill='x')
            tablebox = ttk.Frame(left)
            tablebox.pack(fill='both', expand=True)
            columns = ('incluir', 'origem', 'nome', 'qtd', 'validade', 'lote', 'status')
            self.tree = ttk.Treeview(tablebox, columns=columns, show='headings', selectmode='browse')
            for col, label, width in zip(columns,
                    ('Imprimir', 'Linha', 'Vacina / produto', 'QTD', 'Val.', 'Lote', 'Situação'),
                    (65, 60, 165, 45, 55, 90, 125)):
                self.tree.heading(col, text=label)
                self.tree.column(col, width=width, minwidth=40, stretch=col in ('nome', 'status'))
            vs = ttk.Scrollbar(tablebox, orient='vertical', command=self.tree.yview)
            hs = ttk.Scrollbar(tablebox, orient='horizontal', command=self.tree.xview)
            self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
            self.tree.grid(row=0, column=0, sticky='nsew')
            vs.grid(row=0, column=1, sticky='ns')
            hs.grid(row=1, column=0, sticky='ew')
            tablebox.rowconfigure(0, weight=1)
            tablebox.columnconfigure(0, weight=1)
            self.tree.tag_configure('pending', foreground='#855b1d')
            self.tree.tag_configure('ready', foreground='#20694f')
            self.tree.tag_configure('off', foreground='#7b8496')
            self.tree.bind('<<TreeviewSelect>>', self.select_row)
            self.tree.bind('<Double-1>', self.double_click)
            rowbuttons = FlowFrame(left)
            rowbuttons.pack(fill='x', pady=8)
            for text, callback in [('Marcar com estoque', lambda: self.mark_all(True)),
                                   ('Desmarcar todas', lambda: self.mark_all(False)),
                                   ('Nova etiqueta', self.new_record), ('Dividir por lote', self.split_lot)]:
                rowbuttons.add(self.button(rowbuttons, text, callback))
            self.source_label = ttk.Label(left, text='', wraplength=620, foreground='#536078')
            self.source_label.pack(anchor='w', fill='x')
            self.notice_label = ttk.Label(left, text='', wraplength=620, foreground='#855b1d')
            self.notice_label.pack(anchor='w', fill='x', pady=(6, 0))
            right = ttk.Frame(products)
            right.grid(row=0, column=1, sticky='nsew')
            self.orientation_controls(right).pack(fill='x', pady=(0, 9))
            self.font_controls(right).pack(fill='x', pady=(0, 9))
            editor = ttk.LabelFrame(right, text='Editar os dados da etiqueta', padding=(12, 7),
                                    style='Card.TLabelframe')
            editor.pack(fill='x')
            editor.columnconfigure(1, weight=1)
            self.origin_label = ttk.Label(editor, text='Selecione uma linha à esquerda.', wraplength=420,
                                          style='Card.TLabel')
            self.origin_label.grid(row=0, column=0, columnspan=2, sticky='w', pady=(0, 6))
            fields = [('nome', 'Nome da vacina'), ('complemento', 'Complemento'),
                      ('fabricante', 'Fabricante'), ('fabricacao', 'Fabricação (MM/AA)'),
                      ('validade', 'Validade (MM/AA)'), ('lote', 'Lote'), ('quantidade', 'Quantidade de unidades'),
                      ('data_aplicacao', 'DATA (vazio = / /)'), ('assinatura', 'ASS. (opcional)')]
            for index, (key, title) in enumerate(fields, 1):
                var = tk.StringVar()
                self.vars[key] = var
                ttk.Label(editor, text=title, style='Card.TLabel').grid(row=index, column=0, sticky='w', pady=2, padx=(0, 9))
                ttk.Entry(editor, textvariable=var).grid(row=index, column=1, sticky='ew', pady=2)
                var.trace_add('write', self.editor_changed)
            ttk.Label(editor, text='Organização dos campos', style='Card.TLabel').grid(row=10, column=0, sticky='w', pady=3)
            self.model_var = tk.StringVar(value=MODEL_OPTIONS['completo'])
            model = ttk.Combobox(editor, state='readonly', textvariable=self.model_var,
                                 values=list(MODEL_OPTIONS.values()))
            model.grid(row=10, column=1, sticky='ew', pady=3)
            model.bind('<<ComboboxSelected>>', self.editor_changed)
            self.include_var = tk.BooleanVar()
            self.reviewed_var = tk.BooleanVar()
            ttk.Checkbutton(editor, text='Incluir esta linha na impressão', variable=self.include_var,
                            style='Card.TCheckbutton').grid(
                row=11, column=0, columnspan=2, sticky='w')
            ttk.Checkbutton(editor, text='Conferi os dados com o produto / embalagem', variable=self.reviewed_var,
                            style='Card.TCheckbutton').grid(
                row=12, column=0, columnspan=2, sticky='w')
            self.button(editor, 'Aplicar edição', self.apply_editor, primary=True).grid(
                row=13, column=0, columnspan=2, sticky='ew', pady=(4, 2))
            self.editor_status = ttk.Label(right, text='', wraplength=440, foreground='#855b1d')
            self.editor_status.pack(fill='x', pady=(6, 4))
            self.previewbox = ttk.LabelFrame(left, text='Prévia do item selecionado · Horizontal', padding=5,
                                             style='Card.TLabelframe')
            self.previewbox.pack(fill='x', pady=(8, 0))
            self.preview_canvas = tk.Canvas(self.previewbox, bg='white', highlightthickness=0, height=180, width=1)
            self.preview_canvas.pack(fill='x', expand=True)
            self.preview_canvas.bind('<Configure>', self.preview_resized)
            self.build_settings(settings)
            self.product_columns = (left, right)
            self.products_page.on_width = self.layout_products
            foot = FlowFrame(self.root)
            foot.pack(fill='x')
            foot.add(self.button(foot, 'Prévia do lote', self.preview_job))
            foot.add(self.button(foot, 'Exportar ZPL', self.save_zpl, printing=True))
            foot.add(self.button(foot, 'Teste de alinhamento (1 par)', lambda: self.print_job(True), printing=True))
            foot.add(self.button(foot, 'Imprimir lote marcado', self.print_job, primary=True, printing=True))
            self.status = ttk.Label(self.root, text='Pronto. A planilha original não é alterada.', padding=(18, 0, 18, 8))
            self.status.pack(fill='x')
            if self.embedded:
                self.interactive()

        def interactive(self):
            """Recursos da central: indicadores, filtros, ordenação, atalhos e zoom."""
            from interface_extras import Painel, Filtros, Ordenacao, menu_contexto, VERDE, AMBAR
            self.row_filter = 'todas'
            self.summary.pack_forget()
            self.indicators_box = Painel(self.root, minimo=145)
            self.indicators_box.pack(fill='x', padx=16, pady=(0, 4), before=self.tabs)
            add = self.indicators_box.adicionar
            self.indicators = {
                'todas': add('linhas na planilha', comando=lambda: self.apply_filter('todas')),
                'marcadas': add('marcadas para imprimir', VERDE, lambda: self.apply_filter('marcadas')),
                'pendentes': add('com campos em branco', AMBAR, lambda: self.apply_filter('pendentes')),
                'adesivos': add('adesivos no lote'),
                'pares': add('pares na bobina'),
            }
            self.filters = Filtros(self.filter_bar, (('todas', 'Todas'), ('marcadas', 'Marcadas'),
                                   ('pendentes', 'Com pendência'), ('estoque', 'Com estoque'),
                                   ('zeradas', 'Sem estoque')), self.apply_filter, fundo='#edf1f7')
            self.filters.pack(fill='x', pady=(0, 8))
            self.sorting = Ordenacao(self.tree, self.refresh_tree)
            menu_contexto(self.tree, (('Incluir / retirar da impressão', self.toggle_current),
                                      ('Dividir por lote…', self.split_lot), ('Nova etiqueta', self.new_record),
                                      (None, None), ('Ampliar prévia', self.zoom_preview)))
            self.tree.bind('<space>', lambda _: self.toggle_current())
            self.preview_canvas.configure(cursor='hand2')
            self.preview_canvas.bind('<Button-1>', lambda _: self.zoom_preview())
            # Indicadores e filtros ocupam altura: recalcula a prévia quando o conteúdo muda.
            def refit(_=None):
                if self.preview_layout_after:
                    self.root.after_cancel(self.preview_layout_after)
                self.preview_layout_after = self.root.after(80, self.fit_main_preview)
            self.products_page.inner.bind('<Configure>', refit, add='+')

        def apply_filter(self, key):
            try:
                self.store_editor()
            except Exception as exc:
                self.filters.marcar(self.row_filter)
                self.error(exc)
                return
            self.row_filter = key
            self.filters.marcar(key)
            self.tabs.select(0)
            self.refresh_tree()
            self.update_summary()

        def limpar_filtros(self):
            self.search.set('')
            if self.embedded:
                self.apply_filter('todas')

        def passes_filter(self, record):
            key = getattr(self, 'row_filter', 'todas')
            if key == 'marcadas':
                return record.incluir and record.quantidade > 0 and bool(record.nome)
            if key == 'pendentes':
                return record.incluir and bool(missing_fields(record))
            if key in ('estoque', 'zeradas'):
                return (record.quantidade > 0) == (key == 'estoque')
            return True

        def toggle_current(self):
            if self.current():
                self.include_var.set(not self.include_var.get())
                self.apply_editor()
                # Com um filtro ativo, a linha pode deixar de ser exibida.
                if self.tree.exists(self.current_id):
                    self.tree.focus(self.current_id)
            return 'break'

        def zoom_preview(self):
            if self.last_preview is not None:
                from interface_extras import Visualizador
                Visualizador(self.window, self.last_preview, 'Prévia da etiqueta de vacina')

        def build_settings(self, parent):
            self.settings_vars = {}
            parent.columnconfigure(0, weight=1)
            parent.columnconfigure(1, weight=1)
            paper = ttk.LabelFrame(parent, text='Bobina e tamanho físico', padding=18)
            paper.grid(row=0, column=0, sticky='nsew', padx=(0, 14))
            paper.columnconfigure(1, weight=1)
            ttk.Label(paper, text='A medida 40 × 25 mm corresponde a:').grid(row=0, column=0, columnspan=2, sticky='w')
            self.preset_var = tk.StringVar(value=PRESETS[self.config.preset])
            preset = ttk.Combobox(paper, textvariable=self.preset_var, values=list(PRESETS.values()),
                                  state='readonly', width=47)
            preset.grid(row=1, column=0, columnspan=2, sticky='ew', pady=(7, 14))
            preset.bind('<<ComboboxSelected>>', self.update_config_hint)
            self.dimension_hint = ttk.Label(paper, text='', wraplength=470, foreground='#235cce')
            self.dimension_hint.grid(row=2, column=0, columnspan=2, sticky='w', pady=(0, 14))
            self.orientation_controls(paper).grid(row=3, column=0, columnspan=2, sticky='ew', pady=(0, 8))
            self.font_controls(paper).grid(row=4, column=0, columnspan=2, sticky='ew', pady=(0, 8))
            setting_fields = [('intervalo_mm', 'Espaço entre colunas (mm)'),
                              ('deslocamento_x_mm', 'Ajuste horizontal (mm)'),
                              ('deslocamento_y_mm', 'Ajuste vertical (mm)'),
                              ('cidade', 'Cidade / texto abaixo do logo')]
            for row, (key, title) in enumerate(setting_fields, 5):
                var = tk.StringVar(value=str(getattr(self.config, key)))
                self.settings_vars[key] = var
                ttk.Label(paper, text=title).grid(row=row, column=0, sticky='w', pady=6, padx=(0, 12))
                ttk.Entry(paper, textvariable=var).grid(row=row, column=1, sticky='ew', pady=6)
            self.outline_var = tk.BooleanVar(value=True)
            ttk.Checkbutton(paper, text='Imprimir contorno arredondado da etiqueta', variable=self.outline_var).grid(
                row=9, column=0, columnspan=2, sticky='w', pady=6)
            ttk.Label(paper, text='Vias por unidade da planilha').grid(row=10, column=0, sticky='w', pady=6)
            self.copies_var = tk.StringVar(value='2 — um par igual por unidade')
            ttk.Combobox(paper, textvariable=self.copies_var, state='readonly',
                         values=['1 — um adesivo por unidade', '2 — um par igual por unidade']).grid(
                row=10, column=1, sticky='ew', pady=6)
            self.button(paper, 'Trocar logotipo (PNG/JPG)', self.change_logo).grid(row=11, column=0, sticky='w', pady=8)
            self.button(paper, 'Restaurar logo da foto', self.reset_logo).grid(row=11, column=1, sticky='e', pady=8)
            ttk.Checkbutton(paper, text='Exigir dados completos para imprimir',
                            variable=self.require_complete_var, command=self.change_completeness).grid(
                row=12, column=0, columnspan=2, sticky='w', pady=(10, 2))
            ttk.Label(paper, text='Opcional. Desmarcado: campos vazios e a conferência não bloqueiam a impressão. '
                      'Os espaços continuam disponíveis para preencher à mão.', wraplength=430).grid(
                row=13, column=0, columnspan=2, sticky='ew', pady=(2, 8))
            printer = ttk.LabelFrame(parent, text='Destino da impressão', padding=18)
            printer.grid(row=0, column=1, sticky='nsew')
            printer.columnconfigure(1, weight=1)
            ttk.Label(printer, text='Conexão').grid(row=0, column=0, sticky='w', pady=5, padx=(0, 10))
            self.connection_var = tk.StringVar(value='Windows / USB')
            ttk.Combobox(printer, textvariable=self.connection_var, state='readonly',
                         values=['Windows / USB', 'Rede TCP/IP']).grid(row=0, column=1, sticky='ew', pady=5)
            ttk.Label(printer, text='Impressora instalada').grid(row=1, column=0, sticky='w', pady=5, padx=(0, 10))
            self.printer_var = tk.StringVar()
            self.printer_combo = ttk.Combobox(printer, textvariable=self.printer_var, state='readonly')
            self.printer_combo.grid(row=1, column=1, sticky='ew', pady=5)
            self.button(printer, 'Atualizar impressoras', self.refresh_printers).grid(row=2, column=1, sticky='e', pady=5)
            self.ip_var = tk.StringVar()
            self.port_var = tk.StringVar(value='9100')
            for row, label, var in [(3, 'IP / nome de rede', self.ip_var), (4, 'Porta TCP', self.port_var)]:
                ttk.Label(printer, text=label).grid(row=row, column=0, sticky='w', pady=5)
                ttk.Entry(printer, textvariable=var).grid(row=row, column=1, sticky='ew', pady=5)
            ttk.Label(printer, text='A impressora deve estar configurada para ZPL e mídia com intervalo (Gap/Notch). '
                      'Carregue a bobina e faça a calibração no painel. O teste envia apenas um par de alinhamento.',
                      wraplength=450).grid(row=5, column=0, columnspan=2, sticky='w', pady=(22, 8))
            ttk.Label(printer, text='A prévia e a impressão usam os mesmos pontos da imagem. '
                      'O envio direto evita ampliação pelo diálogo de impressão do Windows.',
                      wraplength=450).grid(row=6, column=0, columnspan=2, sticky='w', pady=8)
            self.button(parent, 'Aplicar medidas e atualizar prévia', self.apply_settings, primary=True).grid(
                row=1, column=0, columnspan=2, sticky='ew', pady=16)
            ttk.Label(parent, text='Na opção “cada adesivo”, o par ocupa 80 mm + o espaço entre colunas. '
                      'Na opção “par inteiro”, cada metade tem 20 × 25 mm. A orientação é escolhida separadamente. '
                      'A quantidade de adesivos é QTD × vias. Com 1 via, uma quantidade ímpar deixa a última coluna vazia.',
                      wraplength=1000).grid(row=2, column=0, columnspan=2, sticky='w')
            self.setting_columns = (paper, printer)
            self.settings_page.on_width = self.layout_settings
            self.update_config_hint()

        def root_resized(self, event):
            if event.widget != self.root:
                return
            width = max(180, event.width - 36)
            ui_scale = max(1.0, float(self.root.tk.call('tk', 'scaling')) / (96 / 72))
            compact = event.height < 620 * ui_scale or event.width < 760 * ui_scale
            if compact != self.compact_ui:
                self.compact_ui = compact
                self.style_engine.configure('.', font=('Segoe UI', 9 if compact else 10))
                if compact:
                    self.header_subtitle.pack_forget()
                    self.full_toolbar.pack_forget()
                    self.compact_toolbar.pack(side='left', padx=8, pady=5)
                else:
                    self.compact_toolbar.pack_forget()
                    self.full_toolbar.pack(fill='x')
                    if not self.embedded:
                        self.header_subtitle.pack(anchor='w', pady=(4, 0))
                self.summary.configure(text=getattr(self, 'summary_compact' if compact else 'summary_full', 'Abra uma planilha para começar.'))
                if hasattr(self, 'indicators_box'):
                    # Em janelas pequenas, a linha de resumo ocupa menos espaço que os cartões.
                    if compact:
                        self.indicators_box.pack_forget()
                        self.summary.pack(fill='x', before=self.tabs)
                    else:
                        self.summary.pack_forget()
                        self.indicators_box.pack(fill='x', padx=16, pady=(0, 4), before=self.tabs)
                def reflow(parent):
                    for child in parent.winfo_children():
                        if isinstance(child, FlowFrame):
                            child.last_layout = None
                            child.after_idle(child.arrange)
                        reflow(child)
                self.root.after_idle(lambda: reflow(self.root))
            self.header_title.configure(wraplength=width, font=('Segoe UI', 14 if compact else 16 if event.width < 900 else 18, 'bold'))
            self.header_subtitle.configure(wraplength=width)
            self.summary.configure(wraplength=width)
            self.status.configure(wraplength=width)

        def wrap_labels(self, widget):
            for child in widget.winfo_children():
                if isinstance(child, (ttk.Label, tk.Label)):
                    try:
                        wrap = int(child.cget('wraplength'))
                        if wrap:
                            maximum = getattr(child, '_max_wrap', wrap)
                            child._max_wrap = maximum
                            child.configure(wraplength=max(80, min(maximum, child.master.winfo_width() - 30)))
                    except (tk.TclError, ValueError):
                        pass
                self.wrap_labels(child)

        def layout_products(self, width):
            left, right = self.product_columns
            parent = self.products_page.inner
            compact = width < 1060
            parent.columnconfigure(0, weight=1 if compact else 3, minsize=0)
            parent.columnconfigure(1, weight=0 if compact else 2, minsize=0)
            left.grid(row=0, column=0, columnspan=2 if compact else 1, sticky='new',
                      padx=(0, 0 if compact else 12), pady=(0, 10 if compact else 0))
            right.grid(row=1 if compact else 0, column=0 if compact else 1,
                       columnspan=2 if compact else 1, sticky='new')
            visible_height = self.products_page.canvas.winfo_height()
            self.tree.configure(height=5 if compact else max(3, min(10, (visible_height - 470) // 32)))
            self.root.after_idle(lambda: self.wrap_labels(parent))
            if self.preview_layout_after:
                self.root.after_cancel(self.preview_layout_after)
            self.preview_layout_after = self.root.after(80, self.fit_main_preview)

        def fit_main_preview(self):
            self.preview_layout_after = None
            viewport = self.products_page.canvas
            width, height = viewport.winfo_width(), viewport.winfo_height()
            left = self.product_columns[0]
            if width < 1060:
                w, h, gap, _ = self.config.dimensions()
                ratio = (2 * w + gap) / h
                target = max(130, min(260, round((left.winfo_width() - 35) / ratio)))
            else:
                other_content = left.winfo_reqheight() - self.preview_canvas.winfo_reqheight()
                target = height - other_content - 24
                rows = int(self.tree.cget('height'))
                if target < 110 and rows > 3:
                    self.tree.configure(height=max(3, rows - math.ceil((110 - target) / 31)))
                    self.preview_layout_after = self.root.after(60, self.fit_main_preview)
                    return
                target = max(85, min(280, target))
            if abs(self.preview_canvas.winfo_reqheight() - target) > 1:
                self.preview_canvas.configure(height=target)

        def layout_settings(self, width):
            paper, printer = self.setting_columns
            parent = self.settings_page.inner
            compact = width < 1020
            parent.columnconfigure(0, weight=1, minsize=0)
            parent.columnconfigure(1, weight=0 if compact else 1, minsize=0)
            paper.grid(row=0, column=0, columnspan=2 if compact else 1, sticky='nsew',
                       padx=(0, 0 if compact else 14), pady=(0, 10 if compact else 0))
            printer.grid(row=1 if compact else 0, column=0 if compact else 1,
                         columnspan=2 if compact else 1, sticky='nsew')
            # As ações ficam abaixo dos dois cartões em ambos os layouts.
            for child in parent.winfo_children():
                if child not in (paper, printer):
                    info = child.grid_info()
                    if info and int(info['row']) in (1, 2, 3):
                        is_button = isinstance(child, ttk.Button)
                        child.grid_configure(row=(2 if is_button else 3) if compact else (1 if is_button else 2))
            self.root.after_idle(lambda: self.wrap_labels(parent))

        def scroll_wheel(self, event):
            widget = event.widget
            if isinstance(widget, (ttk.Treeview, ttk.Combobox, ttk.Spinbox)):
                return
            while hasattr(widget, 'master'):
                if isinstance(widget, ScrollPanel):
                    delta = -1 if getattr(event, 'num', None) == 4 else 1 if getattr(event, 'num', None) == 5 else (-1 if event.delta > 0 else 1)
                    widget.canvas.yview_scroll(delta * 3, 'units')
                    return 'break'
                widget = widget.master

        def font_edited(self, *_):
            if self.loading:
                return
            if self.font_after:
                self.root.after_cancel(self.font_after)
            self.font_after = self.root.after(250, lambda: self.change_font(True))

        def change_font(self, silent=False):
            self.font_after = None
            if self.loading:
                return
            try:
                self.store_editor()
                self.sync_config()
                normalized_size = f'{self.config.fonte_pt:g}'
                if self.font_size_var.get() != normalized_size:
                    self.font_size_var.set(normalized_size)
                self.draw_current()
                self.autosave()
                self.status.configure(text='Fonte aplicada: ' + font_caption(self.config) + '. A prévia e a impressão usam este tamanho.')
            except (ValueError, OSError) as exc:
                self.font_notice.set('Informe um tamanho entre 2 e 24 pt. Exemplo: 5 ou 5,5.')
                if not silent:
                    self.error(exc)

        def preview_resized(self, _=None):
            if self.paint_after:
                self.root.after_cancel(self.paint_after)
            self.paint_after = self.root.after(40, self.paint_preview)

        def paint_preview(self):
            self.paint_after = None
            canvas = self.preview_canvas
            width, height = canvas.winfo_width(), canvas.winfo_height()
            if width < 2 or height < 2:
                return
            canvas.delete('all')
            if self.last_preview is None:
                canvas.create_text(width // 2, height // 2, text=getattr(self, 'preview_error', 'Selecione uma vacina'),
                                   width=max(40, width - 28), fill='#855b1d', font=('Segoe UI', 10), justify='center')
                return
            size = preview_dimensions(self.last_preview.size, (width, height))
            shown = self.last_preview.convert('L').resize(size, Image.Resampling.LANCZOS)
            self.preview_photo = ImageTk.PhotoImage(shown)
            canvas.create_image(width // 2, height // 2, image=self.preview_photo, anchor='center')

        def initial_load(self, initial):
            self.refresh_printers(quiet=True)
            if initial:
                self.open_workbook(initial)
                return
            saved = storage_dir() / 'ultima_sessao.json'
            if saved.is_file():
                self.open_session(saved)
            elif self.embedded and (APP_DIR / 'preenchimento_inicial.json').is_file():
                self.open_session(APP_DIR / 'preenchimento_inicial.json')
            elif (APP_DIR / 'planilha_vacinas.xlsx').is_file():
                self.open_workbook(APP_DIR / 'planilha_vacinas.xlsx')

        def error(self, exc):
            self.status.configure(text=str(exc).split('\n')[0])
            messagebox.showerror(APP_NAME, str(exc), parent=self.window)

        def current(self):
            return next((r for r in self.records if r.id == self.current_id), None)

        def get_editor(self):
            record = copy.deepcopy(self.current())
            if record is None:
                return None
            for key, var in self.vars.items():
                value = var.get().strip()
                setattr(record, key, parse_qty(value) if key == 'quantidade' else value)
            record.incluir = self.include_var.get()
            record.conferido = self.reviewed_var.get()
            record.modelo = next(key for key, value in MODEL_OPTIONS.items() if value == self.model_var.get())
            for key in ('validade', 'fabricacao'):
                if valid_month(getattr(record, key)):
                    setattr(record, key, parse_month(getattr(record, key)))
            return record

        def store_editor(self):
            record = self.get_editor()
            if record is not None:
                old = self.current()
                self.records[self.records.index(old)] = record
                if self.tree.exists(record.id):
                    tag = 'off' if not record.incluir else ('pending' if missing_fields(record) else 'ready')
                    self.tree.item(record.id, values=self.row_values(record), tags=(tag,))
            return record

        def apply_editor(self):
            try:
                self.store_editor()
                self.refresh_tree()
                self.update_summary()
                self.draw_current()
                self.autosave()
                self.status.configure(text='Edição aplicada e salva. A prévia já usa os novos dados.')
            except Exception as exc:
                self.error(exc)

        def editor_changed(self, *_):
            if self.loading:
                return
            self.reviewed_var.set(False)
            if self.preview_after:
                self.root.after_cancel(self.preview_after)
            self.preview_after = self.root.after(200, self.draw_current)

        def draw_current(self):
            self.preview_after = None
            try:
                self.previewbox.configure(text='Prévia · ' + ORIENTATIONS[self.config.orientacao] + f' · {self.config.fonte_pt:g} pt')
                family = label_font_source(self.config.fonte_negrito)[1]
                self.font_notice.set('' if family == 'Arial' else 'Arial não encontrada neste PC. Alternativa usada: ' + family + '.')
                record = self.get_editor()
                if record is None:
                    self.last_preview = None
                    self.preview_error = 'Selecione uma vacina para editar e visualizar.'
                    self.paint_preview()
                    return
                missing = missing_fields(record)
                prefix = 'Falta: ' if self.config.exigir_dados_completos else 'Campos opcionais: '
                self.editor_status.configure(text=(prefix + ', '.join(missing)) if missing else 'Dados completos para impressão.',
                                             foreground='#855b1d' if missing else '#20694f')
                image = render_pair((record, record), self.config)
                self.last_preview = image
                self.paint_preview()
            except Exception as exc:
                self.editor_status.configure(text=str(exc), foreground='#855b1d')
                self.last_preview = None
                self.preview_error = str(exc)
                self.paint_preview()

        def select_row(self, _=None):
            if self.loading:
                return
            selected = self.tree.selection()
            if not selected or selected[0] == self.current_id:
                return
            previous = self.current_id
            try:
                if previous:
                    self.store_editor()
                self.load_editor(selected[0])
                self.update_summary()
                self.autosave()
            except Exception as exc:
                if previous and self.tree.exists(previous):
                    self.tree.selection_set(previous)
                self.error(exc)

        def load_editor(self, record_id):
            self.current_id = record_id
            record = self.current()
            if not record:
                return
            self.loading = True
            for key, var in self.vars.items():
                var.set(str(getattr(record, key)))
            self.include_var.set(record.incluir)
            self.reviewed_var.set(record.conferido)
            self.model_var.set(MODEL_OPTIONS.get(record.modelo, MODEL_OPTIONS['completo']))
            self.origin_label.configure(text=f'{record.aba} · linha {record.linha} · RMS {record.rms or "—"}')
            self.source_label.configure(text='Descrição original: ' + (record.descricao or '(não informada)'))
            self.notice_label.configure(text=record.observacao)
            self.loading = False
            self.draw_current()

        def row_values(self, r):
            pending = missing_fields(r)
            status = 'Desmarcada' if not r.incluir else ('Pronta' if not pending else
                     'Completar dados' if self.config.exigir_dados_completos else 'Campos opcionais')
            return ('Sim' if r.incluir else 'Não', str(r.linha), r.nome or '[SEM PRODUTO]',
                    r.quantidade, r.validade or '—', r.lote or '—', status)

        def refresh_tree(self):
            if not hasattr(self, 'tree'):
                return
            self.loading = True
            self.tree.delete(*self.tree.get_children())
            query = normalized(self.search.get())
            for record in self.records:
                if query and query not in normalized(' '.join([record.nome, record.descricao, record.lote, record.rms, record.ean])):
                    continue
                if not self.passes_filter(record):
                    continue
                tag = 'off' if not record.incluir else ('pending' if missing_fields(record) else 'ready')
                self.tree.insert('', 'end', iid=record.id, values=self.row_values(record), tags=(tag,))
            if self.current_id and self.tree.exists(self.current_id):
                self.tree.selection_set(self.current_id)
            if hasattr(self, 'sorting'):
                self.sorting.aplicar()
            self.loading = False

        def update_summary(self):
            selected = active_records(self.records)
            units = sum(r.quantidade for r in selected)
            n = units * self.config.vias
            pending = sum(bool(missing_fields(r)) for r in selected)
            detail = 'linhas a completar' if self.config.exigir_dados_completos else 'linhas com campos opcionais'
            self.summary_full = (f'{len(self.records)} linhas  ·  {len(selected)} marcadas  ·  '
                                 f'{units} unidades × {self.config.vias} via(s) = {n} adesivos  ·  '
                                 f'{(n + 1) // 2} pares na bobina  ·  {pending} {detail}')
            self.summary_compact = f'{units} unidades · {n} adesivos · {pending} {detail}'
            self.summary.configure(text=self.summary_compact if self.compact_ui else self.summary_full)
            if hasattr(self, 'indicators'):
                values = {'todas': len(self.records), 'marcadas': len(selected), 'pendentes': pending,
                          'adesivos': n, 'pares': (n + 1) // 2}
                for key, indicator in self.indicators.items():
                    indicator.definir(values[key], key == self.row_filter and key != 'todas')

        def autosave(self):
            try:
                write_session(storage_dir() / 'ultima_sessao.json', self.records, self.config, self.source)
            except OSError as exc:
                self.status.configure(text='Não foi possível salvar automaticamente: ' + str(exc))

        def open_workbook(self, path=None):
            if not path:
                path = filedialog.askopenfilename(title='Escolha a planilha ou arquivo de dados', filetypes=FILE_TYPES)
            if not path:
                return
            try:
                sheets, date1904 = read_workbook(path)
                sheets = [(name, rows) for name, rows in sheets if rows]
                if not sheets:
                    raise ValueError('O arquivo não contém células com dados.')
                self.import_dialog(path, sheets, date1904)
            except Exception as exc:
                self.error(exc)

        def import_dialog(self, path, sheets, date1904, text_delimiter='Automático'):
            if getattr(self, 'import_window', None) is not None and self.import_window.winfo_exists():
                self.import_window.destroy()
            window = tk.Toplevel(self.window)
            self.import_window = window
            window.title('Importar dados e associar colunas')
            window.transient(self.window)
            fit_window(window, (1000, 820))
            window.grab_set()
            header = ttk.Label(window, text=Path(path).name + ' · escolha a aba e confira as colunas',
                               padding=12, wraplength=650)
            header.pack(fill='x')
            panel = ScrollPanel(window, padding=12)
            panel.pack(fill='both', expand=True)
            body = panel.inner
            body.columnconfigure(1, weight=1)
            ttk.Label(body, text='Aba / tabela').grid(row=0, column=0, sticky='w', padx=(0, 10), pady=5)
            detected = [(name, rows, *find_header(rows)) for name, rows in sheets]
            best = max(detected, key=lambda item: len(item[3]))
            sheet_var = tk.StringVar(value=best[0])
            sheet_combo = ttk.Combobox(body, state='readonly', textvariable=sheet_var,
                                       values=[name for name, _ in sheets], width=40)
            sheet_combo.grid(row=0, column=1, sticky='ew', pady=5)
            controls = FlowFrame(body)
            controls.grid(row=1, column=0, columnspan=2, sticky='ew', pady=5)
            header_var, first_var, last_var = tk.StringVar(), tk.StringVar(), tk.StringVar(value='0')
            for label, var in [('Cabeçalho (0 = sem)', header_var), ('Primeira linha', first_var), ('Última (0 = fim)', last_var)]:
                controls.add(ttk.Label(controls, text=label))
                controls.add(ttk.Spinbox(controls, from_=0, to=1048576, textvariable=var, width=6))
            redraw = self.button(controls, 'Reidentificar colunas', lambda: identify(False))
            controls.add(redraw)
            if Path(path).suffix.lower() in ('.csv', '.tsv', '.txt'):
                separators = {'Automático': None, 'Ponto e vírgula ;': ';', 'Vírgula ,': ',',
                              'Tabulação': '\t', 'Barra |': '|'}
                delimiter_var = tk.StringVar(value=text_delimiter)
                controls.add(ttk.Label(controls, text='Separador'))
                delimiter_combo = ttk.Combobox(controls, textvariable=delimiter_var, state='readonly',
                                                values=list(separators), width=18)
                controls.add(delimiter_combo)
                def reload_text(_=None):
                    try:
                        imported, epoch = read_csv(path, separators[delimiter_var.get()])
                        self.import_dialog(path, imported, epoch, delimiter_var.get())
                    except Exception as exc:
                        messagebox.showerror('Separador do arquivo', str(exc), parent=window)
                delimiter_combo.bind('<<ComboboxSelected>>', reload_text)
            ttk.Label(body, text='Associe cada informação à coluna correspondente. Campos ausentes ficam em branco.\n'
                                'FAB. e DATA sem explicação exigem escolha manual. Quantidade ausente começa em zero.',
                      wraplength=800, foreground='#536078').grid(row=2, column=0, columnspan=2, sticky='ew', pady=(3, 9))
            variables, combos = {}, {}
            empty = 'Não informado nesta planilha'
            for row, (key, title) in enumerate(IMPORT_FIELDS.items(), 3):
                ttk.Label(body, text=title).grid(row=row, column=0, sticky='w', pady=3, padx=(0, 10))
                var = tk.StringVar(value=empty)
                combo = ttk.Combobox(body, state='readonly', textvariable=var, width=45)
                combo.grid(row=row, column=1, sticky='ew', pady=3)
                variables[key], combos[key] = var, combo
                combo.bind('<<ComboboxSelected>>', lambda _: summarize())
            preview_frame = ttk.LabelFrame(body, text='Amostra da aba de origem', padding=5)
            preview_frame.grid(row=16, column=0, columnspan=2, sticky='ew', pady=12)
            preview_frame.columnconfigure(0, weight=1)
            preview = ttk.Treeview(preview_frame, show='headings', height=5)
            preview.grid(row=0, column=0, sticky='ew')
            scroll = ttk.Scrollbar(preview_frame, orient='horizontal', command=preview.xview)
            scroll.grid(row=1, column=0, sticky='ew')
            preview.configure(xscrollcommand=scroll.set)
            hint_var = tk.StringVar()
            hint = ttk.Label(body, textvariable=hint_var, foreground='#855b1d', wraplength=800)
            hint.grid(row=17, column=0, columnspan=2, sticky='ew', pady=6)
            footer = FlowFrame(window)
            footer.pack(fill='x', padx=8, pady=8)
            footer.add(self.button(footer, 'Cancelar', window.destroy))
            confirm = self.button(footer, 'Importar a aba com estas colunas', lambda: use(), primary=True)
            footer.add(confirm)
            state = {'options': {}, 'rows': [], 'busy': False}

            def numbers():
                try:
                    head, first, last = int(header_var.get()), int(first_var.get()), int(last_var.get())
                except ValueError as exc:
                    raise ValueError('Use números inteiros nas linhas do cabeçalho e dos dados.') from exc
                if head < 0 or first < 1 or (last and last < first):
                    raise ValueError('Confira as linhas do cabeçalho, início e fim dos dados.')
                if head and first <= head:
                    raise ValueError('A primeira linha dos dados deve estar depois do cabeçalho.')
                return head, first, last

            def selected_mapping():
                return {key: state['options'][var.get()] for key, var in variables.items() if var.get() in state['options']}

            def summarize():
                if state['busy']:
                    return
                try:
                    head, first, last = numbers()
                    mapping = selected_mapping()
                    records, _ = records_from_sheet(sheet_var.get(), state['rows'], date1904,
                                                    header_row=head, mapping=mapping, data_start=first, data_end=last)
                    selected = active_records(records)
                    counts = {label: sum(label in missing_fields(r, False) for r in selected)
                              for label in ('fabricante', 'fabricação', 'validade', 'lote')}
                    pending = ', '.join(f'{key}: {value}' for key, value in counts.items() if value)
                    hint_var.set(f'{len(records)} linhas · {sum(r.quantidade for r in selected)} unidades marcadas.'
                                 + (' Campos vazios: ' + pending + '.' if pending else '')
                                 + (' Sem coluna de quantidade: linhas importadas com zero, para editar.' if 'quantidade' not in mapping else '')
                                 + ' As abas são importadas separadamente.')
                    confirm.state(['!disabled'])
                except (ValueError, TypeError) as exc:
                    hint_var.set(str(exc))
                    confirm.state(['disabled'])

            def identify(changed_sheet=True):
                state['busy'] = True
                try:
                    rows = next(rows for name, rows in sheets if name == sheet_var.get())
                    state['rows'] = rows
                    detected_header, auto = find_header(rows)
                    if changed_sheet:
                        head = detected_header or 0
                        header_var.set(str(head))
                        first_var.set(str(head + 1 if head else rows[0][0]))
                        last_var.set('0')
                    else:
                        try:
                            head = int(header_var.get())
                        except ValueError:
                            head = -1
                        if head < 0:
                            raise ValueError('Informe a linha do cabeçalho; use 0 se não houver cabeçalho.')
                        cells = next((cells for rn, cells in rows if rn == head), {})
                        auto = mapping_from_row(cells) if head else {}
                        first_var.set(str(head + 1 if head else rows[0][0]))
                    header_cells = next((cells for rn, cells in rows if rn == head), {})
                    columns = sorted({col for _, cells in rows for col in cells}, key=column_index)
                    options = {f'{col} · {cell_text(header_cells.get(col))[:65] or "(sem título)"}': col for col in columns}
                    state['options'] = options
                    reverse = {col: label for label, col in options.items()}
                    for key, combo in combos.items():
                        combo.configure(values=[empty] + list(options))
                        variables[key].set(reverse.get(auto.get(key), empty))
                    shown = columns[:40]
                    preview.configure(columns=['_row'] + shown)
                    preview.heading('_row', text='Linha')
                    preview.column('_row', width=60, minwidth=50, stretch=False)
                    for col in shown:
                        preview.heading(col, text=col + ' · ' + cell_text(header_cells.get(col))[:30])
                        preview.column(col, width=160, minwidth=60, stretch=False)
                    preview.delete(*preview.get_children())
                    first = int(first_var.get())
                    for rn, cells in [(rn, cells) for rn, cells in rows if rn >= first][:6]:
                        preview.insert('', 'end', values=[rn] + [cell_text(cells.get(col)) for col in shown])
                except Exception as exc:
                    hint_var.set(str(exc))
                    confirm.state(['disabled'])
                    return
                finally:
                    state['busy'] = False
                summarize()

            def use():
                try:
                    head, first, last = numbers()
                    records, notices = records_from_sheet(sheet_var.get(), state['rows'], date1904,
                                                         header_row=head, mapping=selected_mapping(),
                                                         data_start=first, data_end=last)
                    if not records:
                        raise ValueError('Nenhuma linha de dados no intervalo escolhido.')
                    self.store_editor()
                    if self.records:
                        write_session(storage_dir() / 'antes_da_ultima_importacao.json', self.records, self.config, self.source)
                    self.records, self.source, self.current_id = records, str(path), None
                    self.search.set('')
                    self.refresh_tree()
                    self.tree.selection_set(records[0].id)
                    self.load_editor(records[0].id)
                    self.update_summary()
                    self.autosave()
                    self.status.configure(text=f'Aba {sheet_var.get()} importada. Confira os campos sinalizados antes de imprimir.')
                    window.destroy()
                except Exception as exc:
                    messagebox.showerror('Importar dados', str(exc), parent=window)

            window.import_controls = {'sheet': sheet_var, 'header': header_var, 'first': first_var,
                                      'last': last_var, 'fields': variables, 'combos': combos, 'identify': identify,
                                      'confirm': use, 'hint': hint_var, 'preview': preview,
                                      'button': confirm, 'panel': panel}
            sheet_combo.bind('<<ComboboxSelected>>', lambda _: identify(True))
            panel.on_width = lambda width: self.wrap_labels(body)
            identify(True)

        def double_click(self, event):
            if self.tree.identify_column(event.x) != '#1':
                return
            record_id = self.tree.identify_row(event.y)
            if record_id and record_id == self.current_id:
                self.include_var.set(not self.include_var.get())
                self.apply_editor()

        def mark_all(self, include):
            try:
                self.store_editor()
                for record in self.records:
                    record.incluir = bool(include and record.nome and record.quantidade > 0)
                if self.current():
                    self.load_editor(self.current_id)
                self.refresh_tree()
                self.update_summary()
                self.autosave()
            except Exception as exc:
                self.error(exc)

        def new_record(self):
            try:
                self.store_editor()
                record = Record(aba='Manual', quantidade=1, incluir=True)
                self.records.append(record)
                self.search.set('')
                self.refresh_tree()
                self.tree.selection_set(record.id)
                self.load_editor(record.id)
                self.update_summary()
                self.autosave()
            except Exception as exc:
                self.error(exc)

        def split_lot(self):
            try:
                record = self.store_editor()
                if record is None or record.quantidade < 2:
                    raise ValueError('Selecione uma linha com pelo menos duas unidades para separar um lote.')
                n = simpledialog.askinteger('Dividir por lote',
                    f'Quantas das {record.quantidade} unidades pertencem ao outro lote?\nO total de unidades será mantido.',
                    minvalue=1, maxvalue=record.quantidade - 1, parent=self.window)
                if n is None:
                    return
                new = split_record(self.records, record.id, n)
                self.refresh_tree()
                self.tree.selection_set(new.id)
                self.load_editor(new.id)
                self.update_summary()
                self.autosave()
            except Exception as exc:
                self.error(exc)

        def sync_config(self):
            config = copy.deepcopy(self.config)
            config.preset = next(key for key, value in PRESETS.items() if value == self.preset_var.get())
            config.orientacao = self.orientation_var.get()
            try:
                config.fonte_pt = float(self.font_size_var.get().strip().replace(',', '.'))
            except ValueError as exc:
                raise ValueError('Informe o tamanho da fonte em pontos. Exemplo: 5 ou 5,5.') from exc
            config.fonte_negrito = self.font_bold_var.get()
            for key, var in self.settings_vars.items():
                value = var.get().strip()
                setattr(config, key, value if key == 'cidade' else float(value.replace(',', '.')))
            config.vias = int(self.copies_var.get()[0])
            config.contorno = self.outline_var.get()
            config.exigir_dados_completos = self.require_complete_var.get()
            config.conexao = self.connection_var.get()
            config.impressora = self.printer_var.get()
            config.ip = self.ip_var.get().strip()
            config.porta = int(self.port_var.get())
            config.check()
            self.config = config
            self.update_config_hint()
            return config

        def load_config_controls(self):
            self.preset_var.set(PRESETS[self.config.preset])
            self.orientation_var.set(self.config.orientacao)
            self.font_size_var.set(f'{self.config.fonte_pt:g}')
            self.font_bold_var.set(self.config.fonte_negrito)
            for key, var in self.settings_vars.items():
                var.set(str(getattr(self.config, key)))
            self.copies_var.set('1 — um adesivo por unidade' if self.config.vias == 1 else '2 — um par igual por unidade')
            self.outline_var.set(self.config.contorno)
            self.require_complete_var.set(self.config.exigir_dados_completos)
            self.connection_var.set(self.config.conexao)
            self.printer_var.set(self.config.impressora)
            self.ip_var.set(self.config.ip)
            self.port_var.set(str(self.config.porta))
            self.update_config_hint()

        def change_completeness(self):
            try:
                self.store_editor()
                self.sync_config()
                self.refresh_tree()
                self.update_summary()
                self.draw_current()
                self.autosave()
                self.status.configure(text=('Conferência completa ativada: campos ausentes bloqueiam a impressão.'
                                            if self.config.exigir_dados_completos else
                                            'Preenchimento opcional: é possível imprimir com campos em branco.'))
            except Exception as exc:
                self.error(exc)

        def update_config_hint(self, _=None):
            if self.preset_var.get() == PRESETS['par_40x25']:
                text = 'Par completo: 40 × 25 mm (320 × 200 pontos). Duas metades de 20 × 25 mm. O espaço entre colunas é zero neste modo.'
            else:
                text = 'Cada adesivo: 40 × 25 mm (320 × 200 pontos). Duas colunas: 80 mm + espaço central.'
            text += ' Dados: ' + ('horizontais, leitura da esquerda para a direita.'
                                    if self.orientation_var.get() == 'horizontal' else 'verticais, girados em 90°.')
            self.dimension_hint.configure(text=text)

        def change_orientation(self):
            if self.loading:
                return
            try:
                self.store_editor()
                self.sync_config()
                self.draw_current()
                self.update_summary()
                self.autosave()
                self.status.configure(text='Orientação ' + ORIENTATIONS[self.config.orientacao].lower() +
                                      ' aplicada à prévia e à impressão. Escolha salva com o preenchimento.')
            except Exception as exc:
                self.orientation_var.set(self.config.orientacao)
                self.error(exc)

        def apply_settings(self):
            try:
                self.store_editor()
                self.sync_config()
                self.draw_current()
                self.update_summary()
                self.autosave()
                self.status.configure(text='Medidas e opções de impressão aplicadas.')
            except Exception as exc:
                self.error(exc)

        def change_logo(self):
            path = filedialog.askopenfilename(filetypes=[('Imagem', '*.png *.jpg *.jpeg *.bmp')])
            if path:
                try:
                    with Image.open(path) as check:
                        check.load()
                    # Copia para a pasta do usuário para não perder o logo ao mover a imagem original.
                    saved = storage_dir() / 'logotipo_personalizado.png'
                    with Image.open(path).convert('RGBA') as original:
                        original.save(saved)
                    self.config.logo_path = str(saved)
                    self.apply_settings()
                except Exception as exc:
                    self.error(exc)

        def reset_logo(self):
            self.config.logo_path = ''
            self.apply_settings()

        def refresh_printers(self, quiet=False):
            try:
                printers = list_printers()
                self.printer_combo.configure(values=printers)
                if self.printer_var.get() not in printers:
                    zebra = next((p for p in printers if 'ZT231' in p.upper().replace(' ', '')), '')
                    self.printer_var.set(zebra)
            except Exception as exc:
                if not quiet:
                    self.error(exc)

        def save_session(self):
            try:
                self.store_editor()
                self.sync_config()
                path = filedialog.asksaveasfilename(defaultextension='.json', initialfile='preenchimento_vacinas.json',
                                                   filetypes=[('Preenchimento das etiquetas', '*.json')])
                if path:
                    write_session(path, self.records, self.config, self.source)
                    self.autosave()
                    self.status.configure(text='Preenchimento salvo em ' + str(path))
            except Exception as exc:
                self.error(exc)

        def open_session(self, path=None):
            if not path:
                path = filedialog.askopenfilename(filetypes=[('Preenchimento das etiquetas', '*.json')])
            if not path:
                return
            try:
                records, config, source = read_session(path)
                self.records, self.config, self.source = records, config, source
                self.current_id = None
                self.load_config_controls()
                self.search.set('')
                self.refresh_tree()
                if records:
                    self.tree.selection_set(records[0].id)
                    self.load_editor(records[0].id)
                self.update_summary()
                self.status.configure(text='Preenchimento recuperado. Confira os dados antes de imprimir.')
            except Exception as exc:
                self.error(exc)

        def review_csv(self):
            try:
                self.store_editor()
                path = filedialog.asksaveasfilename(defaultextension='.csv', initialfile='conferencia_etiquetas.csv',
                                                   filetypes=[('CSV para conferência', '*.csv')])
                if path:
                    export_review_csv(path, self.records)
                    self.status.configure(text='Conferência exportada. Para retomar a edição no aplicativo, use Salvar preenchimento.')
            except Exception as exc:
                self.error(exc)

        def prepare(self, validation=True):
            self.store_editor()
            self.sync_config()
            self.update_summary()
            self.refresh_tree()
            self.autosave()
            if validation:
                validate_job(self.records, self.config)
            return copy.deepcopy(self.records), copy.deepcopy(self.config)

        def preview_job(self):
            try:
                records, config = self.prepare(False)
                total = sum(r.quantidade * config.vias for r in active_records(records))
                if not total:
                    raise ValueError('Marque um produto com quantidade maior que zero para ver o lote.')
                pages = (total + 1) // 2
                pending = sum(bool(missing_fields(r)) for r in active_records(records))
                window = tk.Toplevel(self.window)
                window.transient(self.window)
                window.title('Prévia das etiquetas — ' + str(total) + ' adesivos')
                fit_window(window, (1080, 650))
                detail = 'dados pendentes' if config.exigir_dados_completos else 'campos opcionais em branco'
                info = ttk.Label(window, text=(f'PRÉVIA: {pending} linha(s) com {detail}.'
                                 if pending else f'{total} adesivos completos, em {pages} par(es).'),
                                 padding=8, foreground='#855b1d' if pending else '#20694f')
                info.pack(fill='x')
                self.orientation_controls(window).pack(fill='x', padx=12, pady=(0, 8))
                self.font_controls(window).pack(fill='x', padx=12, pady=(0, 8))
                canvas = tk.Canvas(window, bg='#dce3ee', highlightthickness=0, width=1, height=1)
                canvas.pack(fill='both', expand=True, padx=12)
                page = tk.IntVar(value=1)
                photo = [None]
                image_store = [None]
                cache_key = [None]
                draw_after = [None]
                def draw(_=None):
                    draw_after[0] = None
                    if not window.winfo_exists():
                        return
                    width, height = canvas.winfo_width(), canvas.winfo_height()
                    if width < 2 or height < 2:
                        return
                    try:
                        p = min(pages, max(1, page.get()))
                        page.set(p)
                        key = (p, config.orientacao, config.fonte_pt, config.fonte_negrito)
                        if key != cache_key[0] or image_store[0] is None:
                            image_store[0] = render_pair(pair_at(records, config, p - 1), config)
                            cache_key[0] = key
                        image = image_store[0]
                        shown = image.convert('L').resize(preview_dimensions(image.size, (width, height)), Image.Resampling.LANCZOS)
                        photo[0] = ImageTk.PhotoImage(shown)
                        canvas.delete('all')
                        canvas.create_image(width // 2, height // 2, image=photo[0], anchor='center')
                        counter.configure(text=f'Par {p} de {pages}   ·   {image.width / 8:g} × {image.height / 8:g} mm   ·   '
                                          + ORIENTATIONS[config.orientacao] + f' · {config.fonte_pt:g} pt')
                    except (ValueError, OSError) as exc:
                        image_store[0] = None
                        canvas.delete('all')
                        canvas.create_text(width // 2, height // 2, text=str(exc), width=max(40, width - 28),
                                           fill='#855b1d', font=('Segoe UI', 11), justify='center')
                        counter.configure(text='Ajuste o tamanho da fonte para caber na etiqueta.')
                def schedule_draw(_=None):
                    if draw_after[0]:
                        window.after_cancel(draw_after[0])
                    draw_after[0] = window.after(40, draw)
                counter = ttk.Label(window, text='', padding=(12, 5))
                counter.pack(fill='x')
                nav = FlowFrame(window)
                nav.pack(fill='x', padx=6)
                def step(delta):
                    page.set(min(pages, max(1, page.get() + delta)))
                    draw()
                nav.add(self.button(nav, 'Anterior', lambda: step(-1)))
                nav.add(self.button(nav, 'Próximo', lambda: step(1)))
                def save_png():
                    if image_store[0] is None:
                        messagebox.showinfo(APP_NAME, 'Corrija a fonte para gerar uma prévia válida.', parent=window)
                        return
                    path = filedialog.asksaveasfilename(defaultextension='.png', initialfile=f'previa_par_{page.get()}.png',
                                                       filetypes=[('Prévia PNG', '*.png')], parent=window)
                    if path:
                        image_store[0].save(path, dpi=(203.2, 203.2))
                nav.add(self.button(nav, 'Salvar esta prévia PNG', save_png))
                canvas.bind('<Configure>', schedule_draw)
                def typography_updated(*_):
                    if window.winfo_exists():
                        try:
                            config.orientacao = self.orientation_var.get()
                            config.fonte_pt = float(self.font_size_var.get().replace(',', '.'))
                            config.fonte_negrito = self.font_bold_var.get()
                            config.check()
                        except ValueError:
                            return
                        schedule_draw()
                traces = [(var, var.trace_add('write', typography_updated))
                          for var in (self.orientation_var, self.font_size_var, self.font_bold_var)]
                def cleanup(event):
                    if event.widget == window:
                        for var, trace in traces:
                            var.trace_remove('write', trace)
                        if draw_after[0]:
                            window.after_cancel(draw_after[0])
                window.bind('<Destroy>', cleanup, add='+')
                def resize_popup(event):
                    if event.widget == window:
                        info.configure(wraplength=max(120, event.width - 24))
                        counter.configure(wraplength=max(120, event.width - 24))
                window.bind('<Configure>', resize_popup, add='+')
                window.after(100, draw)
            except Exception as exc:
                self.error(exc)

        def save_zpl(self):
            try:
                records, config = self.prepare()
                path = filedialog.asksaveasfilename(defaultextension='.zpl', initialfile='etiquetas_vacinas.zpl',
                                                   filetypes=[('ZPL para Zebra', '*.zpl')])
                if path:
                    self.run_background(lambda: f'ZPL salvo com {export_zpl(path, records, config)} par(es): {path}')
            except Exception as exc:
                self.error(exc)

        def print_job(self, alignment=False):
            try:
                if self.busy:
                    return
                records, config = self.prepare(not alignment)
                if config.conexao == 'Windows / USB' and not config.impressora:
                    self.tabs.select(1)
                    raise ValueError('Escolha a Zebra na aba Medidas e impressão.')
                if config.conexao == 'Rede TCP/IP' and not config.ip:
                    self.tabs.select(1)
                    raise ValueError('Informe o IP da impressora na aba Medidas e impressão.')
                if not alignment and 'ZT231' not in config.impressora.upper().replace(' ', '') and config.conexao == 'Windows / USB':
                    if not messagebox.askyesno('Conferir impressora',
                            f'A fila escolhida é “{config.impressora}”.\nEla aceita ZPL e é a impressora de etiquetas correta?', parent=self.window):
                        return
                def work():
                    chunks = [image_to_zpl(render_alignment(config))] if alignment else job_chunks(records, config)
                    if config.conexao == 'Rede TCP/IP':
                        return send_network(config.ip, config.porta, chunks)
                    return send_windows(config.impressora, chunks)
                self.run_background(work)
            except Exception as exc:
                self.error(exc)

        def run_background(self, work):
            if self.busy:
                return
            self.busy = True
            for button in self.print_buttons:
                button.configure(state='disabled')
            self.status.configure(text='Preparando / enviando etiquetas. Aguarde o resultado antes de reenviar.')
            def run():
                try:
                    self.messages.put((True, work()))
                except Exception as exc:
                    self.messages.put((False, str(exc)))
            threading.Thread(target=run, daemon=True).start()

        def poll(self):
            try:
                while True:
                    ok, result = self.messages.get_nowait()
                    self.busy = False
                    for button in self.print_buttons:
                        button.configure(state='normal')
                    self.status.configure(text=result)
                    if ok:
                        messagebox.showinfo(APP_NAME, result, parent=self.window)
                    else:
                        self.error(result)
            except queue.Empty:
                pass
            self.root.after(150, self.poll)

        def close(self):
            if self.embedded and on_close is not None:
                on_close()
                return
            if self.busy:
                messagebox.showinfo(APP_NAME, 'Aguarde o término do envio antes de fechar o aplicativo.', parent=self.window)
                return
            try:
                self.store_editor()
                self.sync_config()
                self.autosave()
            except Exception as exc:
                if not messagebox.askyesno('Fechar aplicativo', str(exc) + '\nFechar sem salvar a última edição?', parent=self.window):
                    return
            self.root.destroy()

    if os.name == 'nt' and parent is None:
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except (AttributeError, OSError):
            pass
    root = parent if parent is not None else tk.Tk()
    instance = App(root)
    if run_loop:
        root.mainloop()
    return root, instance


def main():
    parser = argparse.ArgumentParser(description=APP_NAME)
    parser.add_argument('--planilha', type=Path, help='Planilha Excel, LibreOffice ou CSV para abrir na interface')
    parser.add_argument('--conferir', type=Path, help='Exibe um resumo da importação, sem abrir a interface')
    args = parser.parse_args()
    try:
        need_pillow()
        if args.conferir:
            sheets, date1904 = read_workbook(args.conferir)
            for name, rows in sheets:
                if not find_header(rows)[1]:
                    print(name + ': sem cabeçalho completo; não importada.')
                    continue
                records, notices = records_from_sheet(name, rows, date1904)
                print(json.dumps({'aba': name, 'linhas': len(records),
                                  'unidades_marcadas': sum(r.quantidade for r in active_records(records)),
                                  'pendencias': notices}, ensure_ascii=False, indent=2))
            return
        start_gui(args.planilha)
    except Exception as exc:
        error = traceback.format_exc()
        try:
            path = storage_dir() / 'erro_inicio.txt'
            path.write_text(error, encoding='utf-8')
            text = f'Não foi possível iniciar: {exc}\n\nExecute INSTALAR_TUDO.bat.\nDetalhes: {path}'
            if os.name == 'nt':
                import ctypes
                ctypes.windll.user32.MessageBoxW(None, text, APP_NAME, 0x10)
            else:
                print(error, file=sys.stderr)
        except Exception:
            print(error, file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()

