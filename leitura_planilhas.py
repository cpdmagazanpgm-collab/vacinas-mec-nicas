#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Leitores de dados para o editor de etiquetas. Não executa macros nem fórmulas.

O nome do arquivo não participa da identificação de campos. Todos os leitores
retornam (nome da aba, [(número da linha, {coluna: valor})]), com linhas físicas
preservadas. Excel antigo usa xlrd; os outros formatos usam a biblioteca padrão.
"""
from __future__ import annotations

import csv
import datetime as dt
import io
from pathlib import Path
import posixpath
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from html.parser import HTMLParser


FIELDS = {
    'descricao': 'Descrição do produto', 'nome': 'Nome da vacina / produto',
    'fabricante': 'Fabricante', 'fabricacao': 'Data de fabricação',
    'validade': 'Validade', 'lote': 'Lote', 'quantidade': 'Quantidade de unidades',
    'complemento': 'Complemento', 'rms': 'Código interno / RMS', 'ean': 'EAN / código de barras',
    'data_aplicacao': 'DATA da aplicação (opcional)', 'assinatura': 'ASS. (opcional)',
}
HEADER_ALIASES = {
    'descricao': ('DESCRICAO', 'DESCRICAO DO PRODUTO', 'PRODUTO', 'DESCRICAO PRODUTO',
                  'DESCRICAO DA VACINA', 'DESCRICAO VACINA', 'ITEM', 'MEDICAMENTO',
                  'DESCRIPTION', 'PRODUCT', 'PRODUCT DESCRIPTION', 'DESCRIPCION'),
    'nome': ('VACINA', 'NOME', 'NOME DA VACINA', 'NOME VACINA', 'NOME DO PRODUTO',
             'NOME PRODUTO', 'NOME COMERCIAL', 'VACINA PRODUTO', 'NOMBRE', 'NAME',
             'PRODUCT NAME', 'VACCINE', 'VACCINE NAME'),
    'rms': ('CODIGO RMS', 'RMS', 'COD RMS', 'CODIGO INTERNO', 'CODIGO', 'COD', 'SKU'),
    'ean': ('CODIGO EAN', 'EAN', 'COD EAN', 'CODIGO DE BARRAS', 'COD BARRAS', 'GTIN',
            'GTIN EAN', 'BARCODE', 'BAR CODE'),
    'quantidade': ('QTD', 'QUANTIDADE', 'QTDE', 'ESTOQUE', 'QTY', 'QUANTITY', 'STOCK',
                   'CANTIDAD', 'SALDO', 'SALDO ESTOQUE', 'QUANTIDADE EM ESTOQUE',
                   'QTD ESTOQUE', 'QTD UN', 'QUANTIDADE UNIDADES'),
    'validade': ('VALIDADE', 'VAL', 'VENCIMENTO', 'DATA VALIDADE', 'DATA DE VALIDADE',
                 'DT VALIDADE', 'DT VAL', 'DATA VENCIMENTO', 'DATA DE VENCIMENTO',
                 'VENC', 'CADUCIDAD', 'EXPIRY', 'EXPIRATION DATE', 'EXPIRY DATE', 'EXP'),
    'fabricacao': ('FABRICACAO', 'DATA FABRICACAO', 'DATA DE FABRICACAO', 'FABRICADO EM',
                   'DT FABRICACAO', 'DT FAB', 'DATA FAB', 'MFG DATE', 'MANUFACTURE DATE',
                   'MANUFACTURING DATE', 'MANUFACTURED', 'FECHA FABRICACION'),
    'fabricante': ('FABRICANTE', 'LABORATORIO', 'LAB', 'LABORATORIO FABRICANTE',
                   'NOME DO FABRICANTE', 'MANUFACTURER', 'MANUFACTURER NAME', 'MAKER'),
    'lote': ('LOTE', 'CODIGO LOTE', 'COD LOTE', 'NUMERO LOTE', 'NUMERO DO LOTE', 'N LOTE', 'N DO LOTE', 'LOTE N',
             'BATCH', 'BATCH NUMBER', 'BATCH NO', 'LOT', 'LOT NUMBER', 'LOT NO'),
    'complemento': ('COMPLEMENTO', 'SUBTITULO', 'COMPLEMENT', 'SUBTITLE'),
    'data_aplicacao': ('DATA APLICACAO', 'DATA DA APLICACAO', 'DATA DE APLICACAO',
                       'DT APLICACAO', 'APPLICATION DATE'),
    'assinatura': ('ASS', 'ASSINATURA', 'SIGNATURE'),
}
EXCEL_NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
ODF = {prefix: f'urn:oasis:names:tc:opendocument:xmlns:{suffix}:1.0' for prefix, suffix in
       [('office', 'office'), ('table', 'table'), ('text', 'text')]}
SS = 'urn:schemas-microsoft-com:office:spreadsheet'
FILE_TYPES = [
    ('Planilhas e arquivos de dados', '*.xlsx *.xlsm *.xltx *.xltm *.xls *.ods *.ots *.fods *.csv *.tsv *.txt *.xml *.html *.htm'),
    ('Excel', '*.xlsx *.xlsm *.xltx *.xltm *.xls'),
    ('LibreOffice / OpenDocument', '*.ods *.ots *.fods'),
    ('CSV / texto delimitado', '*.csv *.tsv *.txt'),
    ('Todos os arquivos', '*.*'),
]


def normalized(value):
    text = unicodedata.normalize('NFKD', str(value if value is not None else ''))
    return re.sub(r'[^A-Z0-9]+', ' ', ''.join(c for c in text if not unicodedata.combining(c)).upper()).strip()


def column_name(index):
    """Índice zero -> A, ..., Z, AA. Não depende de colunas fixas."""
    text, index = '', index + 1
    while index:
        index, digit = divmod(index - 1, 26)
        text = chr(65 + digit) + text
    return text


def column_index(name):
    index = 0
    for char in name:
        index = index * 26 + ord(char.upper()) - 64
    return index - 1


def header_field(value):
    key = normalized(value)
    reverse = {normalized(alias): field for field, aliases in HEADER_ALIASES.items() for alias in aliases}
    if key in reverse:
        return reverse[key]
    # Exemplos: VALIDADE (MM/AA), quantidade [unidades]. FAB. e DATA sozinhos
    # permanecem ambíguos e são escolhidos pelo usuário no importador.
    without_unit = re.sub(r'\s+(?:DD\s+)?MM\s+(?:AAAA|AA|YY|YYYY)$', '', key)
    without_unit = re.sub(r'\s+(?:UN|UNIDADE|UNIDADES)$', '', without_unit)
    return reverse.get(without_unit)


def mapping_from_row(cells):
    mapping, duplicates = {}, set()
    for col, value in cells.items():
        field = header_field(value)
        if field:
            if field in mapping:
                duplicates.add(field)
            else:
                mapping[field] = col
    # Duas colunas VALIDADE ou LOTE exigem uma escolha explícita.
    for field in duplicates:
        mapping.pop(field, None)
    return mapping


def find_header(rows):
    candidates = []
    for rn, cells in rows[:500]:
        mapping = mapping_from_row(cells)
        if 'descricao' in mapping or 'nome' in mapping:
            score = len(mapping) + (2 if 'quantidade' in mapping else 0)
            candidates.append((score, rn, mapping))
    if not candidates:
        return None, {}
    _, rn, mapping = max(candidates, key=lambda item: (item[0], -item[1]))
    return rn, mapping


def validate_mapping(mapping):
    if not ('descricao' in mapping or 'nome' in mapping):
        raise ValueError('Indique a coluna Nome da vacina / produto ou Descrição do produto.')
    columns = list(mapping.values())
    if len(columns) != len(set(columns)):
        raise ValueError('Uma coluna foi associada a dois campos. Escolha apenas um significado por coluna.')
    if any(key not in FIELDS or not re.fullmatch(r'[A-Z]+', col) for key, col in mapping.items()):
        raise ValueError('Associação de colunas inválida.')


def _number(text):
    value = float(text)
    return int(value) if value.is_integer() else value


def _padded_identifier(value, fmt):
    # Reconstrói somente máscaras inequívocas de zeros. Não transforma datas,
    # valores gerais nem formatos científicos em códigos inventados.
    if isinstance(value, (int, float)) and value >= 0 and float(value).is_integer() and re.fullmatch(r'0{2,32}', fmt or ''):
        return str(int(value)).zfill(len(fmt))
    return value


def read_xlsx(path):
    with zipfile.ZipFile(path) as z:
        shared = []
        if 'xl/sharedStrings.xml' in z.namelist():
            shared = [''.join(t.text or '' for t in si.findall('.//m:t', EXCEL_NS))
                      for si in ET.fromstring(z.read('xl/sharedStrings.xml')).findall('m:si', EXCEL_NS)]
        styles, date_styles = {}, set()
        if 'xl/styles.xml' in z.namelist():
            doc = ET.fromstring(z.read('xl/styles.xml'))
            formats = {int(f.get('numFmtId')): f.get('formatCode', '') for f in doc.findall('m:numFmts/m:numFmt', EXCEL_NS)}
            for i, xf in enumerate(doc.findall('m:cellXfs/m:xf', EXCEL_NS)):
                fmt_id = int(xf.get('numFmtId', '0'))
                styles[i] = formats.get(fmt_id, '')
                stripped = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', '', styles[i]).lower()
                if fmt_id in set(range(14, 23)) | set(range(27, 37)) | set(range(50, 59)) or (
                        re.search(r'[dy]', stripped) and re.search(r'[m/\-]', stripped)):
                    date_styles.add(i)
        wb = ET.fromstring(z.read('xl/workbook.xml'))
        props = wb.find('m:workbookPr', EXCEL_NS)
        date1904 = props is not None and props.get('date1904') in ('1', 'true')
        epoch = dt.datetime(1904, 1, 1) if date1904 else dt.datetime(1899, 12, 30)
        rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        targets = {r.get('Id'): r.get('Target') for r in rels if r.get('TargetMode') != 'External'}
        sheets = []
        for sheet in wb.findall('m:sheets/m:sheet', EXCEL_NS):
            target = targets.get(sheet.get('{' + REL_NS + '}id'))
            if not target:
                continue
            internal = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/' + target)
            if not internal.startswith('xl/worksheets/'):
                continue
            doc = ET.fromstring(z.read(internal))
            rows = []
            for row in doc.findall('m:sheetData/m:row', EXCEL_NS):
                cells = {}
                for c in row.findall('m:c', EXCEL_NS):
                    col = re.sub(r'\d', '', c.get('r', ''))
                    if not col:
                        continue
                    val, typ = c.find('m:v', EXCEL_NS), c.get('t')
                    value = val.text or '' if val is not None else ''
                    if typ == 's' and value:
                        value = shared[int(value)]
                    elif typ == 'inlineStr':
                        value = ''.join(t.text or '' for t in c.findall('.//m:t', EXCEL_NS))
                    elif typ == 'd' and value:
                        value = dt.datetime.fromisoformat(value.replace('Z', '+00:00'))
                    elif typ == 'b' and value:
                        value = value == '1'
                    elif typ not in ('str', 'e') and value:
                        try:
                            value = _number(value)
                            style = int(c.get('s', '0'))
                            if style in date_styles:
                                value = epoch + dt.timedelta(days=value)
                            else:
                                value = _padded_identifier(value, styles.get(style))
                        except (ValueError, OverflowError):
                            pass
                    if c.find('m:f', EXCEL_NS) is not None and value == '':
                        value = '#FÓRMULA SEM VALOR SALVO'
                    if value != '' and value is not None:
                        cells[col] = value
                if cells:
                    rows.append((int(row.get('r')), cells))
            sheets.append((sheet.get('name'), rows))
    return sheets, date1904


def read_xls(path):
    try:
        import xlrd
    except ImportError as exc:
        raise RuntimeError('Para abrir Excel antigo (.xls), execute INSTALAR_TUDO.bat nesta versão.') from exc
    with xlrd.open_workbook(str(path), on_demand=True, formatting_info=True, ragged_rows=True) as book:
        sheets = []
        for name in book.sheet_names():
            sheet, rows = book.sheet_by_name(name), []
            for ri in range(sheet.nrows):
                cells = {}
                for ci, cell in enumerate(sheet.row(ri)):
                    if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        continue
                    value = cell.value
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        value = xlrd.xldate_as_datetime(value, book.datemode)
                    elif cell.ctype == xlrd.XL_CELL_ERROR:
                        value = xlrd.error_text_from_code.get(value, '#ERRO')
                    elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                        value = bool(value)
                    elif cell.ctype == xlrd.XL_CELL_NUMBER:
                        value = int(value) if value.is_integer() else value
                        key = book.xf_list[cell.xf_index].format_key
                        fmt = book.format_map.get(key)
                        value = _padded_identifier(value, fmt.format_str if fmt else '')
                    if value != '':
                        cells[column_name(ci)] = value
                if cells:
                    rows.append((ri + 1, cells))
            sheets.append((name, rows))
            book.unload_sheet(name)
    return sheets, False  # Datas numéricas já foram convertidas com book.datemode.


def _odf_text(node):
    result = node.text or ''
    for child in node:
        if child.tag == '{' + ODF['text'] + '}s':
            result += ' ' * min(1000, int(child.get('{' + ODF['text'] + '}c', '1')))
        elif child.tag == '{' + ODF['text'] + '}tab':
            result += '\t'
        elif child.tag == '{' + ODF['text'] + '}line-break':
            result += '\n'
        else:
            result += _odf_text(child)
        result += child.tail or ''
    return result


def _odf_value(cell):
    office = '{' + ODF['office'] + '}'
    typ = cell.get(office + 'value-type')
    text = '\n'.join(_odf_text(p) for p in cell.findall('text:p', ODF))
    if typ == 'date':
        return dt.datetime.fromisoformat(cell.get(office + 'date-value').replace('Z', '+00:00'))
    if typ in ('float', 'currency', 'percentage') and cell.get(office + 'value') is not None:
        return _number(cell.get(office + 'value'))
    if typ == 'boolean':
        return cell.get(office + 'boolean-value') == 'true'
    value = cell.get(office + 'string-value', text)
    if cell.get('{' + ODF['table'] + '}formula') and value == '' and typ is None:
        return '#FÓRMULA SEM VALOR SALVO'
    return value


def read_ods_root(doc):
    table_tag = '{' + ODF['table'] + '}'
    sheets = []
    spreadsheet = doc.find('.//office:spreadsheet', ODF)
    if spreadsheet is None:
        raise ValueError('O documento OpenDocument não contém uma planilha.')
    calc = spreadsheet.find('table:calculation-settings/table:null-date', ODF)
    date1904 = calc is not None and calc.get(table_tag + 'date-value') == '1904-01-01'
    for table in spreadsheet.findall('table:table', ODF):
        rows, ri = [], 1
        # Inclui linhas em grupos/cabeçalhos, sem capturar tabelas aninhadas.
        def iter_rows(parent):
            for child in parent:
                if child.tag == table_tag + 'table-row':
                    yield child
                elif child.tag in (table_tag + 'table-row-group', table_tag + 'table-header-rows', table_tag + 'table-rows'):
                    yield from iter_rows(child)
        for row in iter_rows(table):
            repeated_rows = int(row.get(table_tag + 'number-rows-repeated', '1'))
            cells, ci = {}, 0
            for cell in row:
                if cell.tag not in (table_tag + 'table-cell', table_tag + 'covered-table-cell'):
                    continue
                repeat = int(cell.get(table_tag + 'number-columns-repeated', '1'))
                value = _odf_value(cell)
                if value != '':
                    if repeat > 16384 or ci + repeat > 16384:
                        raise ValueError('A aba contém dados além de 16.384 colunas. Selecione uma tabela menor no arquivo de origem.')
                    for off in range(repeat):
                        cells[column_name(ci + off)] = value
                ci += repeat
            if cells:
                if repeated_rows > 100000 or len(rows) + repeated_rows > 500000:
                    raise ValueError('Há repetições demais de linhas com dados. Divida a planilha em arquivos menores.')
                for off in range(repeated_rows):
                    rows.append((ri + off, cells.copy()))
            ri += repeated_rows  # Vazios repetidos não são materializados.
        sheets.append((table.get(table_tag + 'name', f'Aba {len(sheets)+1}'), rows))
    return sheets, date1904


def read_csv(path, delimiter=None):
    raw = Path(path).read_bytes()
    if raw.startswith((b'\xff\xfe', b'\xfe\xff')):
        text = raw.decode('utf-16')
    else:
        try:
            text = raw.decode('utf-8-sig')
        except UnicodeDecodeError:
            text = raw.decode('cp1252')
    text = text.lstrip('\ufeff')
    lines = text.splitlines()
    offset = 0
    if lines and re.fullmatch(r'sep=.', lines[0], re.I):
        delimiter = lines[0][-1]
        text = '\n'.join(lines[1:])
        offset = 1
    if delimiter is None:
        try:
            delimiter = csv.Sniffer().sniff(text[:65536], delimiters=';,\t|').delimiter
        except csv.Error:
            counts = [(sum(line.count(sep) for line in lines[:20]), sep) for sep in (';', '\t', ',', '|')]
            delimiter = max(counts, key=lambda x: x[0])[1] if any(c for c, _ in counts) else ';'
    reader = csv.reader(io.StringIO(text, newline=''), delimiter=delimiter)
    rows = []
    for ri, values in enumerate(reader, 1 + offset):
        cells = {column_name(ci): val.strip() for ci, val in enumerate(values) if val.strip()}
        if cells:
            rows.append((ri, cells))
    return [(Path(path).stem, rows)], False


def read_spreadsheet_xml(doc):
    attr = '{' + SS + '}'
    sheets = []
    for worksheet in doc.findall(attr + 'Worksheet'):
        rows, ri = [], 0
        for row in worksheet.findall(attr + 'Table/' + attr + 'Row'):
            ri = int(row.get(attr + 'Index', ri + 1))
            cells, ci = {}, 0
            for cell in row.findall(attr + 'Cell'):
                ci = int(cell.get(attr + 'Index', ci + 1))
                data = cell.find(attr + 'Data')
                value = ''.join(data.itertext()) if data is not None else ''
                typ = data.get(attr + 'Type') if data is not None else None
                if typ == 'Number' and value:
                    value = _number(value)
                elif typ == 'DateTime' and value:
                    value = dt.datetime.fromisoformat(value.replace('Z', '+00:00'))
                if value != '':
                    cells[column_name(ci - 1)] = value
                ci += int(cell.get(attr + 'MergeAcross', '0'))
            if cells:
                rows.append((ri, cells))
        sheets.append((worksheet.get(attr + 'Name', f'Aba {len(sheets)+1}'), rows))
    return sheets, False


class _HTMLTables(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables, self.depth, self.rows, self.row, self.cell, self.attrs = [], 0, [], None, None, {}

    def handle_starttag(self, tag, attrs):
        if tag == 'table':
            self.depth += 1
            if self.depth == 1:
                self.rows = []
        elif self.depth == 1:
            if tag == 'tr':
                self.row = []
            elif tag in ('td', 'th') and self.row is not None:
                self.cell, self.attrs = [], dict(attrs)
            elif tag == 'br' and self.cell is not None:
                self.cell.append(' ')

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)

    def handle_endtag(self, tag):
        if self.depth == 1:
            if tag in ('td', 'th') and self.cell is not None:
                self.row.append(''.join(self.cell).strip())
                self.row.extend([''] * min(16384, max(0, int(self.attrs.get('colspan', '1')) - 1)))
                self.cell = None
            elif tag == 'tr' and self.row is not None:
                self.rows.append(self.row)
                self.row = None
            elif tag == 'table':
                self.tables.append(self.rows)
        if tag == 'table':
            self.depth = max(0, self.depth - 1)


def read_workbook(path):
    """Detecta o conteúdo real; não exige um nome de arquivo ou de aba específico."""
    path = Path(path)
    with path.open('rb') as stream:
        start = stream.read(8192)
    if zipfile.is_zipfile(path):
        with zipfile.ZipFile(path) as z:
            names = set(z.namelist())
            if 'xl/workbook.xml' in names:
                return read_xlsx(path)
            if 'content.xml' in names:
                return read_ods_root(ET.fromstring(z.read('content.xml')))
        raise ValueError('Formato compactado não reconhecido. Salve a planilha como XLSX ou ODS.')
    if start.startswith(b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1') or start[:2] in (b'\x09\x00', b'\x09\x02', b'\x09\x04', b'\x09\x08'):
        return read_xls(path)
    decoded = start.decode('utf-8-sig', errors='replace')
    if start.startswith((b'\xff\xfe', b'\xfe\xff')):
        decoded = start.decode('utf-16', errors='replace')
    if re.search(r'<(?:[\w-]+:)?(?:document|document-content|Workbook)\b', decoded):
        doc = ET.parse(path).getroot()
        if doc.tag == '{' + SS + '}Workbook':
            return read_spreadsheet_xml(doc)
        return read_ods_root(doc)
    if re.search(r'<table\b', decoded, flags=re.I):
        raw = path.read_bytes()
        if raw.startswith((b'\xff\xfe', b'\xfe\xff')):
            text = raw.decode('utf-16')
        else:
            try:
                text = raw.decode('utf-8-sig')
            except UnicodeDecodeError:
                text = raw.decode('cp1252')
        parser = _HTMLTables()
        parser.feed(text)
        return [(f'Tabela {i+1}', [(ri, {column_name(ci): value for ci, value in enumerate(values) if value})
                                  for ri, values in enumerate(table, 1) if any(values)])
                for i, table in enumerate(parser.tables)], False
    if b'\x00' in start and not start.startswith((b'\xff\xfe', b'\xfe\xff')):
        raise ValueError('Arquivo binário não reconhecido ou protegido por senha. Abra no Excel/LibreOffice e salve como XLSX ou ODS sem senha.')
    if path.suffix.lower() in ('.xlsb', '.numbers', '.pdf'):
        raise ValueError('Este formato precisa ser exportado como XLSX, ODS ou CSV antes de importar.')
    return read_csv(path, '\t' if path.suffix.lower() == '.tsv' else None)
