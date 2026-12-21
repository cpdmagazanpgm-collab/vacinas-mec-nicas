from __future__ import annotations

import csv
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

CENTAVO = Decimal('0.01')
TIPOS = ('COMBO', 'LEVE_PAGUE', 'SEGUNDA_UNIDADE', 'OFERTA')


class ErroDados(ValueError):
    pass


def normalizar(value) -> str:
    text = unicodedata.normalize('NFKD', str(value or '').upper())
    return re.sub(r'[^A-Z0-9]', '', ''.join(c for c in text if not unicodedata.combining(c)))


def texto(value) -> str:
    return re.sub(r'\s+', ' ', str(value or '')).strip()


def vazio(value) -> bool:
    return value is None or (isinstance(value, str) and value.strip() in ('', '-', '—'))


def numero(value, nome='valor', obrigatorio=False) -> Decimal | None:
    if vazio(value):
        if obrigatorio:
            raise ErroDados(f'{nome}: não preenchido.')
        return None
    if isinstance(value, bool):
        raise ErroDados(f'{nome}: valor inválido.')
    if isinstance(value, (int, float, Decimal)):
        s = str(value)
    else:
        s = str(value).strip().replace('R$', '').replace('%', '')
        s = s.replace('\u00a0', '').replace(' ', '')
        if ',' in s:
            s = s.replace('.', '').replace(',', '.')
        elif re.fullmatch(r'\d{1,3}(?:\.\d{3})+', s):
            s = s.replace('.', '')
    try:
        result = Decimal(s)
    except InvalidOperation:
        raise ErroDados(f'{nome}: "{value}" não é um número válido.') from None
    if not result.is_finite() or abs(result) > Decimal('100000000'):
        raise ErroDados(f'{nome}: número fora do limite.')
    return result


def dinheiro(value: Decimal) -> Decimal:
    return value.quantize(CENTAVO, rounding=ROUND_HALF_UP)


def moeda(value: Decimal) -> str:
    s = f'{dinheiro(value):,.2f}'
    return s.replace(',', '#').replace('.', ',').replace('#', '.')


def inteiro(value, nome, padrao=None, minimo=1, maximo=9999):
    n = numero(value, nome)
    if n is None and padrao is not None:
        return padrao
    if n is None or n != n.to_integral_value() or not minimo <= n <= maximo:
        raise ErroDados(f'{nome}: informe um inteiro entre {minimo} e {maximo}.')
    return int(n)


def data(value, nome='data', epoch=None) -> date | None:
    if vazio(value):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        from openpyxl.utils.datetime import from_excel, WINDOWS_EPOCH
        try:
            result = from_excel(value, epoch=epoch or WINDOWS_EPOCH)
            if isinstance(result, datetime):
                return result.date()
        except (ValueError, OverflowError):
            pass
    else:
        s = str(value).strip()
        for fmt in ('%d/%m/%Y', '%d/%m/%y', '%Y-%m-%d', '%d-%m-%Y', '%d.%m.%Y'):
            try:
                return datetime.strptime(s, fmt).date()
            except ValueError:
                pass
    raise ErroDados(f'{nome}: "{value}" inválida. Use DD/MM/AAAA.')


def identificador(value, formato='') -> str:
    if vazio(value):
        return ''
    if isinstance(value, (float, int, Decimal)) and not isinstance(value, bool):
        n = Decimal(str(value))
        if not n.is_finite() or n != n.to_integral_value() or abs(n) >= Decimal('1e20'):
            raise ErroDados('Código/EAN com casas decimais.')
        s = str(int(n))
        if re.fullmatch(r'0+', formato or ''):
            s = s.zfill(len(formato))
        return s
    s = texto(value)
    if re.fullmatch(r'\d+\.0', s):
        s = s[:-2]
    return s


@dataclass
class Produto:
    codigo: str
    descricao: str
    unitario: Decimal
    tipo: str
    quantidade: int = 1
    pague: int | None = None
    combo: Decimal | None = None
    medio: Decimal | None = None
    desconto: Decimal | None = None
    oferta: Decimal | None = None
    inicio: date | None = None
    fim: date | None = None
    ean: str = ''
    copias: int = 1
    origem: str = ''
    avisos: list[str] = field(default_factory=list)

    def validar(self):
        if not self.codigo or len(self.codigo) > 40:
            raise ErroDados('Código ausente ou maior que 40 caracteres.')
        if not self.descricao or len(self.descricao) > 180:
            raise ErroDados('Descrição ausente ou maior que 180 caracteres.')
        if not self.unitario.is_finite() or self.unitario <= 0:
            raise ErroDados('Preço unitário deve ser maior que zero.')
        if self.tipo not in TIPOS:
            raise ErroDados('Tipo de promoção desconhecido.')
        inteiro(self.copias, 'Etiquetas', minimo=1, maximo=999)
        if self.fim is None:
            raise ErroDados('Final da oferta ausente. Não foi usada a validade do produto.')
        if self.inicio and self.inicio > self.fim:
            raise ErroDados('Início da oferta posterior ao final.')
        if self.tipo in ('COMBO', 'SEGUNDA_UNIDADE', 'LEVE_PAGUE'):
            inteiro(self.quantidade, 'Quantidade do combo', minimo=2, maximo=99)
            if self.combo is None or self.combo <= 0 or not self.combo.is_finite():
                raise ErroDados('Preço total do combo ausente ou inválido.')
            if self.medio is not None and (not self.medio.is_finite() or self.medio <= 0):
                raise ErroDados('Preço por unidade do combo deve ser maior que zero.')
            if self.medio is not None:
                # Cada unidade e o total podem ter sido arredondados separadamente.
                tolerance = CENTAVO * Decimal(self.quantidade + 1) / 2 + Decimal('0.000001')
                if abs(self.medio * self.quantidade - self.combo) > tolerance:
                    raise ErroDados('Preço por unidade diverge do total e da quantidade do combo. Confira COMBO e UNIDADE.')
        if self.tipo == 'LEVE_PAGUE':
            if self.pague is None or not 1 <= self.pague < self.quantidade:
                raise ErroDados('Leve e pague: a quantidade paga deve ser menor que a levada.')
            if abs(dinheiro(self.combo) - dinheiro(self.unitario * self.pague)) > CENTAVO:
                raise ErroDados('Combo não confere com preço unitário × quantidade paga.')
        if self.tipo == 'SEGUNDA_UNIDADE':
            if self.quantidade != 2 or self.desconto is None or not 0 < self.desconto <= 100:
                raise ErroDados('Desconto da 2ª unidade inválido.')
            expected = dinheiro(self.unitario * (2 - self.desconto / 100))
            if abs(expected - dinheiro(self.combo)) > CENTAVO:
                raise ErroDados('Combo não confere com o desconto na 2ª unidade.')
        if self.tipo == 'OFERTA' and (self.oferta is None or self.oferta <= 0 or not self.oferta.is_finite()):
            raise ErroDados('Preço da oferta ausente ou inválido.')
        return self

    def situacao(self, hoje=None):
        hoje = hoje or date.today()
        if self.fim and self.fim < hoje:
            return 'Vencida'
        if self.inicio and self.inicio > hoje:
            return 'Programada'
        return 'Vigente'


ALIASES_RAW = {
    'codigo': ['CÓDIGO', 'COD', 'CÓDIGO PRODUTO', 'COD PRODUTO', 'SKU', 'CODIGO INTERNO'],
    'ean': ['EAN', 'EAN13', 'CÓDIGO DE BARRAS', 'COD BARRAS'],
    'descricao': ['DESCRIÇÃO', 'PRODUTO', 'DESCRIÇÃO PRODUTO', 'NOME PRODUTO', 'NOME DO PRODUTO'],
    'unitario': ['PV ATUAL', 'PREÇO UNITÁRIO', 'VALOR UNITÁRIO', 'PREÇO NORMAL', 'PV', 'PREÇO ATUAL'],
    'acao': ['SOLICITAÇÃO FORNECEDOR', 'TIPO PROMOÇÃO', 'TIPO DE PROMOÇÃO', 'PROMOÇÃO', 'TIPO OFERTA', 'AÇÃO'],
    'rebaixa': ['PREÇO REBAIXA', 'PREÇO OFERTA', 'VALOR OFERTA', 'PREÇO PROMOCIONAL'],
    'combo': ['COMBO', 'PREÇO COMBO', 'VALOR COMBO', 'PREÇO TOTAL COMBO', 'TOTAL COMBO'],
    'medio': ['UNIDADE', 'PREÇO MÉDIO COMBO', 'PREÇO POR UNIDADE COMBO', 'PREÇO CADA', 'VALOR CADA'],
    'quantidade': ['QUANTIDADE COMBO', 'QTD COMBO', 'QTDE COMBO', 'LEVE', 'QUANTIDADE LEVADA'],
    'pague': ['QUANTIDADE PAGA', 'QTD PAGA', 'PAGUE'],
    'desconto': ['DESCONTO 2ª UNIDADE (%)', 'DESCONTO 2ª UNIDADE', 'DESCONTO SEGUNDA UNIDADE', 'DESCONTO 2 UND'],
    'inicio': ['PERÍODO INÍCIO', 'INÍCIO OFERTA', 'DATA INÍCIO', 'INÍCIO', 'VÁLIDO DE'],
    'fim': ['PERÍODO FINAL', 'FINAL OFERTA', 'FIM OFERTA', 'DATA FINAL', 'DATA FIM', 'VÁLIDO ATÉ', 'VALIDADE OFERTA', 'FINAL'],
    'copias': ['ETIQUETAS', 'CÓPIAS', 'QTD ETIQUETAS', 'QUANTIDADE ETIQUETAS'],
}
ALIASES = {normalizar(name): key for key, names in ALIASES_RAW.items() for name in names}


@dataclass
class ResultadoImportacao:
    produtos: list[Produto] = field(default_factory=list)
    erros: list[str] = field(default_factory=list)
    avisos: list[str] = field(default_factory=list)
    cabecalhos: list[str] = field(default_factory=list)

    def relatorio(self):
        lines = [f'{len(self.produtos)} produtos importados.', f'{len(self.erros)} linhas com problemas.']
        if self.erros:
            lines += ['\nLINHAS NÃO IMPORTADAS'] + self.erros
        all_warnings = self.avisos + [f'{p.origem}: {a}' for p in self.produtos for a in p.avisos]
        if all_warnings:
            lines += ['\nAVISOS'] + all_warnings
        lines += ['\nCOLUNAS RECONHECIDAS'] + self.cabecalhos
        return '\n'.join(lines)


def _quantidades_promocao(promo_text, quantidade=None, paga=None):
    upper = promo_text.upper()
    long_rules = re.findall(
        r'\bLEVE\s+(\d+)\s*(?:UNIDADES?|UNDS?\.?|UN\.?)?\s*(?:E\s*)?PAGUE\s+(\d+)\b', upper)
    short_rules = re.findall(r'(?<![A-Z0-9])L\s*(\d+)\s*P\s*(\d+)(?![A-Z0-9])', upper)
    if re.search(r'\bL\s*\d+\s*P', upper) and not short_rules:
        raise ErroDados('Regra leve/pague inválida. Use, por exemplo, L3P2 ou LEVE 3 PAGUE 2.')
    rules = {(int(q), int(p)) for q, p in long_rules + short_rules}
    if len(rules) > 1:
        raise ErroDados('Regras leve/pague divergentes entre os textos da promoção.')
    quantities = {int(q) for q in re.findall(r'\b(?:LEVE\s+|COMBO\s*:?\s*)(\d+)\b', upper)}
    if not quantities and not rules:
        quantities = {int(q) for q in re.findall(r'\b(\d+)\s*(?:UNIDADES?|UNDS?\.?|UN\b)', upper)}
    if quantidade is not None:
        quantities.add(quantidade)
    if rules:
        taken, paid = next(iter(rules))
        quantities.add(taken)
        if paga is not None and paga != paid:
            raise ErroDados('Quantidade paga diverge da regra leve/pague da planilha.')
        paga = paid
    if len(quantities) > 1:
        raise ErroDados('Quantidade do combo divergente entre as colunas e o texto da promoção.')
    return next(iter(quantities)) if quantities else None, paga, bool(rules)


def montar_produto(row, origem='', formats=None, epoch=None) -> Produto:
    formats = formats or {}
    cod = identificador(row.get('codigo'), formats.get('codigo', ''))
    ean = identificador(row.get('ean'), formats.get('ean', ''))
    if not cod:
        cod = ean
    unit = numero(row.get('unitario'), 'Preço unitário', True)
    combo = numero(row.get('combo'), 'Preço combo')
    medio = numero(row.get('medio'), 'Preço médio')
    rebaixa = row.get('rebaixa')
    action = texto(row.get('acao'))
    rebaixa_text = texto(rebaixa) if isinstance(rebaixa, str) else ''
    promo_text = action + ' ' + rebaixa_text
    normalized = normalizar(action)
    quantity = inteiro(row['quantidade'], 'Quantidade combo', maximo=99) if not vazio(row.get('quantidade')) else None
    paid = inteiro(row['pague'], 'Quantidade paga', maximo=98) if not vazio(row.get('pague')) else None
    discount = numero(row.get('desconto'), 'Desconto 2ª unidade')
    if discount is not None and 0 < discount < 1:
        discount *= 100
    quantity, paid, lp = _quantidades_promocao(promo_text, quantity, paid)
    second = re.search(r'(\d+(?:[,.]\d+)?)\s*%.*?NA\s*2', promo_text.upper())
    if second and discount is None:
        discount = numero(second.group(1), 'Desconto 2ª unidade')
    if quantity is None and combo is not None and medio is not None and medio > 0:
        ratio = combo / medio
        rounded = int(ratio.to_integral_value(rounding=ROUND_HALF_UP))
        if 2 <= rounded <= 99 and abs(ratio - rounded) < Decimal('0.01'):
            quantity = rounded
    if normalized == 'LEVEPAGUE' or lp or paid is not None:
        tipo = 'LEVE_PAGUE'
        if quantity is None or paid is None:
            raise ErroDados('Leve e pague sem quantidades. Informe LEVE e PAGUE.')
        if combo is None:
            combo = dinheiro(unit * paid)
    elif normalized in ('SEGUNDAUNIDADE', 'DESCONTO2UNIDADE') or second or discount is not None:
        tipo = 'SEGUNDA_UNIDADE'
        quantity = quantity or 2
        if combo is None and discount is not None:
            combo = dinheiro(unit * (2 - discount / 100))
    elif normalized in ('COMBO', 'LEVE', 'COMBOPROMOCIONAL') or combo is not None or 'COMBO' in promo_text.upper():
        tipo = 'COMBO'
        if quantity is None:
            raise ErroDados('Combo sem quantidade identificável. Informe QUANTIDADE COMBO.')
        if combo is None and medio is not None:
            combo = dinheiro(medio * quantity)
    else:
        tipo = 'OFERTA'
    offer = None
    if tipo == 'OFERTA':
        offer = numero(rebaixa, 'Preço oferta')
        if offer is None:
            if normalized in ('', 'OFERTA', 'UNITARIO', 'UNIDADE', 'PRECOUNITARIO'):
                offer = unit
            else:
                raise ErroDados(f'Promoção não reconhecida: "{action}". Não foi inventado um preço.')
    if not vazio(row.get('quantidade')) and tipo == 'OFERTA' and quantity != 1:
        raise ErroDados('Quantidade de combo preenchida, mas faltam dados da promoção.')
    p = Produto(codigo=cod, ean=ean, descricao=texto(row.get('descricao')), unitario=unit,
                tipo=tipo, quantidade=quantity or 1, pague=paid, combo=combo, medio=medio,
                desconto=discount, oferta=offer, inicio=data(row.get('inicio'), 'Início oferta', epoch),
                fim=data(row.get('fim'), 'Final oferta', epoch),
                copias=inteiro(row.get('copias'), 'Etiquetas', 1, maximo=999), origem=origem)
    p.validar()
    return p


def _ler_linhas(rows, titulo, result, epoch=None):
    mapping = None
    seen_descriptions = False
    for row_no, values, formulas, formats in rows:
        candidate = {}
        for col, value in enumerate(values):
            key = ALIASES.get(normalizar(value))
            if key and key not in candidate:
                candidate[key] = col
        if 'descricao' in candidate and ('unitario' in candidate or 'rebaixa' in candidate):
            mapping = candidate
            seen_descriptions = True
            labels = ', '.join(texto(values[c]) for c in mapping.values())
            if labels not in result.cabecalhos:
                result.cabecalhos.append(labels)
            continue
        if mapping is None:
            continue
        record = {key: values[col] if col < len(values) else None for key, col in mapping.items()}
        if all(vazio(record.get(k)) for k in ('descricao', 'codigo', 'ean', 'unitario')):
            continue
        origin = f'{titulo}, linha {row_no}'
        # Fórmulas sem cache ou com erros não viram preços vazios/silenciosos.
        failures = []
        for key, col in mapping.items():
            value = record[key]
            formula = formulas[col] if col < len(formulas) else None
            if isinstance(formula, str) and formula.startswith('=') and value is None:
                failures.append(f'{key}: fórmula sem resultado salvo. Abra no Excel/LibreOffice, recalcule e salve.')
            if isinstance(value, str) and value in ('#REF!', '#DIV/0!', '#VALUE!', '#N/A', '#NUM!', '#NAME?', '#NULL!'):
                failures.append(f'{key}: erro de fórmula {value}.')
        try:
            if failures:
                raise ErroDados(' '.join(failures))
            field_formats = {key: formats[col] for key, col in mapping.items() if col < len(formats)}
            result.produtos.append(montar_produto(record, origin, field_formats, epoch))
        except ErroDados as exc:
            result.erros.append(f'{origin}: {exc}')
    return seen_descriptions


def importar(path: str | Path) -> ResultadoImportacao:
    path = Path(path)
    if not path.is_file():
        raise ErroDados('Arquivo não encontrado.')
    if path.stat().st_size > 50 * 1024 * 1024:
        raise ErroDados('Planilha maior que 50 MB. Separe o arquivo em partes.')
    result = ResultadoImportacao()
    recognized = False
    if path.suffix.lower() in ('.xlsx', '.xlsm'):
        from openpyxl import load_workbook
        cached = formula_book = None
        try:
            cached = load_workbook(path, data_only=True, read_only=True, keep_links=False)
            formula_book = load_workbook(path, data_only=False, read_only=True, keep_links=False)
            for sheet in cached:
                formula_sheet = formula_book[sheet.title]
                if (sheet.max_row or 0) > 100000 or (sheet.max_column or 0) > 300:
                    raise ErroDados(f'Aba {sheet.title}: limite de 100.000 linhas e 300 colunas.')
                def rows():
                    for n, (vals, forms) in enumerate(zip(sheet.iter_rows(), formula_sheet.iter_rows()), 1):
                        yield n, [c.value for c in vals], [c.value for c in forms], [c.number_format for c in forms]
                recognized = _ler_linhas(rows(), sheet.title, result, cached.epoch) or recognized
        except ErroDados:
            raise
        except Exception as exc:
            raise ErroDados(f'Não foi possível ler o Excel: {exc}') from exc
        finally:
            if cached is not None:
                cached.close()
            if formula_book is not None:
                formula_book.close()
    elif path.suffix.lower() in ('.csv', '.tsv', '.txt'):
        raw = path.read_bytes()
        try:
            content = raw.decode('utf-8-sig')
        except UnicodeDecodeError:
            content = raw.decode('cp1252')
        try:
            dialect = csv.Sniffer().sniff(content[:8192], delimiters=';,\t')
        except csv.Error:
            dialect = None
        parsed = csv.reader(content.splitlines(), dialect) if dialect else csv.reader(content.splitlines(), delimiter='\t' if path.suffix.lower() == '.tsv' else ';')
        rows = ((n, vals, [], []) for n, vals in enumerate(parsed, 1))
        recognized = _ler_linhas(rows, path.name, result)
    else:
        raise ErroDados('Use Excel .xlsx/.xlsm ou CSV. Para .xls antigo, salve como .xlsx.')
    if not recognized:
        raise ErroDados('Nenhum cabeçalho reconhecido. São necessários DESCRIÇÃO e PREÇO UNITÁRIO/PV ATUAL. Consulte a planilha modelo.')
    counts = {}
    for p in result.produtos:
        if p.codigo in counts:
            result.avisos.append(f'{p.origem}: código {p.codigo} repetido. As duas linhas foram mantidas.')
        counts[p.codigo] = counts.get(p.codigo, 0) + 1
    if not result.produtos:
        raise ErroDados('Nenhum produto válido.\n\n' + result.relatorio())
    return result
