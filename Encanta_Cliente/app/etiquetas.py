from __future__ import annotations

import math
import os
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont, ImageOps

from .dados import Produto, dinheiro, moeda, CENTAVO

BASE_W, BASE_H = 1300, 700
LARGURA_MM, ALTURA_MM = 120, 60
BORDA_MARGEM_MM = 1.0
TAMANHOS = {'12 × 6 cm': (120, 60), '13 × 7 cm': (130, 70), '5,5 × 3,5 cm': (55, 35)}


class ErroEtiqueta(ValueError):
    pass


@dataclass(frozen=True)
class ConfigEtiqueta:
    dpi: int = 203
    margem_mm: float = 0.0
    deslocamento_x_mm: float = 0.0
    deslocamento_y_mm: float = 0.0
    logo_path: str = ''
    mostrar_logo: bool = True
    largura_mm: float = LARGURA_MM
    altura_mm: float = ALTURA_MM
    escala_percentual: float = 100.0

    @property
    def pontos_mm(self):
        if self.dpi not in (203, 300):
            raise ErroEtiqueta('Selecione a resolução 203 ou 300 dpi da impressora.')
        # Resoluções físicas da ZT231: 8 ou 12 pontos/mm.
        return 8 if self.dpi == 203 else 12

    @property
    def tamanho(self):
        return round(self.largura_mm * self.pontos_mm), round(self.altura_mm * self.pontos_mm)

    @property
    def rotacao_automatica(self):
        return 90 if self.largura_mm > 104 else 0

    def tamanho_rolo(self, rotacao=None):
        rotacao = self.rotacao_automatica if rotacao is None else rotacao
        if rotacao not in (0, 90, 180, 270):
            raise ErroEtiqueta('Selecione 0°, 90°, 180° ou 270° para a impressão.')
        width, height = (self.altura_mm, self.largura_mm) if rotacao in (90, 270) else (self.largura_mm, self.altura_mm)
        if width > 104:
            raise ErroEtiqueta('A largura de impressão ultrapassa 10,4 cm na ZT231. Selecione a rotação automática ou reduza a medida.')
        return width, height

    def validar(self):
        self.pontos_mm
        for value in (self.margem_mm, self.deslocamento_x_mm, self.deslocamento_y_mm, self.largura_mm, self.altura_mm, self.escala_percentual):
            if not math.isfinite(value):
                raise ErroEtiqueta('Tamanho, escala, margens e deslocamentos devem ser números finitos.')
        if not 35 <= self.largura_mm <= 300 or not 20 <= self.altura_mm <= 300:
            raise ErroEtiqueta('Neste modelo, use largura de 3,5 a 30 cm e altura de 2 a 30 cm.')
        if min(self.largura_mm, self.altura_mm) > 104:
            raise ErroEtiqueta('Uma das medidas deve ser de até 10,4 cm para a etiqueta caber na ZT231.')
        if not 25 <= self.escala_percentual <= 100:
            raise ErroEtiqueta('Escala da arte: use entre 25% e 100%.')
        if not 0 <= self.margem_mm <= 5:
            raise ErroEtiqueta('Margem extra: use entre 0 e 5 mm.')
        if abs(self.deslocamento_x_mm) > 5 or abs(self.deslocamento_y_mm) > 5:
            raise ErroEtiqueta('Deslocamento: use entre -5 e 5 mm.')
        return self


def _font_path(italic=False):
    windows = Path(os.environ.get('WINDIR', r'C:\Windows')) / 'Fonts'
    filenames = ('arialbi.ttf', 'segoeuiz.ttf') if italic else ('arialbd.ttf', 'segoeuib.ttf')
    paths = [windows / name for name in filenames]
    paths += [Path('/usr/share/fonts/truetype/dejavu') / ('DejaVuSans-BoldOblique.ttf' if italic else 'DejaVuSans-Bold.ttf')]
    for path in paths:
        if path.is_file():
            return str(path)
    return 'DejaVuSans-Bold.ttf'


@lru_cache(maxsize=256)
def fonte(size, italic=False):
    try:
        return ImageFont.truetype(_font_path(italic), max(1, int(size)))
    except OSError as exc:
        raise ErroEtiqueta('Não foi encontrada uma fonte TrueType. Instale Arial no Windows.') from exc


def _linhas(text, font, width, wrap):
    if not wrap:
        return str(text).split('\n')
    lines = []
    for paragraph in str(text).split('\n'):
        line = ''
        for word in paragraph.split():
            candidate = f'{line} {word}'.strip()
            if line and font.getlength(candidate) > width:
                lines.append(line)
                line = word
            else:
                line = candidate
        lines.append(line)
    return lines


def _texto(draw, text, box, scale, maximum=46, minimum=24, fill='black', align='center', wrap=False, max_lines=3, italic=False):
    x0, y0, x1, y1 = [round(v * scale) for v in box]
    width, height = x1 - x0, y1 - y0
    for size in range(round(maximum * scale), max(1, round(minimum * scale)) - 1, -1):
        f = fonte(size, italic)
        lines = _linhas(text, f, width, wrap)
        gap = round(size * 0.19)
        boxes = [f.getbbox(line or ' ') for line in lines]
        heights = [b[3] - b[1] for b in boxes]
        total_height = sum(heights) + gap * (len(lines) - 1)
        if len(lines) <= max_lines and all(f.getlength(line) <= width for line in lines) and total_height <= height:
            y = y0 + (height - total_height) / 2
            for line, bbox, h in zip(lines, boxes, heights):
                text_width = f.getlength(line)
                x = x0 if align == 'left' else x0 + (width - text_width) / 2
                draw.text((round(x - bbox[0]), round(y - bbox[1])), line, font=f, fill=fill)
                y += h + gap
            return
    raise ErroEtiqueta(f'Texto não cabe na etiqueta: "{text}". Reduza a descrição ou o código.')


def _preco(draw, value, box, scale):
    x0, y0, x1, y1 = [round(v * scale) for v in box]
    stroke = max(2, round(9 * scale))
    draw.rectangle((x0, y0, x1, y1), outline='white', width=stroke)
    currency_box = tuple(v / scale for v in (x0 + 16 * scale, y0 + 15 * scale, x0 + 113 * scale, y1 - 10 * scale))
    number_box = tuple(v / scale for v in (x0 + 116 * scale, y0 + 13 * scale, x1 - 20 * scale, y1 - 12 * scale))
    _texto(draw, 'R$:', currency_box, scale, maximum=55, minimum=36, fill='white')
    _texto(draw, moeda(value), number_box, scale, maximum=112, minimum=58, fill='white', max_lines=1)


def mensagem_promocao(p: Produto):
    if p.tipo == 'LEVE_PAGUE':
        message = f'LEVE {p.quantidade} UNIDADES\nE PAGUE {p.pague}'
        if p.medio is not None:
            message += f'\n(R$ {moeda(p.medio)} CADA)'
        return message
    if p.tipo == 'SEGUNDA_UNIDADE':
        if p.medio is not None:
            return f'LEVE DUAS UNIDADES\nPOR R$ {moeda(p.medio)} CADA'
        discount = f'{p.desconto.normalize():f}'.replace('.', ',')
        return f'{discount}% DE DESCONTO\nNA 2ª UNIDADE'
    if p.tipo == 'COMBO':
        quantity = {2: 'DUAS', 3: 'TRÊS', 4: 'QUATRO', 5: 'CINCO', 6: 'SEIS'}.get(p.quantidade, str(p.quantidade))
        unit = dinheiro(p.medio) if p.medio is not None else dinheiro(p.combo / p.quantidade)
        # A coluna UNIDADE é preservada como fornecida na planilha.
        if p.medio is not None or unit * p.quantidade == dinheiro(p.combo):
            return f'LEVE {quantity} UNIDADES\nPOR R$ {moeda(unit)} CADA'
        return f'LEVE {quantity} UNIDADES\nPOR R$ {moeda(p.combo)}'
    return 'PREÇO ESPECIAL\nNA UNIDADE'


def renderizar(p: Produto, config: ConfigEtiqueta | None = None, tamanho=None) -> Image.Image:
    config = (config or ConfigEtiqueta()).validar()
    p.validar()
    width, height = tamanho or config.tamanho
    if width < 250 or height < 130:
        raise ErroEtiqueta('Resolução insuficiente para uma etiqueta legível.')
    ppm_x, ppm_y = width / config.largura_mm, height / config.altura_mm
    # O quadro acompanha o papel, com a mesma distância física nas quatro bordas.
    frame_margin = BORDA_MARGEM_MM + config.margem_mm
    inset_x, inset_y = round(frame_margin * ppm_x), round(frame_margin * ppm_y)
    available_w, available_h = width - 2 * inset_x, height - 2 * inset_y
    fit_factor = min(available_w / BASE_W, available_h / BASE_H)
    factor = fit_factor * config.escala_percentual / 100
    art_width, art_height = max(1, round(BASE_W * factor)), max(1, round(BASE_H * factor))
    # Mesma arte para a prévia e para a impressora, com texto medido antes de desenhar.
    supersampling = 2
    scale = art_width * supersampling / BASE_W
    artwork = Image.new('RGB', (art_width * supersampling, round(BASE_H * scale)), 'white')
    draw = ImageDraw.Draw(artwork)
    def rect(box, **kw):
        draw.rectangle(tuple(round(v * scale) for v in box), **kw)
    _texto(draw, p.descricao.upper(), (53, 36, 1247, 124), scale, maximum=66, minimum=34, wrap=True, max_lines=2)
    _texto(draw, p.codigo, (64, 145, 575, 190), scale, maximum=42, minimum=26, align='left')
    rect((100, 210, 572, 411), fill='black')
    if config.mostrar_logo:
        logo = Path(config.logo_path) if config.logo_path else Path(__file__).resolve().parent.parent / 'recursos' / 'farmalider.png'
        if logo.is_file():
            try:
                with Image.open(logo) as original:
                    rgba = original.convert('RGBA')
                    bg = Image.new('RGBA', rgba.size, 'black')
                    bg.alpha_composite(rgba)
                    stamp = bg.convert('RGB')
                stamp = ImageOps.contain(stamp, (round(337 * scale), round(70 * scale)), Image.Resampling.LANCZOS)
                artwork.paste(stamp, (round(336 * scale - stamp.width / 2), round(220 * scale)))
            except Exception as exc:
                raise ErroEtiqueta(f'Não foi possível abrir o logotipo: {exc}') from exc
        else:
            _texto(draw, 'FarmaLÍDER', (152, 220, 522, 291), scale, maximum=42, minimum=28, fill='white', italic=True)
        _texto(draw, 'OFERTA', (122, 304, 550, 394), scale, maximum=94, minimum=70, fill='white')
    else:
        _texto(draw, 'OFERTA', (122, 252, 550, 380), scale, maximum=102, minimum=70, fill='white')
    _texto(draw, mensagem_promocao(p), (59, 447, 603, 588), scale, maximum=46, minimum=32, max_lines=3)
    rect((633, 150, 1228, 597), fill='black')
    top_value = p.unitario
    bottom_value = p.oferta if p.tipo == 'OFERTA' else p.combo
    top_label = 'VALOR ANTERIOR:' if p.tipo == 'OFERTA' and p.oferta != p.unitario else 'VALOR UNITÁRIO:'
    bottom_label = 'VALOR EM OFERTA:' if p.tipo == 'OFERTA' else f'LEVE {p.quantidade} POR APENAS:'
    _texto(draw, top_label, (652, 164, 1209, 207), scale, maximum=41, minimum=30, fill='white')
    _preco(draw, top_value, (669, 220, 1193, 355), scale)
    _texto(draw, bottom_label, (651, 370, 1210, 412), scale, maximum=40, minimum=28, fill='white')
    _preco(draw, bottom_value, (669, 425, 1193, 560), scale)
    footer = f'PROMOÇÃO VÁLIDA ATÉ {p.fim:%d/%m/%Y}'
    _texto(draw, footer, (60, 628, 1240, 665), scale, maximum=35, minimum=26, max_lines=1)
    artwork = artwork.resize((art_width, art_height), Image.Resampling.LANCZOS)
    # Imagem final em preto/branco, sem depender das fontes internas da Zebra.
    artwork = artwork.convert('L').point(lambda x: 255 if x >= 150 else 0, mode='1')
    canvas = Image.new('1', (width, height), 1)
    canvas.paste(artwork, ((width - art_width) // 2, (height - art_height) // 2))
    # A redução da arte altera só o conteúdo, mantendo o quadro no tamanho do papel.
    ImageDraw.Draw(canvas).rectangle(
        (inset_x, inset_y, width - 1 - inset_x, height - 1 - inset_y),
        outline=0, width=max(2, round(10 * fit_factor)))
    artwork = canvas
    dx, dy = round(config.deslocamento_x_mm * ppm_x), round(config.deslocamento_y_mm * ppm_y)
    if dx or dy:
        ink = ImageOps.invert(artwork.convert('L')).getbbox()
        if ink and (ink[0] + dx < 0 or ink[1] + dy < 0 or ink[2] + dx > width or ink[3] + dy > height):
            raise ErroEtiqueta('O deslocamento recorta a borda da etiqueta. Reduza o deslocamento ou aumente a margem extra.')
        canvas = Image.new('1', (width, height), 1)
        canvas.paste(artwork, (dx, dy))
        artwork = canvas
    return artwork


MIDIAS = ('Configurada na impressora', 'Intervalo entre etiquetas (GAP)', 'Marca preta', 'Contínua')


def para_zpl(image: Image.Image, copias=1, midia='Configurada na impressora') -> bytes:
    if not isinstance(copias, int) or not 1 <= copias <= 999:
        raise ErroEtiqueta('Quantidade de etiquetas inválida.')
    width, height = image.size
    row_bytes = (width + 7) // 8
    # Pillow: 0 = preto, 1 = branco. ZPL: 1 = preto, 0 = branco.
    gray = image.convert('L')
    black = gray.point(lambda x: 255 if x < 128 else 0, mode='1')
    padded = Image.new('1', (row_bytes * 8, height), 0)
    padded.paste(black, (0, 0))
    raw = padded.tobytes()
    if midia not in MIDIAS:
        raise ErroEtiqueta('Tipo de mídia desconhecido.')
    media_command = {'Intervalo entre etiquetas (GAP)': '^MNY\n', 'Marca preta': '^MNM\n', 'Contínua': '^MNN\n'}.get(midia, '')
    parts = [f'^XA\n{media_command}^PW{width}\n^LL{height}\n^LH0,0\n^LS0\n^LT0\n^PON\n^PMN\n^FWN\n^LRN\n^MCY\n']
    # ^GF admite no máximo 99.999 bytes por campo. A arte 300 dpi é dividida.
    strip_height = 99999 // row_bytes
    if strip_height < 1:
        raise ErroEtiqueta('Imagem excede a largura suportada pelo ZPL.')
    for y in range(0, height, strip_height):
        lines = min(strip_height, height - y)
        fragment = raw[y * row_bytes:(y + lines) * row_bytes]
        count = len(fragment)
        parts.append(f'^FO0,{y}^GFA,{count},{count},{row_bytes},{fragment.hex().upper()}^FS\n')
    parts.append(f'^PQ{copias},0,1,N\n^XZ\n')
    return ''.join(parts).encode('ascii')
