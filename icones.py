"""Ícones da janela principal, desenhados com Pillow (não dependem de fontes de símbolos nem de arquivos extras).

Cada ícone é desenhado em uma grade de 100 × 100 e reduzido com suavização,
na cor pedida. O ícone do aplicativo também pode ser gravado como .ico.
"""
from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

BASE = Path(__file__).resolve().parent
FONTE = BASE / 'assets' / 'DejaVuSans-Bold.ttf'
SUPER = 4  # desenha 4x maior e reduz: bordas lisas sem depender do sistema


def _camada(tamanho):
    n = max(8, int(tamanho)) * SUPER
    imagem = Image.new('RGBA', (n, n), (0, 0, 0, 0))
    return imagem, ImageDraw.Draw(imagem), n / 100.0


def _finalizar(imagem, tamanho):
    tamanho = max(8, int(tamanho))
    return imagem.resize((tamanho, tamanho), Image.LANCZOS)


def _texto(draw, s, simbolo, cor, y=53):
    try:
        fonte = ImageFont.truetype(str(FONTE), int(60 * s))
    except OSError:
        fonte = ImageFont.load_default()
    draw.text((50 * s, y * s), simbolo, fill=cor, font=fonte, anchor='mm')


def _inicio(d, s, cor):
    pontos = [(50, 12), (92, 50), (80, 50), (80, 88), (58, 88), (58, 62), (42, 62), (42, 88), (20, 88), (20, 50), (8, 50)]
    d.polygon([(x * s, y * s) for x, y in pontos], fill=cor)


def _etiqueta(d, s, cor, furo=True):
    pontos = [(10, 10), (48, 10), (90, 52), (52, 90), (10, 48)]
    d.polygon([(x * s, y * s) for x, y in pontos], fill=cor)
    if furo:
        d.ellipse([(21 * s, 21 * s), (33 * s, 33 * s)], fill=(0, 0, 0, 0))


def _vacina(imagem, s, cor):
    """Seringa na horizontal, girada 45°: êmbolo embaixo à esquerda, agulha em cima à direita."""
    camada = Image.new('RGBA', imagem.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(camada)
    d.rectangle([(4 * s, 36 * s), (10 * s, 64 * s)], fill=cor)                    # apoio do polegar
    d.line([(10 * s, 50 * s), (28 * s, 50 * s)], fill=cor, width=int(7 * s))     # haste
    d.rectangle([(26 * s, 30 * s), (32 * s, 70 * s)], fill=cor)                   # aba
    d.rounded_rectangle([(32 * s, 35 * s), (74 * s, 65 * s)], radius=int(5 * s), outline=cor, width=int(6 * s))
    d.rectangle([(40 * s, 43 * s), (64 * s, 57 * s)], fill=cor)                   # líquido
    d.rectangle([(74 * s, 42 * s), (82 * s, 58 * s)], fill=cor)                   # conector
    d.line([(82 * s, 50 * s), (98 * s, 50 * s)], fill=cor, width=int(5 * s))     # agulha
    girada = camada.rotate(45, resample=Image.BICUBIC)
    imagem.alpha_composite(girada)


def _ajuda(d, s, cor):
    d.ellipse([(10 * s, 10 * s), (90 * s, 90 * s)], outline=cor, width=int(7 * s))
    _texto(d, s, '?', cor, 54)


def _info(d, s, cor):
    d.ellipse([(10 * s, 10 * s), (90 * s, 90 * s)], outline=cor, width=int(7 * s))
    _texto(d, s, 'i', cor, 54)


def _menu(d, s, cor):
    for topo in (24, 46, 68):
        d.rounded_rectangle([(14 * s, topo * s), (86 * s, (topo + 8) * s)], radius=int(4 * s), fill=cor)


def _pasta(d, s, cor):
    pontos = [(8, 22), (38, 22), (46, 32), (92, 32), (92, 80), (8, 80)]
    d.polygon([(x * s, y * s) for x, y in pontos], fill=cor)


def _sair(d, s, cor):
    d.rounded_rectangle([(12 * s, 14 * s), (52 * s, 86 * s)], radius=int(5 * s), outline=cor, width=int(7 * s))
    d.line([(40 * s, 50 * s), (88 * s, 50 * s)], fill=cor, width=int(7 * s))
    d.polygon([(70 * s, 30 * s), (94 * s, 50 * s), (70 * s, 70 * s)], fill=cor)


ICONES = {'inicio': _inicio, 'etiqueta': _etiqueta, 'ajuda': _ajuda, 'info': _info,
          'menu': _menu, 'pasta': _pasta, 'sair': _sair}


def icone(nome, tamanho=24, cor='#ffffff'):
    """Retorna uma imagem RGBA quadrada com o ícone pedido na cor indicada."""
    imagem, d, s = _camada(tamanho)
    if nome == 'vacina':
        _vacina(imagem, s, cor)
    elif nome in ICONES:
        ICONES[nome](d, s, cor)
    else:
        raise ValueError(f'Ícone desconhecido: {nome}')
    return _finalizar(imagem, tamanho)


def bloco(nome, tamanho=56, cor='#235cce', fundo='#e3ecff'):
    """Ícone dentro de um quadrado de cantos arredondados (usado nos cartões da tela inicial)."""
    n = max(16, int(tamanho)) * SUPER
    imagem = Image.new('RGBA', (n, n), (0, 0, 0, 0))
    ImageDraw.Draw(imagem).rounded_rectangle([(0, 0), (n - 1, n - 1)], radius=int(n * 0.24), fill=fundo)
    glifo = icone(nome, int(n * 0.56), cor)
    imagem.alpha_composite(glifo, ((n - glifo.width) // 2, (n - glifo.height) // 2))
    return _finalizar(imagem, tamanho)


def icone_aplicativo(tamanho=64):
    """Ícone do aplicativo: quadrado azul arredondado com a etiqueta em branco."""
    n = max(16, int(tamanho)) * SUPER
    cima, baixo = (0x2f, 0x6f, 0xe8, 255), (0x1b, 0x4b, 0xac, 255)
    degrade = Image.composite(Image.new('RGBA', (n, n), baixo), Image.new('RGBA', (n, n), cima),
                              Image.linear_gradient('L').resize((n, n)))
    mascara = Image.new('L', (n, n), 0)
    ImageDraw.Draw(mascara).rounded_rectangle([(0, 0), (n - 1, n - 1)], radius=int(n * 0.22), fill=255)
    imagem = Image.new('RGBA', (n, n), (0, 0, 0, 0))
    imagem.paste(degrade, (0, 0), mascara)
    glifo = icone('etiqueta', int(n * 0.6), '#ffffff')
    imagem.alpha_composite(glifo, ((n - glifo.width) // 2, (n - glifo.height) // 2))
    return _finalizar(imagem, tamanho)


def logo_branca(caminho, largura):
    """Logotipo para fundo escuro. O arquivo é branco sobre preto opaco: o brilho vira transparência."""
    base = Image.open(caminho).convert('RGB')
    logo = Image.new('RGBA', base.size, (255, 255, 255, 255))
    logo.putalpha(base.convert('L'))
    altura = max(1, round(base.height * int(largura) / base.width))
    return logo.resize((int(largura), altura), Image.LANCZOS)


def gravar_ico(destino):
    """Grava o ícone do aplicativo em vários tamanhos, para atalhos do Windows."""
    base = icone_aplicativo(256)
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    base.save(destino, format='ICO', sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
    return destino


if __name__ == '__main__':
    print(gravar_ico(BASE / 'assets' / 'icone_central.ico'))
