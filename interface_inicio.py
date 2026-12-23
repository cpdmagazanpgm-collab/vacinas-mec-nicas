"""Painel da tela inicial: destaque com relógio, resumo, arquivos recentes e guia."""
from __future__ import annotations

import json
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import ttk

from PIL import Image, ImageDraw, ImageTk

from interface_compartilhada import BG, ACCENT, LINE, INK, MUTED
from interface_extras import Painel, Filtros, SUAVE, VERDE, AMBAR, fundo_botao

DIAS = ('segunda-feira', 'terça-feira', 'quarta-feira', 'quinta-feira', 'sexta-feira', 'sábado', 'domingo')
MESES = ('janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro',
         'outubro', 'novembro', 'dezembro')

GUIA = {
    'vacinas': (
        ('Abra a planilha', 'XLSX, XLS, ODS ou CSV. Confira a associação das colunas antes de importar.'),
        ('Revise cada vacina', 'Edite lote, validade e fabricante. Use os filtros para achar o que falta.'),
        ('Confira a prévia', 'Clique na prévia para ampliar. Ajuste orientação e tamanho da fonte.'),
        ('Teste e imprima', 'Faça o teste de alinhamento (1 par) antes de imprimir o lote marcado.')),
    'encanta': (
        ('Importe as ofertas', 'Planilha .xlsx, .xlsm ou CSV. Combos e leve/pague são reconhecidos.'),
        ('Marque os produtos', 'Filtre por tipo, ordene pelas colunas e marque só o que vai para a gôndola.'),
        ('Gere as etiquetas', 'Escolha o tamanho e o modelo, gere e confira a prévia de cada uma.'),
        ('Teste e imprima', 'Use “Testar 1 etiqueta” e depois imprima o lote.')),
}
CHECAGEM = ('Impressora Zebra ligada e sem alertas no painel', 'Bobina certa para a área escolhida',
            'Preços, lotes e validades conferidos', 'Teste de uma etiqueta aprovado')
ATALHOS = (('Ctrl+K', 'Buscar ações'), ('Ctrl+F', 'Buscar produto'), ('Ctrl+0', 'Início'), ('Ctrl+1', 'Vacinas'),
           ('Ctrl+2', 'Encanta Cliente'), ('Ctrl+B', 'Menu lateral'), ('F11', 'Tela cheia'), ('Ctrl+Q', 'Sair'))


def data_por_extenso(agora):
    return f'{DIAS[agora.weekday()].capitalize()}, {agora.day} de {MESES[agora.month - 1]} de {agora.year}'


def resumo_vacinas(app, pasta):
    """(linhas, marcadas, unidades) da sessão aberta ou do último preenchimento salvo."""
    controlador = app.controllers.get('vacinas')
    if controlador is not None and hasattr(controlador, 'records'):
        dados = [(r.incluir, r.quantidade, r.nome) for r in controlador.records]
    else:
        try:
            conteudo = json.loads((Path(pasta) / 'ultima_sessao.json').read_text(encoding='utf-8'))
            dados = [(r.get('incluir'), int(r.get('quantidade') or 0), r.get('nome')) for r in conteudo['records']]
        except (OSError, ValueError, KeyError, TypeError, AttributeError):
            return None
    ativas = [q for incluir, q, nome in dados if incluir and q > 0 and nome]
    return len(dados), len(ativas), sum(ativas)


class Destaque(tk.Canvas):
    """Faixa azul com saudação, data, relógio e acesso à busca de ações."""
    def __init__(self, master, saudacao, ao_buscar, f):
        super().__init__(master, height=int(150 * f), width=1, background=BG, highlightthickness=0)
        self.f, self.saudacao, self.foto, self.tamanho = f, saudacao, None, None
        self.botao = ttk.Button(self, text='Buscar ações  (Ctrl+K)', style='Ghost.TButton', command=ao_buscar)
        self.bind('<Configure>', lambda _: self.desenhar())
        self.pulsar()

    def pulsar(self):
        self.atualizar()
        self.after(5000, self.pulsar)

    def atualizar(self):
        if self.find_withtag('hora'):
            agora = datetime.now()
            self.itemconfigure('hora', text=agora.strftime('%H:%M'))
            self.itemconfigure('data', text=data_por_extenso(agora))
            self.itemconfigure('ola', text=f'{self.saudacao()}!')

    def desenhar(self):
        w, h, f = self.winfo_width(), int(self.cget('height')), self.f
        if w <= 1:
            return
        if self.tamanho != (w, h):
            self.tamanho = (w, h)
            cima = Image.new('RGB', (w, h), '#2f6fe8')
            baixo = Image.new('RGB', (w, h), '#14233c')
            mascara = Image.linear_gradient('L').rotate(90).resize((w, h))
            fundo = Image.composite(cima, baixo, mascara)
            d = ImageDraw.Draw(fundo, 'RGBA')
            for cx, cy, r, alfa in ((w * .72, -20, 130, 22), (w * .9, h, 100, 18), (w * .58, h + 30, 80, 14)):
                d.ellipse([(cx - r * f, cy - r * f), (cx + r * f, cy + r * f)], fill=(255, 255, 255, alfa))
            redondo = Image.new('L', (w, h), 0)
            ImageDraw.Draw(redondo).rounded_rectangle([(0, 0), (w - 1, h - 1)], radius=int(16 * f), fill=255)
            saida = Image.new('RGB', (w, h), BG)
            saida.paste(fundo, (0, 0), redondo)
            self.foto = ImageTk.PhotoImage(saida, master=self)
            self.cor_fundo = saida
        self.delete('all')
        self.create_image(0, 0, image=self.foto, anchor='nw')
        x = int(28 * f)
        self.create_text(x, 24 * f, anchor='nw', tags='data', fill='#c5d6ff', font=('Segoe UI', 10))
        self.create_text(x, 45 * f, anchor='nw', tags='ola', fill='white', font=('Segoe UI', 24, 'bold'))
        self.create_text(x, 96 * f, anchor='nw', fill='#dbe6ff', font=('Segoe UI', 11),
                         text='O que você vai imprimir hoje?', width=max(120, w - 2 * x))
        if w > 620 * f:
            self.create_text(w - x, 40 * f, anchor='e', tags='hora', fill='white', font=('Segoe UI', 30, 'bold'))
            self.create_window(w - x, h - 36 * f, window=self.botao, anchor='e')
            # O botão fica sobre o degradê: a folga dele usa a cor da faixa naquele ponto.
            meio = max(0, w - x - self.botao.winfo_reqwidth() // 2)
            r, g, b = self.cor_fundo.getpixel((min(w - 1, meio), min(h - 1, int(h - 36 * f))))
            fundo_botao(ttk.Style(self), self.botao, f'#{r:02x}{g:02x}{b:02x}')
        else:
            self.create_text(-200, -200, tags='hora')
        self.atualizar()


def _cartao(pai, titulo):
    quadro = tk.Frame(pai, background='white', highlightthickness=1, highlightbackground=LINE)
    tk.Label(quadro, text=titulo, background='white', foreground=INK, font=('Segoe UI', 12, 'bold'),
             anchor='w').pack(fill='x', padx=18, pady=(14, 8))
    corpo = tk.Frame(quadro, background='white')
    corpo.pack(fill='both', expand=True, padx=18, pady=(0, 16))
    return quadro, corpo


class Guia(tk.Frame):
    """Passo a passo clicável de cada área."""
    def __init__(self, master):
        super().__init__(master, background=BG)
        quadro, corpo = _cartao(self, 'Passo a passo')
        quadro.pack(fill='both', expand=True)
        self.area, self.passo = 'vacinas', 0
        Filtros(corpo, (('vacinas', 'Vacinas'), ('encanta', 'Encanta Cliente')), self.trocar).pack(fill='x')
        self.linhas = []
        for i in range(4):
            linha = tk.Frame(corpo, background='white', cursor='hand2')
            linha.pack(fill='x', pady=(8, 0))
            numero = tk.Label(linha, text=str(i + 1), width=3, font=('Segoe UI', 10, 'bold'), pady=3)
            numero.pack(side='left', anchor='n')
            textos = tk.Frame(linha, background='white')
            textos.pack(side='left', fill='x', expand=True, padx=(10, 0))
            titulo = tk.Label(textos, background='white', font=('Segoe UI', 10, 'bold'), anchor='w')
            titulo.pack(fill='x')
            detalhe = tk.Label(textos, background='white', foreground=MUTED, font=('Segoe UI', 9), anchor='w',
                               justify='left')
            detalhe.configure(wraplength=220)
            for peca in (linha, numero, textos, titulo):
                peca.bind('<Button-1>', lambda _, n=i: self.abrir(n))
            self.linhas.append((numero, titulo, detalhe))
        self.pintar()

    def ajustar(self, largura):
        for _, _, detalhe in self.linhas:
            detalhe.configure(wraplength=max(140, largura - 100))

    def trocar(self, area):
        self.area, self.passo = area, 0
        self.pintar()

    def abrir(self, passo):
        self.passo = passo
        self.pintar()

    def pintar(self):
        for i, (numero, titulo, detalhe) in enumerate(self.linhas):
            nome, texto = GUIA[self.area][i]
            ativo = i == self.passo
            numero.configure(background=ACCENT if ativo else SUAVE, foreground='white' if ativo else ACCENT)
            titulo.configure(text=nome, foreground=ACCENT if ativo else INK)
            detalhe.configure(text=texto)
            if ativo:
                detalhe.pack(fill='x')
            else:
                detalhe.pack_forget()


class Checagem(tk.Frame):
    """Lista de conferência antes de imprimir, com barra de progresso (vale para a sessão)."""
    def __init__(self, master):
        super().__init__(master, background=BG)
        quadro, corpo = _cartao(self, 'Antes de imprimir')
        quadro.pack(fill='both', expand=True)
        self.valores = [tk.BooleanVar(master=self) for _ in CHECAGEM]
        for texto, valor in zip(CHECAGEM, self.valores):
            ttk.Checkbutton(corpo, text=texto, variable=valor, style='Card.TCheckbutton',
                            command=self.atualizar).pack(anchor='w', pady=2)
        self.barra = ttk.Progressbar(corpo, maximum=len(CHECAGEM))
        self.barra.pack(fill='x', pady=(10, 4))
        rodape = tk.Frame(corpo, background='white')
        rodape.pack(fill='x')
        self.rotulo = tk.Label(rodape, background='white', font=('Segoe UI', 9, 'bold'))
        self.rotulo.pack(side='left')
        ttk.Button(rodape, text='Limpar', command=self.limpar).pack(side='right')
        self.atualizar()

    def atualizar(self):
        feitos = sum(v.get() for v in self.valores)
        self.barra.configure(value=feitos)
        pronto = feitos == len(self.valores)
        self.rotulo.configure(text='Tudo conferido ✓' if pronto else f'{feitos} de {len(self.valores)} itens',
                              foreground=VERDE if pronto else MUTED)

    def limpar(self):
        for valor in self.valores:
            valor.set(False)
        self.atualizar()


class Recentes(tk.Frame):
    """Planilhas usadas recentemente; um clique reabre na área certa."""
    def __init__(self, master, abrir):
        super().__init__(master, background=BG)
        quadro, self.corpo = _cartao(self, 'Planilhas recentes')
        quadro.pack(fill='both', expand=True)
        self.abrir, self.chave = abrir, None

    def mostrar(self, recentes):
        chave = tuple((r['area'], r['caminho']) for r in recentes)
        if chave == self.chave:
            return
        self.chave = chave
        for filho in self.corpo.winfo_children():
            filho.destroy()
        if not recentes:
            tk.Label(self.corpo, text='As planilhas que você abrir aparecem aqui para reabrir com um clique.',
                     background='white', foreground=MUTED, font=('Segoe UI', 9), justify='left',
                     wraplength=280).pack(anchor='w')
            return
        for item in recentes:
            caminho = Path(item['caminho'])
            area = 'Vacinas' if item['area'] == 'vacinas' else 'Encanta Cliente'
            nome = caminho.name if len(caminho.name) <= 38 else caminho.name[:35] + '…'
            linha = tk.Label(self.corpo, text=f'{nome}\n{area}', background='white', foreground=INK, justify='left',
                             anchor='w', font=('Segoe UI', 9), padx=8, pady=4, cursor='hand2', takefocus=True)
            linha.pack(fill='x', pady=1)
            linha.bind('<Enter>', lambda _, w=linha: w.configure(background=SUAVE, foreground=ACCENT))
            linha.bind('<Leave>', lambda _, w=linha: w.configure(background='white', foreground=INK))
            linha.bind('<Button-1>', lambda _, i=item: self.abrir(i))
            linha.bind('<Return>', lambda _, i=item: self.abrir(i))


def painel_resumo(pai, ir_para):
    painel = Painel(pai, minimo=170)
    cartoes = (
        painel.adicionar('linhas na planilha de vacinas', ACCENT, lambda: ir_para('vacinas')),
        painel.adicionar('unidades marcadas (vacinas)', VERDE, lambda: ir_para('vacinas')),
        painel.adicionar('produtos no Encanta Cliente', ACCENT, lambda: ir_para('encanta')),
        painel.adicionar('etiquetas prontas para imprimir', AMBAR, lambda: ir_para('encanta')))
    return painel, cartoes
