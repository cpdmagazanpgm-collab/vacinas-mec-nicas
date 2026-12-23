"""Tema e componentes interativos da central.

Só a aparência e a navegação moram aqui: a arte, os preços e a impressão das etiquetas
não passam por este módulo.
"""
from __future__ import annotations

import logging
import tkinter as tk
from tkinter import ttk

from PIL import Image, ImageDraw, ImageFilter, ImageTk

from interface_compartilhada import BG, ACCENT, LINE, INK, MUTED, escala_da_tela

SUAVE, VERDE, AMBAR, VERMELHO = '#eaf1ff', '#1f8a55', '#b86e00', '#c0393f'


# --------------------------------------------------------------------- tema
def _foto(root, largura, altura, raio, fundo, borda=None, espessura=1):
    """Retângulo arredondado com bordas suaves, usado como peça esticável do tema."""
    s = 4
    imagem = Image.new('RGBA', (largura * s, altura * s), (0, 0, 0, 0))
    ImageDraw.Draw(imagem).rounded_rectangle(
        [(0, 0), (largura * s - 1, altura * s - 1)], radius=raio * s, fill=fundo,
        outline=borda, width=espessura * s if borda else 0)
    return ImageTk.PhotoImage(imagem.resize((largura, altura), Image.LANCZOS), master=root)


def _foto_botao(root, lado, raio, fundo, borda=None, espessura=1, *, margem, elevado=False, sombra=True):
    """Face de botão com sombra. Elevado: ocupa mais área, sobe e ganha sombra mais funda (lift).

    O tamanho da imagem não muda, então os controles vizinhos não se movem.
    """
    s = 4
    n, m = lado * s, margem * s
    lateral = 0 if elevado else m
    face = (lateral, lateral, n - 1 - lateral, n - 1 - (m * 2 if elevado else m + m // 2))
    imagem = Image.new('RGBA', (n, n), (0, 0, 0, 0))
    if sombra:
        desce, desfoque, opacidade = (m * 3 // 2, m * 2 // 3, 185) if elevado else (m // 3, m // 4, 40)
        ImageDraw.Draw(imagem).rounded_rectangle(
            [(face[0] + s, face[1] + desce), (face[2] - s, face[3] + desce)], radius=raio * s,
            fill=(16, 30, 62, opacidade))
        imagem = imagem.filter(ImageFilter.GaussianBlur(desfoque))
    frente = Image.new('RGBA', (n, n), (0, 0, 0, 0))
    ImageDraw.Draw(frente).rounded_rectangle(
        face, radius=raio * s, fill=fundo, outline=borda, width=espessura * s if borda else 0)
    imagem.alpha_composite(frente)
    return ImageTk.PhotoImage(imagem.resize((lado, lado), Image.LANCZOS), master=root)


def _caixa(root, lado, marcada, borda, fundo):
    s = 4
    n = lado * s
    imagem = Image.new('RGBA', (n + 6 * s, n), (0, 0, 0, 0))
    d = ImageDraw.Draw(imagem)
    d.rounded_rectangle([(0, 0), (n - 1, n - 1)], radius=n // 4, fill=fundo, outline=borda, width=max(s, n // 12))
    if marcada:
        d.line([(n * .23, n * .52), (n * .43, n * .72), (n * .78, n * .30)], fill='white', width=n // 8, joint='curve')
    return ImageTk.PhotoImage(imagem.resize((lado + 6, lado), Image.LANCZOS), master=root)


def fundo_botao(style, botao, cor):
    """Pinta a folga em volta do botão (usada pelo lift) com a cor de quem está atrás dele."""
    atual = str(botao.cget('style')) or 'TButton'
    base = atual.split('.', 1)[1] if atual.startswith('Fundo_') else atual
    nome = f"Fundo_{cor.lstrip('#')}.{base}"
    style.configure(nome, background=cor)
    style.map(nome, background=[('disabled', cor), ('active', cor)])
    if nome != atual:
        botao.configure(style=nome)


def _casar_fundo(style, botao):
    try:
        pai = botao.master
        if isinstance(pai, tk.Canvas):
            return  # quem desenha no canvas informa a cor (ver interface_inicio.Destaque)
        if isinstance(pai, ttk.Widget):
            cor = style.lookup(str(pai.cget('style')) or pai.winfo_class(), 'background')
        else:
            cor = pai.cget('background')
        r, g, b = pai.winfo_rgb(cor or BG)
        fundo_botao(style, botao, f'#{r >> 8:02x}{g >> 8:02x}{b >> 8:02x}')
    except (AttributeError, tk.TclError):
        logging.debug('Fundo do botão não identificado', exc_info=True)


def tema_moderno(root, style):
    """Aplica botões, campos, caixas de marcação e rolagens com cantos arredondados."""
    if getattr(root, '_tema_moderno', None):
        return
    f = escala_da_tela(root)
    lado, raio = int(26 * f), int(7 * f)
    borda = raio + 1
    fotos = root._tema_moderno = []

    def peca(fundo, contorno=None, espessura=1):
        foto = _foto(root, lado, lado, raio, fundo, contorno, espessura)
        fotos.append(foto)
        return foto

    margem = max(3, round(3 * f))

    def face(fundo, contorno=None, espessura=1, **efeito):
        foto = _foto_botao(root, int(34 * f), raio, fundo, contorno, espessura, margem=margem, **efeito)
        fotos.append(foto)
        return foto

    def elemento(nome, normal, estados, canto=borda):
        style.element_create(nome, 'image', normal, *estados, border=canto, padding=0, sticky='nsew')

    botoes = {
        # estilo: (normal, sobre, pressionado, desligado, contorno, texto, texto desligado)
        'TButton': ('#ffffff', '#eef3fc', '#dde7fa', '#f3f5f9', '#cbd5e6', INK, '#9aa3b2'),
        'Primary.TButton': ('#235cce', '#1d4fb4', '#173f91', '#b4c2e2', None, '#ffffff', '#ffffff'),
        'Dark.TButton': ('#18243b', '#2b3f60', '#0f1829', '#bcc2cd', None, '#ffffff', '#ffffff'),
        'Ghost.TButton': ('#ffffff', SUAVE, '#dbe7ff', '#f3f5f9', '#cbd5e6', ACCENT, '#9aa3b2'),
    }
    try:
        for estilo, (normal, sobre, press, off, contorno, texto, texto_off) in botoes.items():
            nome = estilo.replace('.', '_') + '.face'
            elemento(nome, face(normal, contorno), [
                ('disabled', face(off, '#e1e6ef' if contorno else None, sombra=False)),
                ('pressed', face(press, ACCENT if contorno else None)),
                ('active', face(sobre, ACCENT if contorno else None, elevado=True)),
                ('focus', face(normal, ACCENT if contorno else '#9dbcff', 2))], canto=raio + margem * 2)
            style.layout(estilo, [(nome, {'sticky': 'nswe', 'children': [
                ('Button.padding', {'sticky': 'nswe', 'children': [('Button.label', {'sticky': 'nswe'})]})]})])
            style.configure(estilo, background=BG, foreground=texto, anchor='center')
            style.map(estilo, background=[('disabled', BG), ('active', BG)],
                      foreground=[('disabled', texto_off)])

        elemento('Campo.face', peca('#ffffff', '#c6d0e1'),
                 [('disabled', peca('#eef1f6', '#dbe1ec')), ('focus', peca('#ffffff', ACCENT, 2))])
        style.layout('TEntry', [('Campo.face', {'sticky': 'nswe', 'children': [
            ('Entry.padding', {'sticky': 'nswe', 'children': [('Entry.textarea', {'sticky': 'nswe'})]})]})])
        style.configure('TEntry', background=BG, padding=(8, 5))
        style.layout('TCombobox', [('Campo.face', {'sticky': 'nswe', 'children': [
            ('Combobox.padding', {'sticky': 'nswe', 'children': [
                ('Combobox.downarrow', {'side': 'right', 'sticky': 'ns'}),
                ('Combobox.textarea', {'sticky': 'nswe'})]})]})])
        style.layout('TSpinbox', [('Campo.face', {'sticky': 'nswe', 'children': [
          ('Spinbox.padding', {'sticky': 'nswe', 'children': [
            ('null', {'side': 'right', 'sticky': '', 'children': [
                ('Spinbox.uparrow', {'side': 'top', 'sticky': 'e'}),
                ('Spinbox.downarrow', {'side': 'bottom', 'sticky': 'e'})]}),
            ('Spinbox.textarea', {'sticky': 'nswe'})]})]})])
        for nome in ('TCombobox', 'TSpinbox'):
            style.configure(nome, background='#ffffff', arrowcolor=MUTED, borderwidth=0, padding=(8, 5),
                            relief='flat', arrowsize=int(13 * f), bordercolor='#ffffff',
                            lightcolor='#ffffff', darkcolor='#ffffff')
            style.map(nome, fieldbackground=[('readonly', '#ffffff')], background=[('active', '#ffffff')],
                      selectbackground=[('readonly', '#ffffff')], selectforeground=[('readonly', INK)])

        tam = int(17 * f)
        caixas = [_caixa(root, tam, False, '#aab6cc', '#ffffff'), _caixa(root, tam, True, ACCENT, ACCENT),
                  _caixa(root, tam, False, ACCENT, SUAVE)]
        fotos.extend(caixas)
        style.element_create('Marca.indicator', 'image', caixas[0], ('selected', caixas[1]),
                             ('active', caixas[2]), sticky='')
        for estilo in ('TCheckbutton', 'Card.TCheckbutton'):
            style.layout(estilo, [('Checkbutton.padding', {'sticky': 'nswe', 'children': [
                ('Marca.indicator', {'side': 'left', 'sticky': ''}),
                ('Checkbutton.label', {'side': 'left', 'sticky': 'nswe'})]})])

        for sentido, cola in (('Vertical', 'ns'), ('Horizontal', 'ew')):
            estilo = f'{sentido}.TScrollbar'
            style.layout(estilo, [(f'{sentido}.Scrollbar.trough', {'sticky': cola, 'children': [
                (f'{sentido}.Scrollbar.thumb', {'expand': '1', 'sticky': 'nswe'})]})])
            style.configure(estilo, troughcolor='#eef1f7', background='#c3cde0', bordercolor='#eef1f7',
                            lightcolor='#c3cde0', darkcolor='#c3cde0', gripcount=0, arrowsize=int(11 * f))
            style.map(estilo, background=[('pressed', ACCENT), ('active', '#9eadca')])
        root.bind_class('TButton', '<Map>', lambda e: _casar_fundo(style, e.widget), add='+')
    except tk.TclError:
        logging.exception('Tema arredondado indisponível; mantido o tema padrão')

    style.configure('Treeview', rowheight=int(32 * f))
    style.configure('Treeview.Heading', relief='flat', borderwidth=0, background='#e8eef8', foreground='#3a4763')
    style.map('Treeview.Heading', background=[('active', '#d6e2f7')])
    style.layout('Treeview', [('Treeview.treearea', {'sticky': 'nswe'})])
    style.configure('TNotebook', bordercolor=LINE, lightcolor=BG, darkcolor=BG, tabmargins=(0, 0, 0, 0))
    style.configure('TNotebook.Tab', borderwidth=0, padding=(18, 9), bordercolor=LINE,
                    background='#e3e9f4', lightcolor='#e3e9f4', foreground=MUTED)
    style.map('TNotebook.Tab', background=[('selected', '#ffffff'), ('active', '#eef3fc')],
              lightcolor=[('selected', ACCENT)], foreground=[('selected', ACCENT)],
              expand=[('selected', (0, 0, 0, 0))])
    style.configure('TProgressbar', background=ACCENT, troughcolor='#e3e9f4', borderwidth=0,
                    lightcolor=ACCENT, darkcolor=ACCENT, thickness=int(6 * f))


# ---------------------------------------------------------- peças reutilizáveis
class Indicador(tk.Frame):
    """Cartão com um número grande. Com `comando`, funciona como botão de filtro."""
    def __init__(self, master, legenda, cor=ACCENT, comando=None, dica=None):
        super().__init__(master, background='white', highlightthickness=1, highlightbackground=LINE,
                         highlightcolor=ACCENT, cursor='hand2' if comando else '', takefocus=bool(comando))
        self.comando, self.cor, self.ativo, self.sobre = comando, cor, False, False
        self.barra = tk.Frame(self, width=4, background=cor)
        self.barra.pack(side='left', fill='y')
        self.corpo = tk.Frame(self, background='white')
        self.corpo.pack(side='left', fill='both', expand=True, padx=10, pady=5)
        self.numero = tk.Label(self.corpo, text='0', background='white', foreground=cor,
                               font=('Segoe UI', 17, 'bold'), anchor='w')
        self.numero.pack(fill='x')
        self.legenda = tk.Label(self.corpo, text=legenda, background='white', foreground=MUTED,
                                font=('Segoe UI', 8), anchor='w')
        self.legenda.pack(fill='x')
        if comando:
            for peca in (self, self.barra, self.corpo, self.numero, self.legenda):
                peca.bind('<Button-1>', lambda _: self.comando())
                peca.bind('<Enter>', lambda _: self._passou(True), add='+')
                peca.bind('<Leave>', lambda _: self._passou(False), add='+')
            self.bind('<Return>', lambda _: self.comando())
            self.bind('<space>', lambda _: self.comando())

    def _passou(self, valor):
        self.sobre = valor
        self._pintar()

    def _pintar(self):
        fundo = SUAVE if self.ativo else '#f6f9ff' if self.sobre else 'white'
        for peca in (self, self.corpo, self.numero, self.legenda):
            peca.configure(background=fundo)
        self.configure(highlightbackground=self.cor if self.ativo or self.sobre else LINE)

    def definir(self, numero, ativo=False):
        self.numero.configure(text=str(numero))
        self.ativo = ativo
        self._pintar()


class Painel(tk.Frame):
    """Fileira de indicadores que se redistribui conforme a largura."""
    def __init__(self, master, minimo=140, fundo=BG):
        super().__init__(master, background=fundo)
        self.minimo, self.itens, self.colunas = minimo, [], 0
        self.bind('<Configure>', lambda e: self.organizar(e.width))

    def adicionar(self, *args, **kwargs):
        item = Indicador(self, *args, **kwargs)
        self.itens.append(item)
        self.colunas = 0
        self.organizar(self.winfo_width())
        return item

    def organizar(self, largura):
        minimo = int(self.minimo * escala_da_tela(self))
        cabem = len(self.itens) if largura <= 1 else max(1, min(len(self.itens), largura // minimo))
        if cabem == self.colunas:
            return
        for n in range(max(self.colunas, len(self.itens))):
            self.columnconfigure(n, weight=0, uniform='')
        self.colunas = cabem
        for n in range(cabem):
            self.columnconfigure(n, weight=1, uniform='ind')
        for n, item in enumerate(self.itens):
            item.grid(row=n // cabem, column=n % cabem, sticky='nsew', padx=(0, 8), pady=(0, 6))


class Filtros(tk.Frame):
    """Botões em formato de pílula; um fica selecionado. Quebra de linha automática."""
    def __init__(self, master, opcoes, comando, fundo='white'):
        super().__init__(master, background=fundo, height=30)
        self.comando, self.valor, self.botoes = comando, opcoes[0][0], {}
        for chave, texto in opcoes:
            botao = tk.Label(self, text=texto, padx=11, pady=4, cursor='hand2', takefocus=True,
                             font=('Segoe UI', 9), highlightthickness=1)
            botao.bind('<Button-1>', lambda _, k=chave: self.escolher(k))
            botao.bind('<Return>', lambda _, k=chave: self.escolher(k))
            botao.bind('<space>', lambda _, k=chave: self.escolher(k))
            self.botoes[chave] = botao
        self._pintar()
        self.bind('<Configure>', self._organizar)

    def _organizar(self, evento=None):
        largura = max(1, self.winfo_width())
        x = y = linha = 0
        for botao in self.botoes.values():
            w, h = botao.winfo_reqwidth(), botao.winfo_reqheight()
            if x and x + w > largura:
                x, y, linha = 0, y + linha + 5, 0
            botao.place(x=x, y=y)
            x, linha = x + w + 6, max(linha, h)
        if int(self.cget('height')) != y + linha:
            self.configure(height=y + linha)

    def _pintar(self):
        for chave, botao in self.botoes.items():
            ativo = chave == self.valor
            botao.configure(background=ACCENT if ativo else '#f1f4fa', foreground='white' if ativo else MUTED,
                            highlightbackground=ACCENT if ativo else '#dde4f0', highlightcolor=INK)

    def marcar(self, chave):
        self.valor = chave
        self._pintar()

    def escolher(self, chave):
        self.marcar(chave)
        self.comando(chave)


def aviso(janela, texto, tipo='ok', duracao=3200):
    """Notificação que aparece no canto inferior direito e some sozinha (ou ao clicar)."""
    janela = janela.winfo_toplevel()
    anterior = getattr(janela, '_aviso', None)
    if anterior is not None and anterior.winfo_exists():
        anterior.destroy()
    cor = {'ok': VERDE, 'info': ACCENT, 'alerta': AMBAR}.get(tipo, ACCENT)
    caixa = janela._aviso = tk.Frame(janela, background=INK, cursor='hand2')
    tk.Frame(caixa, width=5, background=cor).pack(side='left', fill='y')
    rotulo = tk.Label(caixa, text=texto, background=INK, foreground='white', padx=16, pady=11,
                      font=('Segoe UI', 10), justify='left', wraplength=380)
    rotulo.pack(side='left')
    for peca in (caixa, rotulo):
        peca.bind('<Button-1>', lambda _: caixa.destroy())

    def subir(passo=0):
        if caixa.winfo_exists():
            caixa.place(relx=1.0, rely=1.0, anchor='se', x=-22, y=-40 + (6 - passo) * 7)
            if passo < 6:
                caixa.after(18, lambda: subir(passo + 1))
    subir()
    caixa.lift()
    caixa.after(duracao, lambda: caixa.winfo_exists() and caixa.destroy())
    return caixa


class Visualizador(tk.Toplevel):
    """Amplia a prévia: rolagem do mouse aproxima, arrastar move, 0 reajusta."""
    def __init__(self, master, imagem, titulo='Prévia ampliada'):
        super().__init__(master)
        self.title(titulo)
        self.configure(background='#202b40')
        self.transient(master.winfo_toplevel())
        self.original = imagem.convert('RGB')
        self.zoom, self.ajustado, self.foto, self.pos = 1.0, True, None, [0, 0]
        largura = min(1100, self.winfo_screenwidth() - 80)
        altura = min(720, self.winfo_screenheight() - 120)
        self.geometry(f'{largura}x{altura}+{(self.winfo_screenwidth() - largura) // 2}+30')
        barra = tk.Frame(self, background='#14233c')
        barra.pack(fill='x')
        for texto, comando in (('−', lambda: self.ampliar(1 / 1.25)), ('+', lambda: self.ampliar(1.25)),
                               ('Ajustar (0)', self.ajustar), ('100%', self.tamanho_real)):
            ttk.Button(barra, text=texto, command=comando).pack(side='left', padx=(8, 0), pady=7)
        self.info = tk.Label(barra, background='#14233c', foreground='#c6d3ee', font=('Segoe UI', 9))
        self.info.pack(side='right', padx=12)
        self.tela = tk.Canvas(self, background='#202b40', highlightthickness=0, cursor='fleur')
        self.tela.pack(fill='both', expand=True)
        self.tela.bind('<Configure>', lambda _: self.ajustar() if self.ajustado else self.desenhar())
        self.tela.bind('<ButtonPress-1>', lambda e: setattr(self, 'arrasto', (e.x, e.y)))
        self.tela.bind('<B1-Motion>', self._arrastar)
        for nome in ('<MouseWheel>', '<Button-4>', '<Button-5>'):
            self.tela.bind(nome, self._roda)
        self.bind('<Escape>', lambda _: self.destroy())
        self.bind('<Key-0>', lambda _: self.ajustar())
        for tecla in ('<plus>', '<equal>', '<KP_Add>'):
            self.bind(tecla, lambda _: self.ampliar(1.25))
        for tecla in ('<minus>', '<KP_Subtract>'):
            self.bind(tecla, lambda _: self.ampliar(1 / 1.25))
        self.focus_set()

    def ajustar(self):
        w, h = max(50, self.tela.winfo_width() - 40), max(50, self.tela.winfo_height() - 40)
        self.zoom = min(w / self.original.width, h / self.original.height)
        self.ajustado, self.pos = True, [0, 0]
        self.desenhar()

    def tamanho_real(self):
        self.zoom, self.ajustado, self.pos = 1.0, False, [0, 0]
        self.desenhar()

    def ampliar(self, fator):
        self.zoom = min(6.0, max(0.1, self.zoom * fator))
        self.ajustado = False
        self.desenhar()

    def _roda(self, evento):
        para_cima = getattr(evento, 'num', None) == 4 or getattr(evento, 'delta', 0) > 0
        self.ampliar(1.15 if para_cima else 1 / 1.15)
        return 'break'

    def _arrastar(self, evento):
        dx, dy = evento.x - self.arrasto[0], evento.y - self.arrasto[1]
        self.arrasto = (evento.x, evento.y)
        self.pos[0] += dx
        self.pos[1] += dy
        self.tela.move('arte', dx, dy)

    def desenhar(self):
        tamanho = (max(1, round(self.original.width * self.zoom)), max(1, round(self.original.height * self.zoom)))
        modo = Image.LANCZOS if self.zoom < 1.5 else Image.NEAREST
        self.foto = ImageTk.PhotoImage(self.original.resize(tamanho, modo), master=self)
        self.tela.delete('all')
        self.tela.create_image(self.tela.winfo_width() / 2 + self.pos[0], self.tela.winfo_height() / 2 + self.pos[1],
                               image=self.foto, tags='arte')
        self.info.configure(text=f'{self.zoom:.0%}  ·  rolagem: zoom  ·  arraste: mover  ·  Esc: fechar')


class Paleta(tk.Toplevel):
    """Busca de ações (Ctrl+K): digite, use as setas e tecle Enter."""
    def __init__(self, master, itens):
        super().__init__(master)
        self.withdraw()
        self.title('Buscar ações e produtos')
        self.transient(master)
        self.configure(background='white')
        self.itens, self.visiveis = itens, []
        f = escala_da_tela(master)
        self.texto = tk.StringVar()
        self.campo = ttk.Entry(self, textvariable=self.texto, font=('Segoe UI', 13))
        self.campo.pack(fill='x', padx=12, pady=12)
        self.lista = tk.Listbox(self, activestyle='none', borderwidth=0, highlightthickness=0, font=('Segoe UI', 11),
                                selectbackground=SUAVE, selectforeground=ACCENT, foreground=INK, height=12)
        self.lista.pack(fill='both', expand=True, padx=12)
        tk.Label(self, text='↑ ↓ escolher   ·   Enter executar   ·   Esc fechar', background='white', foreground=MUTED,
                 font=('Segoe UI', 8)).pack(pady=8)
        largura, altura = int(580 * f), int(430 * f)
        x = master.winfo_rootx() + max(0, (master.winfo_width() - largura) // 2)
        y = master.winfo_rooty() + int(80 * f)
        self.geometry(f'{largura}x{altura}+{x}+{y}')
        self.texto.trace_add('write', lambda *_: self.filtrar())
        self.campo.bind('<Down>', lambda _: self.mover(1))
        self.campo.bind('<Up>', lambda _: self.mover(-1))
        self.campo.bind('<Return>', lambda _: self.executar())
        self.lista.bind('<ButtonRelease-1>', lambda _: self.executar())
        self.bind('<Escape>', lambda _: self.destroy())
        self.filtrar()
        self.deiconify()
        self.campo.focus_force()

    def filtrar(self):
        from unicodedata import normalize

        def simples(texto):
            return normalize('NFKD', texto).encode('ascii', 'ignore').decode().lower()
        termos = simples(self.texto.get()).split()
        self.visiveis = [item for item in self.itens if all(t in simples(item[0]) for t in termos)][:60]
        self.lista.delete(0, 'end')
        for nome, _ in self.visiveis:
            self.lista.insert('end', '  ' + nome)
        if not self.visiveis:
            self.lista.insert('end', '  Nada encontrado')
        self.lista.selection_set(0)

    def mover(self, delta):
        atual = self.lista.curselection()
        i = max(0, min(self.lista.size() - 1, (atual[0] if atual else 0) + delta))
        self.lista.selection_clear(0, 'end')
        self.lista.selection_set(i)
        self.lista.see(i)
        return 'break'

    def executar(self):
        atual = self.lista.curselection()
        if not atual or atual[0] >= len(self.visiveis):
            return
        acao = self.visiveis[atual[0]][1]
        dono = self.master
        self.destroy()
        dono.after(30, acao)


# ---------------------------------------------------------------- tabelas
def chave_ordem(texto):
    """Ordena números, preços, datas (DD/MM/AAAA e MM/AA) e textos, deixando vazios no fim."""
    t = str(texto).strip()
    if t in ('', '—'):
        return (2, '')
    partes = t.split('/')
    if all(p.isdigit() for p in partes) and len(partes) in (2, 3):
        return (0, tuple(int(p) for p in reversed(partes)))
    try:
        return (0, (float(t.replace('.', '').replace(',', '.') if ',' in t else t),))
    except ValueError:
        return (1, t.casefold())


class Ordenacao:
    """Clique no cabeçalho para ordenar a exibição. A ordem de impressão não muda."""
    def __init__(self, tree, atualizar):
        self.tree, self.atualizar, self.coluna, self.inverso = tree, atualizar, None, False
        self.titulos = {c: tree.heading(c, 'text') for c in tree['columns']}
        for coluna in tree['columns']:
            tree.heading(coluna, command=lambda c=coluna: self.alternar(c))

    def alternar(self, coluna):
        if coluna != self.coluna:
            self.coluna, self.inverso = coluna, False
        elif not self.inverso:
            self.inverso = True
        else:
            self.coluna, self.inverso = None, False
        for c, titulo in self.titulos.items():
            seta = (' ▼' if self.inverso else ' ▲') if c == self.coluna else ''
            self.tree.heading(c, text=titulo + seta)
        self.atualizar()

    def aplicar(self):
        """Reposiciona as linhas já inseridas e alterna o fundo para facilitar a leitura."""
        ids = list(self.tree.get_children())
        if self.coluna:
            ids.sort(key=lambda i: chave_ordem(self.tree.set(i, self.coluna)), reverse=self.inverso)
            for posicao, iid in enumerate(ids):
                self.tree.move(iid, '', posicao)
        self.tree.tag_configure('zebra', background='#f7f9fd')
        for posicao, iid in enumerate(ids):
            tags = [t for t in self.tree.item(iid, 'tags') if t != 'zebra']
            if posicao % 2 and 'expired' not in tags:
                tags.append('zebra')
            self.tree.item(iid, tags=tags)


def menu_contexto(tree, comandos):
    """Menu do botão direito sobre uma linha da tabela."""
    menu = tk.Menu(tree, tearoff=False)
    for texto, comando in comandos:
        if texto is None:
            menu.add_separator()
        else:
            menu.add_command(label=texto, command=comando)

    def abrir(evento):
        linha = tree.identify_row(evento.y)
        if linha:
            tree.selection_set(linha)
            tree.focus(linha)
            # Deixa a seleção ser processada antes de abrir o menu.
            tree.after(10, lambda: menu.tk_popup(evento.x_root, evento.y_root))
    tree.bind('<Button-3>', abrir)
    return menu
