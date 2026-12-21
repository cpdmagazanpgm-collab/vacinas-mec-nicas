"""Componentes da janela única. A arte e os dados das etiquetas não passam por aqui."""
from __future__ import annotations

import tkinter as tk
from tkinter import ttk

BG = '#edf1f7'


def aplicar_tema(root):
    style = ttk.Style(root)
    style.theme_use('clam')
    style.configure('.', font=('Segoe UI', 10), background=BG, foreground='#18243b')
    style.configure('TFrame', background=BG)
    style.configure('TLabel', background=BG, foreground='#18243b')
    style.configure('Card.TFrame', background='white')
    style.configure('Card.TLabel', background='white')
    style.configure('Muted.TLabel', foreground='#536078')
    style.configure('CardMuted.TLabel', background='white', foreground='#536078')
    style.configure('Title.TLabel', font=('Segoe UI', 18, 'bold'))
    style.configure('Heading.TLabel', font=('Segoe UI', 11, 'bold'), background='white')
    style.configure('TButton', padding=(10, 6), background='#e2e8f2', borderwidth=0)
    style.map('TButton', background=[('active', '#d0dcec')])
    style.configure('Primary.TButton', foreground='white', background='#235cce', padding=(12, 7), font=('Segoe UI', 10, 'bold'))
    style.map('Primary.TButton', background=[('active', '#1b4bac'), ('disabled', '#aab5c7')])
    style.configure('Dark.TButton', foreground='white', background='#18243b', padding=(12, 7), font=('Segoe UI', 10, 'bold'))
    style.map('Dark.TButton', background=[('active', '#2b3f60'), ('disabled', '#aab5c7')])
    style.configure('TEntry', padding=4, fieldbackground='white')
    style.configure('TCombobox', padding=4, fieldbackground='white')
    style.configure('Treeview', rowheight=31, background='white', fieldbackground='white', borderwidth=0)
    style.configure('Treeview.Heading', background='#e5ebf5', padding=7, font=('Segoe UI', 9, 'bold'))
    style.map('Treeview', background=[('selected', '#d6e6ff')], foreground=[('selected', '#163f83')])
    style.configure('TLabelframe', background=BG)
    style.configure('TLabelframe.Label', font=('Segoe UI', 10, 'bold'))
    style.configure('Card.TLabelframe', background='white', borderwidth=1, relief='solid')
    style.configure('Card.TLabelframe.Label', background='white', font=('Segoe UI', 10, 'bold'))
    style.configure('TCheckbutton', padding=3)
    style.configure('Card.TCheckbutton', background='white', padding=3)
    style.configure('TNotebook', borderwidth=0)
    style.configure('TNotebook.Tab', padding=(15, 8))
    style.map('TNotebook.Tab', background=[('selected', 'white'), ('active', '#e2e8f2')], foreground=[('selected', '#235cce')])
    style.configure('Ghost.TButton', background='white', foreground='#235cce', padding=(12, 6), borderwidth=1,
                    bordercolor='#d9e0ec', font=('Segoe UI', 9, 'bold'))
    style.map('Ghost.TButton', background=[('active', '#eaf1ff')], bordercolor=[('active', '#235cce')])
    style.configure('Central.TNotebook', background=BG, borderwidth=0)
    style.configure('Central.TNotebook.Tab', padding=(23, 10), font=('Segoe UI', 11, 'bold'))
    style.map('Central.TNotebook.Tab', background=[('selected', '#235cce'), ('active', '#d6e6ff')],
              foreground=[('selected', 'white'), ('active', '#18243b')],
              padding=[('selected', (23, 10)), ('!selected', (23, 10))],
              font=[('selected', ('Segoe UI', 11, 'bold')), ('!selected', ('Segoe UI', 11, 'bold'))])
    style.layout('Orientation.TRadiobutton', [('Button.border', {'sticky': 'nswe', 'children': [
        ('Button.padding', {'sticky': 'nswe', 'children': [('Button.label', {'sticky': 'nswe'})]})]})])
    style.configure('Orientation.TRadiobutton', padding=(13, 8), borderwidth=0,
                    background=BG, foreground='#536078', font=('Segoe UI', 10, 'bold'))
    style.map('Orientation.TRadiobutton', background=[('selected', '#235cce'), ('active', '#dce7fa')],
              foreground=[('selected', 'white'), ('active', '#1b4bac')])
    return style


class WrapLayout:
    """Reorganiza controles existentes em linhas, preservando seus comandos e variáveis."""
    def __init__(self, frame, padding=5, gap=6):
        self.frame, self.padding, self.gap = frame, padding, gap
        self.items = list(frame.winfo_children())
        self.key, self.scheduled = None, None
        frame.configure(padding=0)
        for widget in self.items:
            widget.pack_forget()
            widget.grid_forget()
            widget.bind('<Configure>', self.schedule, add='+')
        frame.bind('<Configure>', self.schedule, add='+')
        self.schedule()

    def schedule(self, _=None):
        if self.scheduled is None and self.frame.winfo_exists():
            self.scheduled = self.frame.after_idle(self.arrange)

    def arrange(self):
        self.scheduled = None
        if not self.frame.winfo_exists():
            return
        p, gap = self.padding, self.gap
        available = max(1, self.frame.winfo_width() - 2 * p)
        x, y, row_h, positions = p, p, 0, []
        for widget in self.items:
            width, height = min(available, widget.winfo_reqwidth()), widget.winfo_reqheight()
            if x > p and x + width > available + p:
                x, y, row_h = p, y + row_h + gap, 0
            positions.append((x, y, width, height))
            x += width + gap
            row_h = max(row_h, height)
        key = tuple(positions)
        if key != self.key:
            self.key = key
            for widget, (x, y, width, height) in zip(self.items, positions):
                widget.place(x=x, y=y, width=width, height=height)
            self.frame.configure(height=y + row_h + p)


class ScrollArea(ttk.Frame):
    """Mantém os controles do Encanta Cliente acessíveis em telas pequenas."""
    def __init__(self, parent):
        super().__init__(parent)
        self.canvas = tk.Canvas(self, background=BG, highlightthickness=0, width=1, height=1)
        self.scrollbar = ttk.Scrollbar(self, orient='vertical', command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side='left', fill='both', expand=True)
        self.scrollbar.pack(side='right', fill='y')
        self.inner = tk.Frame(self.canvas, background=BG)
        self.item = self.canvas.create_window((0, 0), window=self.inner, anchor='nw')
        self.inner.bind('<Configure>', self.changed)
        self.canvas.bind('<Configure>', self.resize)
        for name in ('<MouseWheel>', '<Button-4>', '<Button-5>'):
            self.bind_all(name, self.wheel, add='+')

    def changed(self, _=None):
        self.canvas.configure(scrollregion=self.canvas.bbox('all'))

    def resize(self, event):
        self.canvas.itemconfigure(self.item, width=max(1, event.width))

    def wheel(self, event):
        widget = event.widget
        if isinstance(widget, (ttk.Treeview, ttk.Combobox, ttk.Spinbox)):
            return
        while widget is not None:
            if widget is self:
                direction = -1 if getattr(event, 'num', None) == 4 else 1 if getattr(event, 'num', None) == 5 else (-1 if event.delta > 0 else 1)
                self.canvas.yview_scroll(direction * 3, 'units')
                return 'break'
            widget = getattr(widget, 'master', None)


# ---------------------------------------------------------------------------
# Estrutura de aplicativo: menu lateral, barra de status, dicas e abertura.
# Só a casca da janela mora aqui; os dados e a arte das etiquetas não passam por aqui.
# ---------------------------------------------------------------------------
NAV_BG, NAV_HOVER, NAV_ACTIVE = '#14233c', '#1e3356', '#26416f'
NAV_TEXT, NAV_MUTED, NAV_BAR = '#b8c6e0', '#7f93b8', '#5b9bff'
ACCENT, LINE = '#235cce', '#d9e0ec'
INK, MUTED = '#18243b', '#536078'


def escala_da_tela(root):
    """Fator de ampliação do Windows (1.0 em 100%), igual ao usado pelas duas áreas."""
    try:
        return max(1.0, float(root.tk.call('tk', 'scaling')) / (96 / 72))
    except (tk.TclError, ValueError):
        return 1.0


class Dica:
    """Balão de texto ao passar o mouse. `texto` é uma função: devolve None para não mostrar."""
    def __init__(self, widget, texto):
        self.widget, self.texto, self.janela, self.agendada = widget, texto, None, None
        widget.bind('<Enter>', self.agendar, add='+')
        widget.bind('<Leave>', self.esconder, add='+')
        widget.bind('<ButtonPress>', self.esconder, add='+')

    def agendar(self, _=None):
        self.esconder()
        self.agendada = self.widget.after(450, self.mostrar)

    def mostrar(self):
        self.agendada = None
        texto = self.texto()
        if not texto or not self.widget.winfo_exists():
            return
        self.janela = tk.Toplevel(self.widget)
        self.janela.wm_overrideredirect(True)
        tk.Label(self.janela, text=texto, background=INK, foreground='white', padx=10, pady=5,
                 font=('Segoe UI', 9)).pack()
        x = self.widget.winfo_rootx() + self.widget.winfo_width() + 6
        y = self.widget.winfo_rooty() + max(0, (self.widget.winfo_height() - 28) // 2)
        self.janela.wm_geometry(f'+{x}+{y}')

    def esconder(self, _=None):
        if self.agendada is not None:
            try:
                self.widget.after_cancel(self.agendada)
            except tk.TclError:
                pass
            self.agendada = None
        if self.janela is not None:
            self.janela.destroy()
            self.janela = None


class _ItemMenu(tk.Frame):
    """Uma linha do menu lateral: barra de destaque, ícone, texto e atalho."""
    def __init__(self, master, texto, imagens, comando, atalho, f):
        super().__init__(master, background=NAV_BG, height=int(44 * f), cursor='hand2')
        self.pack_propagate(False)
        self.imagens, self.comando, self.f = imagens, comando, f
        self.ativo, self.sobre = False, False
        self.barra = tk.Frame(self, width=max(3, int(4 * f)), background=NAV_BG)
        self.barra.pack(side='left', fill='y', padx=(0, int(16 * f)))
        self.icone = tk.Label(self, image=imagens[0], background=NAV_BG, borderwidth=0)
        self.icone.pack(side='left')
        self.atalho = tk.Label(self, text=atalho or '', background=NAV_BG, foreground=NAV_MUTED, font=('Segoe UI', 8))
        self.texto = tk.Label(self, text=texto, background=NAV_BG, foreground=NAV_TEXT, anchor='w',
                              font=('Segoe UI', 10, 'bold'))
        self.recolhido = False
        self.mostrar_texto()
        for peca in (self, self.barra, self.icone, self.texto, self.atalho):
            peca.bind('<Button-1>', self.clicar)
            peca.bind('<Enter>', lambda _: self.passou(True))
            peca.bind('<Leave>', lambda _: self.passou(False))

    def mostrar_texto(self):
        self.atalho.pack_forget()
        self.texto.pack_forget()
        self.icone.pack_configure(padx=(0, int(12 * self.f)) if not self.recolhido else 0)
        if not self.recolhido:
            if self.atalho.cget('text'):
                self.atalho.pack(side='right', padx=(0, int(14 * self.f)))
            self.texto.pack(side='left', fill='x', expand=True)

    def recolher(self, valor):
        if valor != self.recolhido:
            self.recolhido = valor
            self.mostrar_texto()

    def clicar(self, _=None):
        self.comando()

    def passou(self, valor):
        self.sobre = valor
        self.pintar()

    def marcar(self, valor):
        self.ativo = valor
        self.pintar()

    def pintar(self):
        fundo = NAV_ACTIVE if self.ativo else NAV_HOVER if self.sobre else NAV_BG
        cor = 'white' if self.ativo else NAV_TEXT
        for peca in (self, self.icone, self.texto, self.atalho):
            peca.configure(background=fundo)
        self.barra.configure(background=NAV_BAR if self.ativo else fundo)
        self.texto.configure(foreground=cor)
        self.icone.configure(image=self.imagens[1 if self.ativo else 0])


class MenuLateral(tk.Frame):
    """Menu de navegação à esquerda, que pode ser recolhido para mostrar só os ícones."""
    def __init__(self, master, *, f=1.0, logo=None, icone_app=None, rodape=''):
        self.f = f
        self.largo, self.estreito = int(236 * f), int(68 * f)
        super().__init__(master, background=NAV_BG, width=self.largo)
        self.pack_propagate(False)
        self.itens, self.recolhido = {}, False
        cabeca = tk.Frame(self, background=NAV_BG, height=int(78 * f))
        cabeca.pack(fill='x')
        cabeca.pack_propagate(False)
        self.logo = tk.Label(cabeca, image=logo, background=NAV_BG, borderwidth=0) if logo else tk.Label(
            cabeca, text='FarmaLÍDER', background=NAV_BG, foreground='white', font=('Segoe UI', 16, 'bold'))
        self.marca = tk.Label(cabeca, image=icone_app, background=NAV_BG, borderwidth=0) if icone_app else None
        self.legenda = tk.Label(self, text='CENTRAL DE ETIQUETAS', background=NAV_BG, foreground=NAV_MUTED,
                                font=('Segoe UI', 8, 'bold'), anchor='w')
        self.legenda.pack(fill='x', padx=int(22 * f), pady=(0, int(6 * f)))
        self.lista = tk.Frame(self, background=NAV_BG)
        self.lista.pack(fill='x')
        tk.Frame(self, background=NAV_BG).pack(fill='both', expand=True)
        tk.Frame(self, background='#2a3d5e', height=1).pack(fill='x', padx=int(16 * f))
        self.base = tk.Frame(self, background=NAV_BG)
        self.base.pack(fill='x', pady=(int(6 * f), int(4 * f)))
        self.versao = tk.Label(self, text=rodape, background=NAV_BG, foreground=NAV_MUTED, font=('Segoe UI', 8), anchor='w')
        self.versao.pack(fill='x', padx=int(22 * f), pady=(0, int(10 * f)))
        self.cabecalho = cabeca
        self.desenhar_cabeca()

    def desenhar_cabeca(self):
        self.logo.place_forget()
        if self.marca:
            self.marca.place_forget()
        if self.recolhido and self.marca:
            self.marca.place(relx=0.5, rely=0.5, anchor='center')
        else:
            self.logo.place(x=int(20 * self.f), rely=0.5, anchor='w')

    def adicionar(self, chave, texto, imagens, comando, atalho=None, rodape=False):
        item = _ItemMenu(self.base if rodape else self.lista, texto, imagens, comando, atalho, self.f)
        item.pack(fill='x', pady=1)
        Dica(item, lambda i=item, t=texto: t if self.recolhido else None)
        self.itens[chave] = item
        item.recolher(self.recolhido)
        return item

    def marcar(self, chave):
        for nome, item in self.itens.items():
            item.marcar(nome == chave)

    def recolher(self, valor):
        valor = bool(valor)
        if valor == self.recolhido:
            return
        self.recolhido = valor
        self.configure(width=self.estreito if valor else self.largo)
        for item in self.itens.values():
            item.recolher(valor)
        if valor:
            self.legenda.pack_forget()
            self.versao.pack_forget()
        else:
            self.legenda.pack(fill='x', padx=int(22 * self.f), pady=(0, int(6 * self.f)), before=self.lista)
            self.versao.pack(fill='x', padx=int(22 * self.f), pady=(0, int(10 * self.f)))
        self.desenhar_cabeca()


class BarraStatus(tk.Frame):
    """Faixa inferior: mensagem à esquerda, indicador de operação e dados fixos à direita."""
    def __init__(self, master, direita=''):
        super().__init__(master, background='#e4e9f2')
        tk.Frame(self, background=LINE, height=1).pack(side='top', fill='x')
        corpo = tk.Frame(self, background='#e4e9f2')
        corpo.pack(fill='x', padx=12, pady=3)
        self.ponto = tk.Label(corpo, text='●', background='#e4e9f2', foreground='#2e9f5b', font=('Segoe UI', 9))
        self.ponto.pack(side='left')
        self.mensagem = tk.Label(corpo, text='Pronto', background='#e4e9f2', foreground=MUTED, font=('Segoe UI', 9), anchor='w')
        self.mensagem.pack(side='left', padx=(5, 0))
        self.direita = tk.Label(corpo, text=direita, background='#e4e9f2', foreground=MUTED, font=('Segoe UI', 9))
        self.direita.pack(side='right')
        self.voltar = None

    def definir(self, texto, ocupado=False, temporario=0):
        self.mensagem.configure(text=texto)
        self.ponto.configure(foreground='#d98a14' if ocupado else '#2e9f5b')
        if self.voltar is not None:
            self.after_cancel(self.voltar)
            self.voltar = None
        if temporario:
            self.voltar = self.after(temporario, lambda: self.definir('Pronto'))


class Abertura(tk.Toplevel):
    """Tela de abertura sem bordas, mostrada enquanto o aplicativo é preparado."""
    def __init__(self, root, *, logo=None, titulo='Central de etiquetas', f=1.0):
        super().__init__(root)
        self.overrideredirect(True)
        self.configure(background=NAV_BG)
        largura, altura = int(440 * f), int(250 * f)
        x = max(0, (self.winfo_screenwidth() - largura) // 2)
        y = max(0, (self.winfo_screenheight() - altura) // 2 - 30)
        self.geometry(f'{largura}x{altura}+{x}+{y}')
        quadro = tk.Frame(self, background=NAV_BG, highlightthickness=1, highlightbackground='#2a3d5e')
        quadro.pack(fill='both', expand=True)
        self.logo = logo
        if logo:
            tk.Label(quadro, image=logo, background=NAV_BG).pack(pady=(int(52 * f), int(10 * f)))
        else:
            tk.Label(quadro, text='FarmaLÍDER', background=NAV_BG, foreground='white',
                     font=('Segoe UI', 24, 'bold')).pack(pady=(int(52 * f), int(10 * f)))
        tk.Label(quadro, text=titulo, background=NAV_BG, foreground='white', font=('Segoe UI', 14, 'bold')).pack()
        self.texto = tk.Label(quadro, text='Abrindo…', background=NAV_BG, foreground=NAV_MUTED, font=('Segoe UI', 9))
        self.texto.pack(pady=(int(14 * f), 0))
        self.attributes('-topmost', True)
        self.update()

    def passo(self, texto):
        self.texto.configure(text=texto)
        self.update_idletasks()
