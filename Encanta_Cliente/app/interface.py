from __future__ import annotations

import copy
import ctypes
import json
import logging
import os
import queue
import re
import subprocess
import threading
from dataclasses import replace
from datetime import date
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from PIL import Image, ImageTk

from .dados import importar, moeda, numero, dinheiro, inteiro, data, normalizar, TIPOS, ErroDados
from .etiquetas import ConfigEtiqueta, renderizar, para_zpl, MIDIAS, TAMANHOS
from .impressoras import WindowsPrinter, ErroImpressao, girar_imagem

BASE = Path(__file__).resolve().parent.parent
DATA_DIR = Path(os.environ.get('LOCALAPPDATA', str(Path.home()))) / 'EncantaCliente'
PREFS = DATA_DIR / 'preferencias.json'
BG, CARD, INK, MUTED, ACCENT = '#F3F5F9', '#FFFFFF', '#18233A', '#66738A', '#3659D9'
TIPO_NOMES = {'COMBO': 'Combo', 'LEVE_PAGUE': 'Leve e pague', 'SEGUNDA_UNIDADE': 'Desconto na 2ª', 'OFERTA': 'Preço unitário'}


def preferencias():
    try:
        content = json.loads(PREFS.read_text(encoding='utf-8'))
        return content if isinstance(content, dict) else {}
    except (OSError, ValueError):
        return {}


class Aplicativo:
    def __init__(self, root, *, embedded=False, on_close=None):
        self.root = root
        self.window = root.winfo_toplevel()
        self.embedded = embedded
        self.on_close = on_close
        if not embedded:
            self.root.title('Encanta Cliente | Etiquetas 12 × 6 cm')
        self.root.configure(bg=BG)
        w = min(1280, root.winfo_screenwidth() - 45)
        h = min(850, root.winfo_screenheight() - 90)
        if not embedded:
            root.geometry(f'{w}x{h}+20+20')
            root.minsize(min(900, w), min(580, h))
        self.events = queue.Queue()
        self.cancel = threading.Event()
        self.busy = False
        self.produtos = []
        self.marcados = set()
        self.resultado = None
        self.labels = []
        self.labels_config = None
        self.preview_index = 0
        self.preview_image = None
        self.last_path = ''
        self.printer_names = []
        self.mutating = []
        self.prefs = preferencias()
        self.printer = tk.StringVar(value=self.prefs.get('impressora', ''))
        self.dpi = tk.StringVar(value=str(self.prefs.get('dpi', 203)))
        if self.dpi.get() not in ('203', '300'):
            self.dpi.set('203')
        self.method = tk.StringVar(value='Zebra ZPL')
        self.extra_copies = tk.StringVar(value='1')
        self.search = tk.StringVar()
        self.allow_expired = tk.BooleanVar(value=False)
        self.logo_path = tk.StringVar(value=self.prefs.get('logo_path', ''))
        self.show_logo = tk.BooleanVar(value=self.prefs.get('mostrar_logo', True))
        self.margin = tk.StringVar(value=str(self.prefs.get('margem', 0)))
        self.shift_x = tk.StringVar(value=str(self.prefs.get('x', 0)))
        self.shift_y = tk.StringVar(value=str(self.prefs.get('y', 0)))
        self.width_cm = tk.StringVar(value=str(self.prefs.get('largura_cm', '12')))
        self.height_cm = tk.StringVar(value=str(self.prefs.get('altura_cm', '6')))
        self.art_scale = tk.StringVar(value=str(self.prefs.get('escala_percentual', '100')))
        self.size_choice = tk.StringVar(value='Personalizado')
        self.size_caption = tk.StringVar(value='ETIQUETAS 12 × 6 cm')
        self.status = tk.StringVar(value='Importe a planilha para começar.')
        self.summary = tk.StringVar(value='Nenhum produto importado')
        self.filename = tk.StringVar(value='Excel .xlsx/.xlsm ou CSV — reconhecimento automático')
        self.preview_note = tk.StringVar(value='O modelo padrão será preenchido com os dados da planilha.')
        self.counter = tk.StringVar(value='Prévia da etiqueta')
        self.print_hint = tk.StringVar()
        if not embedded:
            self._styles()
        self._build()
        self._size_changed()
        self.search.trace_add('write', lambda *_: self._refresh_table())
        for var in (self.dpi, self.extra_copies, self.allow_expired, self.show_logo, self.logo_path, self.margin, self.shift_x, self.shift_y):
            var.trace_add('write', lambda *_: self._invalidate())
        for var in (self.width_cm, self.height_cm, self.art_scale):
            var.trace_add('write', self._size_changed)
        if not embedded:
            self.root.protocol('WM_DELETE_WINDOW', self._close)
            self.root.report_callback_exception = self._callback_error
        self.root.after(60, self._poll)
        self.root.after(200, self._refresh_printers)

    def _styles(self):
        style = ttk.Style(self.root)
        style.theme_use('clam')
        style.configure('.', font=('Segoe UI', 10), background=BG, foreground=INK)
        style.configure('TFrame', background=BG)
        style.configure('Card.TFrame', background=CARD)
        style.configure('TLabel', background=BG, foreground=INK)
        style.configure('Card.TLabel', background=CARD)
        style.configure('Muted.TLabel', foreground=MUTED)
        style.configure('CardMuted.TLabel', background=CARD, foreground=MUTED)
        style.configure('Title.TLabel', font=('Segoe UI', 23, 'bold'))
        style.configure('Heading.TLabel', font=('Segoe UI', 12, 'bold'), background=CARD)
        style.configure('TButton', padding=(12, 8), borderwidth=0, background='#E7ECF5', foreground=INK)
        style.map('TButton', background=[('active', '#DCE3F0'), ('disabled', '#EDF0F5')], foreground=[('disabled', '#9AA3B2')])
        style.configure('Primary.TButton', background=ACCENT, foreground='white', padding=(17, 10), font=('Segoe UI', 10, 'bold'))
        style.map('Primary.TButton', background=[('active', '#2947B6'), ('disabled', '#BDC8ED')], foreground=[('disabled', '#FFFFFF')])
        style.configure('Dark.TButton', background=INK, foreground='white', padding=(17, 10), font=('Segoe UI', 10, 'bold'))
        style.map('Dark.TButton', background=[('active', '#2F405E'), ('disabled', '#BCC2CD')], foreground=[('disabled', '#FFFFFF')])
        style.configure('TEntry', fieldbackground='white', padding=6, borderwidth=1)
        style.configure('TCombobox', fieldbackground='white', padding=5)
        style.configure('Treeview', background='white', fieldbackground='white', borderwidth=0, rowheight=31, font=('Segoe UI', 9))
        style.configure('Treeview.Heading', background='#EDF1F7', font=('Segoe UI', 9, 'bold'), padding=(6, 9), relief='flat')
        style.map('Treeview', background=[('selected', '#DFE7FF')], foreground=[('selected', INK)])

    def _button(self, parent, text, command, style='TButton', mutable=True):
        b = ttk.Button(parent, text=text, command=command, style=style)
        if mutable:
            self.mutating.append(b)
        return b

    def _build(self):
        outer = ttk.Frame(self.root, padding=20)
        outer.pack(fill='both', expand=True)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(4, weight=1)
        header = ttk.Frame(outer)
        header.grid(row=0, column=0, sticky='ew', pady=(0, 15))
        self.area_title = ttk.Label(header, text='ENCANTA CLIENTE', style='Title.TLabel')
        self.area_title.pack(side='left')
        self.area_size = ttk.Label(header, textvariable=self.size_caption, foreground=ACCENT, font=('Segoe UI', 11, 'bold'))
        self.area_size.pack(side='right', pady=10)
        actionbar = ttk.Frame(outer, style='Card.TFrame', padding=13)
        actionbar.grid(row=1, column=0, sticky='ew', pady=(0, 12))
        for column in range(3):
            actionbar.columnconfigure(column, weight=1, uniform='acoes')
        self.import_button = self._button(actionbar, '1  Importar planilha', self._import_dialog, 'Primary.TButton')
        self.import_button.grid(row=0, column=0, sticky='ew', padx=(0, 8))
        self.generate_button = self._button(actionbar, '2  Gerar etiquetas', self._generate, 'Dark.TButton')
        self.generate_button.grid(row=0, column=1, sticky='ew', padx=4)
        self.print_button = self._button(actionbar, '3  Imprimir etiquetas', lambda: self._print(False), 'Primary.TButton', mutable=False)
        self.print_button.grid(row=0, column=2, sticky='ew', padx=(8, 0))
        self.action_filename = ttk.Label(actionbar, textvariable=self.filename, style='CardMuted.TLabel', wraplength=800)
        self.action_filename.grid(row=1, column=0, columnspan=3, sticky='w', pady=(9, 0))
        self.action_hint = ttk.Label(actionbar, textvariable=self.print_hint, style='Card.TLabel', foreground=ACCENT, wraplength=800)
        self.action_hint.grid(row=2, column=0, columnspan=3, sticky='w', pady=(4, 0))

        config = ttk.Frame(outer, style='Card.TFrame', padding=(13, 9))
        config.grid(row=2, column=0, sticky='ew', pady=(0, 12))
        ttk.Label(config, text='Impressora', style='Card.TLabel').pack(side='left', padx=(0, 7))
        self.printer_box = ttk.Combobox(config, textvariable=self.printer, state='readonly', width=34)
        self.printer_box.pack(side='left', padx=(0, 6))
        self.printer_box.bind('<<ComboboxSelected>>', self._printer_changed)
        self.mutating.append(self.printer_box)
        self._button(config, 'Atualizar', self._refresh_printers).pack(side='left', padx=(0, 10))
        self.method_box = ttk.Combobox(config, textvariable=self.method, state='readonly', values=('Zebra ZPL', 'Driver Windows'), width=15)
        self.method_box.pack(side='left', padx=(0, 8))
        self.mutating.append(self.method_box)
        self.dpi_box = ttk.Combobox(config, textvariable=self.dpi, state='readonly', values=('203', '300'), width=5)
        self.dpi_box.pack(side='left')
        self.mutating.append(self.dpi_box)
        ttk.Label(config, text='dpi', style='Card.TLabel').pack(side='left', padx=5)
        self._button(config, 'Ajustes', self._settings).pack(side='right')

        models = ttk.Frame(outer)
        models.grid(row=3, column=0, sticky='ew', pady=(0, 11))
        models.columnconfigure(2, weight=1)
        ttk.Label(models, text='Modelo padrão:').grid(row=0, column=0, padx=(0, 8))
        self.model_var = tk.StringVar(value='Com logotipo' if self.show_logo.get() else 'Sem logotipo')
        self.model_box = ttk.Combobox(models, textvariable=self.model_var, state='readonly', values=('Com logotipo', 'Sem logotipo'), width=17)
        self.model_box.grid(row=0, column=1)
        self.model_box.bind('<<ComboboxSelected>>', lambda _: self.show_logo.set(self.model_var.get() == 'Com logotipo'))
        self.mutating.append(self.model_box)
        self.model_hint = ttk.Label(models, text='Combo e leve/pague são reconhecidos pela planilha.', style='Muted.TLabel')
        self.model_hint.grid(row=0, column=2, sticky='w')
        sizes = ttk.Frame(models)
        sizes.grid(row=1, column=0, columnspan=3, sticky='ew', pady=(8, 0))
        ttk.Label(sizes, text='Tamanho:').pack(side='left', padx=(0, 6))
        self.size_box = ttk.Combobox(sizes, textvariable=self.size_choice, values=tuple(TAMANHOS) + ('Personalizado',), state='readonly', width=16)
        self.size_box.pack(side='left')
        self.size_box.bind('<<ComboboxSelected>>', self._choose_size)
        self.mutating.append(self.size_box)
        ttk.Label(sizes, text='L × A (cm):').pack(side='left', padx=(12, 5))
        for index, variable in enumerate((self.width_cm, self.height_cm)):
            if index:
                ttk.Label(sizes, text='×').pack(side='left', padx=4)
            box = ttk.Entry(sizes, textvariable=variable, width=6)
            box.pack(side='left')
            self.mutating.append(box)
        ttk.Label(sizes, text='Arte:').pack(side='left', padx=(12, 5))
        scale_box = ttk.Spinbox(sizes, from_=25, to=100, increment=5, textvariable=self.art_scale, width=5)
        scale_box.pack(side='left')
        ttk.Label(sizes, text='%').pack(side='left', padx=4)
        self.mutating.append(scale_box)

        body = ttk.Frame(outer) if self.embedded else ttk.Panedwindow(outer, orient='horizontal')
        body.grid(row=4, column=0, sticky='nsew')
        left = ttk.Frame(body, style='Card.TFrame', padding=13)
        right = ttk.Frame(body, style='Card.TFrame', padding=13)
        if self.embedded:
            left.grid(row=0, column=0, sticky='nsew', padx=(0, 8))
            right.grid(row=0, column=1, sticky='nsew')
        else:
            body.add(left, weight=3)
            body.add(right, weight=2)
        left.columnconfigure(0, weight=1)
        left.rowconfigure(3, weight=1)
        right.columnconfigure(0, weight=1)
        right.rowconfigure(1, weight=1)

        tabletop = ttk.Frame(left, style='Card.TFrame')
        tabletop.grid(row=0, column=0, sticky='ew', pady=(0, 10))
        ttk.Label(tabletop, text='Produtos da planilha', style='Heading.TLabel').pack(side='left')
        ttk.Label(tabletop, textvariable=self.summary, style='CardMuted.TLabel').pack(side='right')
        self.search_entry = ttk.Entry(left, textvariable=self.search)
        self.search_entry.grid(row=1, column=0, sticky='ew', pady=(0, 8))
        self.search_help = ttk.Label(left, text='Buscar por nome ou código. A busca não altera as marcações.', style='CardMuted.TLabel')
        self.search_help.grid(row=2, column=0, sticky='ew', pady=(0, 8))
        grid = ttk.Frame(left, style='Card.TFrame')
        grid.grid(row=3, column=0, sticky='nsew')
        columns = ('check', 'codigo', 'descricao', 'preco', 'combo', 'fim', 'status')
        self.tree = ttk.Treeview(grid, columns=columns, show='headings', selectmode='browse', height=9)
        titles = ('✓', 'Código', 'Descrição', 'Unidade', 'Combo/oferta', 'Final', 'Situação')
        widths = (32, 84, 230, 84, 104, 86, 82)
        for col, title, width in zip(columns, titles, widths):
            self.tree.heading(col, text=title)
            self.tree.column(col, width=width, minwidth=width if col != 'descricao' else 140,
                             stretch=(col == 'descricao'), anchor='w' if col in ('codigo', 'descricao') else 'center')
        yscroll = ttk.Scrollbar(grid, orient='vertical', command=self.tree.yview)
        xscroll = ttk.Scrollbar(grid, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        yscroll.grid(row=0, column=1, sticky='ns')
        xscroll.grid(row=1, column=0, sticky='ew')
        grid.rowconfigure(0, weight=1)
        grid.columnconfigure(0, weight=1)
        self.tree.tag_configure('expired', foreground='#BB3C40', background='#FFF2F2')
        self.tree.tag_configure('future', foreground='#73551C')
        self.tree.bind('<Button-1>', self._tree_click)
        self.tree.bind('<Double-1>', self._edit_selected)
        self.tree.bind('<<TreeviewSelect>>', self._selected_preview)
        row = ttk.Frame(left, style='Card.TFrame')
        row.grid(row=4, column=0, sticky='ew', pady=(10, 0))
        self._button(row, 'Marcar todos', lambda: self._mark_all(True)).pack(side='left')
        self._button(row, 'Desmarcar', lambda: self._mark_all(False)).pack(side='left', padx=5)
        self._button(row, 'Editar produto', self._edit_selected).pack(side='left', padx=5)
        self._button(row, 'Relatório', self._report, mutable=False).pack(side='right')

        ttk.Label(right, textvariable=self.counter, style='Heading.TLabel').grid(row=0, column=0, sticky='w')
        self.canvas = tk.Canvas(right, height=245, bg='#E9EDF4', borderwidth=0, highlightthickness=0)
        self.canvas.grid(row=1, column=0, sticky='nsew', pady=(12, 9))
        self.canvas.bind('<Configure>', lambda _: self._draw_preview())
        self.preview_description = ttk.Label(right, textvariable=self.preview_note, style='CardMuted.TLabel', wraplength=385, justify='left')
        self.preview_description.grid(row=2, column=0, sticky='ew', pady=(0, 9))
        navigation = ttk.Frame(right, style='Card.TFrame')
        navigation.grid(row=3, column=0, sticky='ew')
        self._button(navigation, '‹ Anterior', lambda: self._navigate(-1), mutable=False).pack(side='left')
        self._button(navigation, 'Próxima ›', lambda: self._navigate(1), mutable=False).pack(side='left', padx=6)
        self._button(navigation, 'Salvar PNGs', self._export_pngs).pack(side='right')

        bottom = ttk.Frame(outer, padding=(0, 13, 0, 0))
        bottom.grid(row=5, column=0, sticky='ew')
        self.expired_check = ttk.Checkbutton(bottom, text='Permitir vencidas', variable=self.allow_expired)
        self.expired_check.pack(side='left')
        self.mutating.append(self.expired_check)
        ttk.Label(bottom, text='Cópias por etiqueta').pack(side='left', padx=(10, 5))
        self.copies_box = ttk.Spinbox(bottom, from_=1, to=999, textvariable=self.extra_copies, width=4)
        self.copies_box.pack(side='left')
        self.mutating.append(self.copies_box)
        self.test_button = self._button(bottom, 'Testar 1 etiqueta', lambda: self._print(True), mutable=False)
        self.test_button.pack(side='right', padx=8)
        self.zpl_button = self._button(bottom, 'Salvar ZPL', self._export_zpl)
        self.zpl_button.pack(side='right')
        self.progress = ttk.Progressbar(outer, mode='indeterminate')
        self.progress.grid(row=6, column=0, sticky='ew', pady=(10, 0))
        self.status_label = ttk.Label(outer, textvariable=self.status, style='Muted.TLabel', wraplength=800)
        self.status_label.grid(row=7, column=0, sticky='ew', pady=(5, 0))
        self._update_controls()
        if self.embedded:
            self._embedded_layout(outer, header, actionbar, config, models, sizes,
                                  body, left, right, tabletop, row, navigation, bottom)
            self._interativos(header, left)

    def _embedded_layout(self, outer, header, actionbar, config, models, sizes,
                         body, left, right, tabletop, row, navigation, bottom):
        from interface_compartilhada import WrapLayout
        self.wrap_layouts = [WrapLayout(frame) for frame in (config, sizes, tabletop, row, navigation, bottom)]
        self.embedded_body, self.embedded_left, self.embedded_right = body, left, right
        self._last_embedded_width = None
        def update_wrapping(_=None):
            for frame, labels in ((right, [self.preview_description]),
                                   (left, [self.search_help]),
                                   (actionbar, [self.action_filename, self.action_hint]),
                                   (outer, [self.status_label])):
                if frame.winfo_width() > 150:
                    available = max(150, frame.winfo_width() - 32)
                    for label in labels:
                        label.configure(wraplength=available)
        for frame in (right, left, actionbar, outer):
            frame.bind('<Configure>', update_wrapping, add='+')
        scheduled = [None]
        def arrange():
            scheduled[0] = None
            if not self.root.winfo_exists():
                return
            width = self.root.winfo_width()
            scale = max(1.0, float(self.root.tk.call('tk', 'scaling')) / (96 / 72))
            key = (width, scale)
            if key == self._last_embedded_width:
                return
            self._last_embedded_width = key
            compact = width < 1050 * scale
            outer.configure(padding=12 if compact else 16)
            body.columnconfigure(0, weight=1 if compact else 3)
            body.columnconfigure(1, weight=0 if compact else 2)
            body.rowconfigure(0, weight=1)
            left.grid(row=0, column=0, columnspan=2 if compact else 1, sticky='new',
                      padx=(0, 0 if compact else 9), pady=(0, 10 if compact else 0))
            right.grid(row=1 if compact else 0, column=0 if compact else 1,
                       columnspan=2 if compact else 1, sticky='new')
            self.tree.configure(height=5 if compact else 7)
            self.canvas.configure(height=190 if compact else 245, width=1)
            narrow_actions = width < 790 * scale
            for i, button in enumerate((self.import_button, self.generate_button, self.print_button)):
                button.grid(row=i if narrow_actions else 0, column=0 if narrow_actions else i,
                            columnspan=3 if narrow_actions else 1, sticky='ew', padx=0 if narrow_actions else 4,
                            pady=(0, 5) if narrow_actions else 0)
            self.action_filename.grid_configure(row=3 if narrow_actions else 1)
            self.action_hint.grid_configure(row=4 if narrow_actions else 2)
            self.model_hint.grid(row=2, column=0, columnspan=3, sticky='ew', pady=(6, 0))
            self.model_hint.configure(wraplength=max(180, width - 80))
            update_wrapping()
            for layout in self.wrap_layouts:
                layout.schedule()
        def schedule(event=None):
            if event is not None and event.widget is not self.root:
                return
            if scheduled[0] is None:
                scheduled[0] = self.root.after_idle(arrange)
        self.root.bind('<Configure>', schedule, add='+')
        schedule()

    def _interativos(self, header, left):
        """Recursos da central: etapas, indicadores, filtros, ordenação, atalhos e zoom."""
        from interface_extras import Painel, Filtros, Ordenacao, menu_contexto, VERDE, VERMELHO, AMBAR
        self.area_title.pack_forget()
        self.area_size.pack_forget()
        self.area_size.pack(side='top', anchor='e')
        painel = Painel(header, minimo=150)
        painel.pack(fill='x')
        self.indicadores = {
            'todos': painel.adicionar('produtos importados', comando=lambda: self._filtrar('todos')),
            'marcados': painel.adicionar('marcados para imprimir', VERDE, lambda: self._filtrar('marcados')),
            'vencidas': painel.adicionar('ofertas vencidas', VERMELHO, lambda: self._filtrar('vencidas')),
            'prontas': painel.adicionar('etiquetas geradas', AMBAR),
        }
        self.search_help.grid_remove()
        self.filtros = Filtros(left, (('todos', 'Todos'), ('marcados', 'Marcados'), ('COMBO', 'Combo'),
                                      ('LEVE_PAGUE', 'Leve e pague'), ('SEGUNDA_UNIDADE', 'Desconto na 2ª'),
                                      ('OFERTA', 'Preço unitário'), ('vencidas', 'Vencidas')), self._filtrar)
        self.filtros.grid(row=2, column=0, sticky='ew', pady=(0, 8))
        self.ordem = Ordenacao(self.tree, self._refresh_table)
        menu_contexto(self.tree, (('Marcar / desmarcar', self._alternar_marcado), ('Editar produto…', self._edit_selected),
                                  (None, None), ('Ampliar prévia', self._ampliar), ('Copiar código', self._copiar_codigo)))
        self.tree.bind('<space>', lambda _: self._alternar_marcado())
        self.tree.bind('<Return>', lambda _: self._edit_selected())
        self.canvas.configure(cursor='hand2')
        self.canvas.bind('<Button-1>', lambda _: self._ampliar())
        self.preview_note.set('Clique na prévia para ampliar. Espaço marca ou desmarca o produto selecionado.')
        self._update_controls()

    def _filtrar(self, chave):
        self.filtro = chave
        self.filtros.marcar(chave)
        self._refresh_table()
        self._atualizar_indicadores()

    def limpar_filtros(self):
        self.search.set('')
        if hasattr(self, 'filtros'):
            self._filtrar('todos')

    def _passa_no_filtro(self, i, produto, situacao):
        filtro = getattr(self, 'filtro', 'todos')
        if filtro == 'todos':
            return True
        if filtro == 'marcados':
            return i in self.marcados
        if filtro == 'vencidas':
            return situacao == 'Vencida'
        return produto.tipo == filtro

    def _atualizar_indicadores(self):
        if not hasattr(self, 'indicadores'):
            return
        filtro = getattr(self, 'filtro', 'todos')
        valores = {'todos': len(self.produtos), 'marcados': len(self.marcados),
                   'vencidas': sum(p.situacao() == 'Vencida' for p in self.produtos),
                   'prontas': sum(label[3] for label in self.labels)}
        for chave, indicador in self.indicadores.items():
            indicador.definir(valores[chave], chave == filtro and chave != 'todos')
        # Marca nos próprios botões os passos já concluídos.
        self.import_button.configure(text='✓  Planilha importada' if self.produtos else '1  Importar planilha')
        self.generate_button.configure(text='✓  Etiquetas geradas' if self.labels else '2  Gerar etiquetas')

    def _alternar_marcado(self):
        selection = self.tree.selection()
        if self.busy or not selection:
            return 'break'
        iid = selection[0]
        self.marcados ^= {int(iid)}
        self._invalidate()
        self._refresh_table()
        if self.tree.exists(iid):
            self.tree.selection_set(iid)
            self.tree.focus(iid)
        return 'break'

    def _copiar_codigo(self):
        selection = self.tree.selection()
        if selection:
            self.window.clipboard_clear()
            self.window.clipboard_append(self.produtos[int(selection[0])].codigo)
            self.status.set('Código copiado.')

    def _ampliar(self):
        if not self.labels:
            self.status.set('Gere as etiquetas para ampliar a prévia.')
            return
        from interface_extras import Visualizador
        _, produto, imagem, _ = self.labels[self.preview_index]
        Visualizador(self.window, imagem, produto.descricao)

    def _callback_error(self, cls, value, tb):
        logging.error('Falha na interface', exc_info=(cls, value, tb))
        messagebox.showerror('Encanta Cliente', f'{value}\n\nDetalhes em {DATA_DIR / "encanta_cliente.log"}', parent=self.window)

    def _background(self, action, on_success, busy_text):
        if self.busy:
            return
        self.busy = True
        self.cancel.clear()
        self.status.set(busy_text)
        self.progress.start(12)
        self._update_controls()
        def work():
            try:
                result = action()
                self.events.put(('done', on_success, result))
            except Exception as exc:
                logging.exception('Falha em operação')
                self.events.put(('error', None, str(exc)))
        threading.Thread(target=work, daemon=True).start()

    def _poll(self):
        try:
            while True:
                kind, callback, value = self.events.get_nowait()
                if kind == 'progress':
                    self.status.set(value)
                else:
                    self.busy = False
                    self.progress.stop()
                    if kind == 'done':
                        try:
                            callback(value)
                        except Exception as exc:
                            logging.exception('Falha ao atualizar a interface')
                            self.status.set('Não foi possível atualizar a interface. Consulte a mensagem.')
                            messagebox.showerror('Encanta Cliente', str(exc), parent=self.window)
                    else:
                        self.status.set('Operação não concluída. Consulte a mensagem.')
                        messagebox.showerror('Encanta Cliente', value, parent=self.window)
                    self._update_controls()
        except queue.Empty:
            pass
        self.root.after(60, self._poll)

    def _update_controls(self):
        for widget in self.mutating:
            if self.busy:
                widget.state(['disabled'])
            else:
                widget.state(['!disabled'])
                if isinstance(widget, ttk.Combobox):
                    widget.state(['readonly'])
        can_print = bool(self.labels) and not self.busy
        self.print_button.state(['!disabled'] if can_print else ['disabled'])
        self.test_button.state(['!disabled'] if can_print else ['disabled'])
        if self.busy:
            self.print_hint.set('Aguarde a operação terminar para imprimir.')
        elif not self.labels:
            self.print_hint.set('Gere as etiquetas para habilitar o botão de impressão.')
        elif self.printer.get() not in self.printer_names:
            self.print_hint.set('Etiquetas prontas. Selecione a impressora abaixo ou clique em Atualizar.')
        else:
            total = sum(label[3] for label in self.labels)
            self.print_hint.set(f'{total} etiqueta(s) prontas. Clique em 3  Imprimir etiquetas para escolher as opções.')
        self.generate_button.state(['!disabled'] if self.produtos and not self.busy else ['disabled'])
        self.zpl_button.state(['!disabled'] if self.labels and not self.busy else ['disabled'])
        self._atualizar_indicadores()
        for layout in getattr(self, 'wrap_layouts', ()):
            layout.schedule()

    def _invalidate(self):
        if not hasattr(self, 'print_button'):
            return
        if self.labels:
            self.labels.clear()
            self.labels_config = None
            self.counter.set('Prévia — clique em Gerar etiquetas')
            self.status.set('Dados ou ajustes alterados. Gere as etiquetas novamente.')
        self._update_controls()

    def _choose_size(self, _event=None):
        size = TAMANHOS.get(self.size_choice.get())
        if size:
            self.width_cm.set(f'{size[0] / 10:g}'.replace('.', ','))
            self.height_cm.set(f'{size[1] / 10:g}'.replace('.', ','))

    def _size_changed(self, *_):
        try:
            width = float(numero(self.width_cm.get(), 'Largura', True)) * 10
            height = float(numero(self.height_cm.get(), 'Altura', True)) * 10
            name = next((name for name, size in TAMANHOS.items() if abs(width - size[0]) < 0.0001 and abs(height - size[1]) < 0.0001), 'Personalizado')
            self.size_choice.set(name)
            measure = f'{width / 10:g} × {height / 10:g} cm'.replace('.', ',')
            self.size_caption.set(f'ETIQUETAS {measure}')
            if not self.embedded:
                self.root.title(f'Encanta Cliente | Etiquetas {measure}')
        except (ValueError, ArithmeticError):
            self.size_choice.set('Personalizado')
            self.size_caption.set('CONFIRA AS MEDIDAS')
        self._invalidate()

    def _get_config(self):
        return ConfigEtiqueta(dpi=inteiro(self.dpi.get(), 'Resolução', maximo=300),
            margem_mm=float(numero(self.margin.get(), 'Margem', True)),
            deslocamento_x_mm=float(numero(self.shift_x.get(), 'Deslocamento X', True)),
            deslocamento_y_mm=float(numero(self.shift_y.get(), 'Deslocamento Y', True)),
            logo_path=self.logo_path.get(), mostrar_logo=self.show_logo.get(),
            largura_mm=float(numero(self.width_cm.get(), 'Largura em cm', True)) * 10,
            altura_mm=float(numero(self.height_cm.get(), 'Altura em cm', True)) * 10,
            escala_percentual=float(numero(self.art_scale.get(), 'Escala da arte', True))).validar()

    def _refresh_printers(self):
        if self.busy:
            return
        def read():
            return WindowsPrinter().listar()
        def done(result):
            names, default = result
            self.printer_names = names
            self.printer_box.configure(values=names)
            selected = self.printer.get()
            if selected not in names:
                selected = next((n for n in names if 'ZT231' in normalizar(n)), '')
                selected = selected or next((n for n in names if 'ZEBRA' in normalizar(n)), '')
                selected = selected or (default if default in names else names[0] if names else '')
            self.printer.set(selected)
            if selected:
                self._printer_changed()
            else:
                self.status.set('Nenhuma impressora instalada. Instale o driver da Zebra e clique em Atualizar. Você já pode importar e gerar prévias.')
        if os.name != 'nt':
            self.status.set('Modo de prévia. A impressão direta requer Windows 10/11.')
            return
        self._background(read, done, 'Reconhecendo impressoras instaladas no Windows…')

    def _printer_changed(self, _event=None):
        if self.busy or not self.printer.get():
            return
        name = self.printer.get()
        self.method.set('Zebra ZPL' if 'ZEBRA' in normalizar(name) or 'ZT231' in normalizar(name) or 'ZDESIGNER' in normalizar(name) else 'Driver Windows')
        def done(dpi):
            if dpi:
                self.dpi.set(str(dpi))
                self.status.set(f'Impressora selecionada: {name}. Resolução do driver: {dpi} dpi.')
            else:
                self.status.set(f'Impressora selecionada: {name}. Confirme 203 ou 300 dpi em Ajustes.')
        self._background(lambda: WindowsPrinter().resolucao(name), done, 'Lendo a resolução da impressora…')

    def _import_dialog(self):
        if self.busy:
            return
        path = filedialog.askopenfilename(title='Importar planilha de ofertas', initialdir=str(BASE / 'planilhas'),
            filetypes=[('Excel e CSV', '*.xlsx *.xlsm *.csv *.tsv'), ('Todos os arquivos', '*.*')], parent=self.window)
        if path:
            self._import_path(path)

    def _import_path(self, path):
        def done(result):
            self._invalidate()
            self.resultado = result
            self.produtos = result.produtos
            self.marcados = {i for i, p in enumerate(self.produtos) if p.situacao() != 'Vencida'}
            self.last_path = path
            self.filename.set(Path(path).name)
            self.search.set('')
            self._refresh_table()
            self.preview_image = None
            self._draw_preview()
            self.counter.set('Prévia da etiqueta')
            self.preview_note.set('Produtos reconhecidos automaticamente. Clique em Gerar etiquetas.')
            self.status.set(f'{len(self.produtos)} produtos reconhecidos. {len(result.erros)} linhas com problemas. Cabeçalhos repetidos foram ignorados.')
            if result.erros:
                messagebox.showwarning('Importação com problemas', f'{len(result.produtos)} produtos importados.\n{len(result.erros)} linhas não foram importadas.\n\nConfira Relatório antes de imprimir.', parent=self.window)
        self._background(lambda: importar(path), done, 'Importando e reconhecendo produtos, preços, combos e datas…')

    def _refresh_table(self):
        if not hasattr(self, 'tree'):
            return
        selection = self.tree.selection()
        selected = selection[0] if selection else None
        self.tree.delete(*self.tree.get_children())
        term = normalizar(self.search.get())
        for i, p in enumerate(self.produtos):
            if term and term not in normalizar(p.descricao + p.codigo + p.ean):
                continue
            state = p.situacao()
            if not self._passa_no_filtro(i, p, state):
                continue
            price = p.oferta if p.tipo == 'OFERTA' else p.combo
            tag = 'expired' if state == 'Vencida' else 'future' if state == 'Programada' else ''
            self.tree.insert('', 'end', iid=str(i), values=('☑' if i in self.marcados else '☐', p.codigo, p.descricao,
                moeda(p.unitario), moeda(price), p.fim.strftime('%d/%m/%Y'), state), tags=(tag,))
        if hasattr(self, 'ordem'):
            self.ordem.aplicar()
        visiveis = len(self.tree.get_children())
        oculto = f' · {visiveis} exibidos' if visiveis != len(self.produtos) else ''
        self.summary.set(f'{len(self.produtos)} produtos · {len(self.marcados)} marcados{oculto}')
        self._atualizar_indicadores()
        for layout in getattr(self, 'wrap_layouts', ()):
            layout.schedule()
        if selected and self.tree.exists(selected):
            self.tree.selection_set(selected)

    def _tree_click(self, event):
        if self.busy:
            return
        iid = self.tree.identify_row(event.y)
        col = self.tree.identify_column(event.x)
        if iid and col == '#1':
            i = int(iid)
            if i in self.marcados:
                self.marcados.remove(i)
            else:
                self.marcados.add(i)
            self._invalidate()
            self._refresh_table()
            self.tree.selection_set(iid)
            return 'break'

    def _mark_all(self, value):
        if self.busy:
            return
        self.marcados = set(range(len(self.produtos))) if value else set()
        self._invalidate()
        self._refresh_table()

    def _selected_preview(self, _event=None):
        selection = self.tree.selection()
        if not selection:
            return
        i = int(selection[0])
        if self.labels:
            for n, label in enumerate(self.labels):
                if label[0] == i:
                    self.preview_index = n
                    self._show_label()
                    return
        p = self.produtos[i]
        self.preview_note.set(f'{p.descricao}\n{TIPO_NOMES[p.tipo]} · {p.situacao()} · {p.copias} etiqueta(s) na planilha')

    def _generate(self):
        if self.busy:
            return
        try:
            config = self._get_config()
            multiplier = inteiro(self.extra_copies.get(), 'Cópias por etiqueta', maximo=999)
            selected = []
            expired_count = 0
            for i in sorted(self.marcados):
                p = copy.deepcopy(self.produtos[i])
                if p.situacao() == 'Vencida' and not self.allow_expired.get():
                    expired_count += 1
                    continue
                p.validar()
                copies = p.copias * multiplier
                if copies > 999:
                    raise ErroDados(f'{p.codigo}: máximo de 999 cópias por produto. A quantidade da planilha é multiplicada pelo campo Cópias.')
                selected.append((i, p, copies))
            if not selected:
                raise ErroDados('Nenhum produto marcado e válido para gerar etiquetas. Ofertas vencidas ficam excluídas por padrão.')
            if len(selected) > 2000:
                raise ErroDados('Gere até 2.000 produtos por lote para manter o aplicativo responsivo.')
        except Exception as exc:
            messagebox.showerror('Gerar etiquetas', str(exc), parent=self.window)
            return
        self.labels.clear()
        def generate():
            labels = []
            for n, (i, p, copies) in enumerate(selected, 1):
                if self.cancel.is_set():
                    raise ErroDados('Geração interrompida.')
                try:
                    image = renderizar(p, config)
                except Exception as exc:
                    raise ErroDados(f'Produto {p.codigo}: {exc}') from exc
                labels.append((i, p, image, copies))
                self.events.put(('progress', None, f'Gerando etiqueta {n} de {len(selected)}…'))
            return labels
        def done(labels):
            self.labels = labels
            self.labels_config = config
            self.preview_index = 0
            self._show_label()
            total = sum(label[3] for label in labels)
            self.status.set(f'{len(labels)} modelos gerados · {total} etiquetas no lote · {expired_count} vencidas excluídas. Clique em 3  Imprimir etiquetas no topo, ou em Testar 1 etiqueta.')
        self._background(generate, done, 'Gerando etiquetas no modelo padrão…')

    def _show_label(self):
        if not self.labels:
            return
        self.preview_index = max(0, min(self.preview_index, len(self.labels) - 1))
        _, p, image, copies = self.labels[self.preview_index]
        self.preview_image = image
        self.counter.set(f'Etiqueta {self.preview_index + 1} de {len(self.labels)}')
        self.preview_note.set(f'{p.descricao}\n{TIPO_NOMES[p.tipo]} · {copies} cópia(s) · Válida até {p.fim:%d/%m/%Y}')
        self._draw_preview()

    def _draw_preview(self):
        if not hasattr(self, 'canvas'):
            return
        canvas = self.canvas
        canvas.delete('all')
        width, height = max(1, canvas.winfo_width()), max(1, canvas.winfo_height())
        if self.preview_image is None:
            canvas.create_text(width / 2, height / 2, text='Sua etiqueta aparece aqui\n\nImportar planilha → Gerar etiquetas', fill=MUTED, font=('Segoe UI', 12), justify='center')
            return
        image = self.preview_image.convert('RGB')
        image.thumbnail((max(10, width - 24), max(10, height - 24)), Image.Resampling.LANCZOS)
        self._photo = ImageTk.PhotoImage(image)
        canvas.create_image(width / 2, height / 2, image=self._photo)

    def _navigate(self, amount):
        if self.labels:
            self.preview_index = (self.preview_index + amount) % len(self.labels)
            self._show_label()

    def _print(self, test):
        if self.busy or not self.labels:
            return
        name, method = self.printer.get(), self.method.get()
        if name not in self.printer_names:
            messagebox.showinfo('Selecionar impressora', 'Suas etiquetas já estão geradas.\n\nSelecione a impressora no campo Impressora, logo abaixo dos botões do topo.\nSe ela não aparecer, confira o driver e clique em Atualizar.\n\nDepois clique novamente em Imprimir etiquetas.', parent=self.window)
            self.printer_box.focus_set()
            return
        if method == 'Zebra ZPL' and not any(s in normalizar(name) for s in ('ZEBRA', 'ZT231', 'ZDESIGNER')):
            if not messagebox.askyesno('Confirmar linguagem ZPL', 'O nome da impressora não identifica uma Zebra.\nEla aceita comandos ZPL?\n\nUse Driver Windows para impressoras que não aceitam ZPL.', parent=self.window):
                return
        original_labels = list(self.labels)
        preview_index = self.preview_index
        batch = [original_labels[preview_index]] if test else original_labels
        if not self.allow_expired.get() and any(p.situacao() == 'Vencida' for _, p, _, _ in batch):
            self._invalidate()
            messagebox.showwarning('Oferta vencida', 'A data mudou e há oferta vencida no lote. Gere novamente para excluí-la.', parent=self.window)
            return
        options = self._print_options(test, batch)
        if options is None:
            return
        config, midia, rotation = options
        total = 1 if test else sum(label[3] for label in batch)
        def send():
            printer = WindowsPrinter()
            new_labels = [(i, p, renderizar(p, config), copies) for i, p, _, copies in original_labels]
            actual_batch = [new_labels[preview_index]] if test else new_labels
            labels = [(image, 1 if test else copies) for _, _, image, copies in actual_batch]
            progress = lambda n: self.events.put(('progress', None, f'Enviando produto {n} de {len(batch)} à fila…'))
            if method == 'Zebra ZPL':
                job = printer.enviar_zpl(name, labels, progress, self.cancel, midia, rotation)
            else:
                job = printer.enviar_driver(name, labels, progress, self.cancel, rotation, (config.largura_mm, config.altura_mm))
            return job, new_labels
        def done(result):
            job, new_labels = result
            self.show_logo.set(config.mostrar_logo)
            self.model_var.set('Com logotipo' if config.mostrar_logo else 'Sem logotipo')
            self.dpi.set(str(config.dpi))
            self.width_cm.set(f'{config.largura_mm / 10:g}'.replace('.', ','))
            self.height_cm.set(f'{config.altura_mm / 10:g}'.replace('.', ','))
            self.art_scale.set(f'{config.escala_percentual:g}'.replace('.', ','))
            self.labels = new_labels
            self.labels_config = config
            self.preview_index = preview_index
            self._show_label()
            self._save_prefs()
            self.status.set(f'{total} etiqueta(s) enviada(s) à fila de {name}. Trabalho {job}. Confira a saída na impressora.')
            messagebox.showinfo('Enviado à impressora', f'{total} etiqueta(s) enviada(s) à fila.\nImpressora: {name}\nTrabalho: {job}\n\n' + ('Confira tamanho, margens e conteúdo antes do lote.' if test else 'Confira a impressão. O Windows confirmou o envio à fila.'), parent=self.window)
        self._background(send, done, f'Enviando {total} etiqueta(s) à impressora…')

    def _print_options(self, test, batch):
        win = tk.Toplevel(self.window)
        win.title('Opções antes de imprimir — Encanta Cliente')
        win.transient(self.window)
        win.grab_set()
        width = min(760, self.root.winfo_screenwidth() - 70)
        height = min(740, self.root.winfo_screenheight() - 100)
        win.geometry(f'{width}x{height}+{max(0, (self.root.winfo_screenwidth() - width) // 2)}+{max(0, (self.root.winfo_screenheight() - height) // 2)}')
        win.minsize(min(620, width), min(540, height))
        frame = ttk.Frame(win, padding=18)
        frame.pack(fill='both', expand=True)
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(3, weight=1)
        title = 'Teste de 1 etiqueta' if test else f'Lote de {sum(label[3] for label in batch)} etiquetas'
        ttk.Label(frame, text=title, font=('Segoe UI', 16, 'bold')).grid(row=0, column=0, sticky='w')
        ttk.Label(frame, text=f'{self.printer.get()} · {self.method.get()}', wraplength=620).grid(row=1, column=0, sticky='w', pady=(6, 9))
        model = tk.StringVar(value='Com logotipo' if self.labels_config.mostrar_logo else 'Sem logotipo')
        dpi = tk.StringVar(value=str(self.labels_config.dpi))
        width_cm = tk.StringVar(value=f'{self.labels_config.largura_mm / 10:g}'.replace('.', ','))
        height_cm = tk.StringVar(value=f'{self.labels_config.altura_mm / 10:g}'.replace('.', ','))
        percent = tk.StringVar(value=f'{self.labels_config.escala_percentual:g}'.replace('.', ','))
        size_choice = tk.StringVar(value='Personalizado')
        media = tk.StringVar(value='Configurada na impressora')
        rotation = tk.StringVar(value='Automático')
        summary = tk.StringVar()
        form = ttk.Frame(frame)
        form.grid(row=2, column=0, sticky='ew')
        form.columnconfigure(1, weight=1)
        for row, (label, var, values) in enumerate([
                ('Modelo visual', model, ('Com logotipo', 'Sem logotipo')),
                ('Resolução da impressora', dpi, ('203', '300')),
                ('Tamanho da etiqueta', size_choice, tuple(TAMANHOS) + ('Personalizado',)),
                ('Medidas em centímetros', None, None),
                ('Escala da arte (%)', percent, None),
                ('Tipo de mídia', media, MIDIAS),
                ('Sentido da impressão', rotation, ('Automático', '0° (sem giro)', '90°', '180°', '270°'))]):
            ttk.Label(form, text=label).grid(row=row, column=0, sticky='w', padx=(0, 12), pady=3)
            if var is None:
                dimensions = ttk.Frame(form)
                dimensions.grid(row=row, column=1, sticky='ew', pady=3)
                ttk.Label(dimensions, text='Largura').pack(side='left')
                ttk.Entry(dimensions, textvariable=width_cm, width=6).pack(side='left', padx=5)
                ttk.Label(dimensions, text='×  Altura').pack(side='left')
                ttk.Entry(dimensions, textvariable=height_cm, width=6).pack(side='left', padx=5)
                continue
            if values is None:
                box = ttk.Spinbox(form, textvariable=var, from_=25, to=100, increment=5, width=6)
            else:
                box = ttk.Combobox(form, textvariable=var, values=values, state='readonly', width=30)
            box.grid(row=row, column=1, sticky='ew', pady=3)
            if label == 'Tipo de mídia' and self.method.get() == 'Driver Windows':
                box.configure(state='disabled')
            if label == 'Tamanho da etiqueta':
                def choose_size(_=None):
                    size = TAMANHOS.get(size_choice.get())
                    if size:
                        width_cm.set(f'{size[0] / 10:g}'.replace('.', ','))
                        height_cm.set(f'{size[1] / 10:g}'.replace('.', ','))
                box.bind('<<ComboboxSelected>>', choose_size)
        canvas = tk.Canvas(frame, bg='#E9EDF4', width=600, height=200, highlightthickness=0)
        canvas.grid(row=3, column=0, sticky='nsew', pady=(10, 8))
        ttk.Label(frame, textvariable=summary, wraplength=620, foreground=ACCENT).grid(row=4, column=0, sticky='ew')
        ttk.Label(frame, text='O tamanho deve corresponder ao papel da etiqueta. A escala reduz só a arte dentro desse papel.\nConfira 203/300 dpi na Zebra e teste 1 etiqueta antes do lote.', wraplength=620, foreground=MUTED).grid(row=5, column=0, sticky='ew', pady=(7, 0))
        buttons = ttk.Frame(frame)
        buttons.grid(row=6, column=0, sticky='ew', pady=(10, 0))
        photos = []
        result = []
        def selected_config():
            return replace(self.labels_config, mostrar_logo=model.get() == 'Com logotipo', dpi=int(dpi.get()),
                largura_mm=float(numero(width_cm.get(), 'Largura em cm', True)) * 10,
                altura_mm=float(numero(height_cm.get(), 'Altura em cm', True)) * 10,
                escala_percentual=float(numero(percent.get(), 'Escala da arte', True))).validar()
        def angle_for(config):
            return config.rotacao_automatica if rotation.get() == 'Automático' else int(rotation.get().split('°')[0])
        def refresh(*_):
            canvas.delete('all')
            cw, ch = max(10, canvas.winfo_width()), max(10, canvas.winfo_height())
            try:
                config = selected_config()
                angle = angle_for(config)
                roll_w, roll_h = config.tamanho_rolo(angle)
                size_choice.set(next((name for name, size in TAMANHOS.items() if abs(config.largura_mm - size[0]) < 0.0001 and abs(config.altura_mm - size[1]) < 0.0001), 'Personalizado'))
                image = renderizar(batch[0][1], config).convert('RGB')
                image.thumbnail((max(10, cw - 20), max(10, ch - 20)), Image.Resampling.LANCZOS)
                photo = ImageTk.PhotoImage(image)
                photos[:] = [photo]
                canvas.create_image(cw / 2, ch / 2, image=photo)
                summary.set(f'Etiqueta: {config.largura_mm / 10:g} × {config.altura_mm / 10:g} cm · Arte: {config.escala_percentual:g}% · {config.dpi} dpi\nRolo: {roll_w / 10:g} cm de largura × {roll_h / 10:g} cm de avanço · Giro: {angle}°'.replace('.', ','))
                confirm.state(['!disabled'])
            except Exception as exc:
                canvas.create_text(cw / 2, ch / 2, text=str(exc), width=max(20, cw - 20), fill='#BB3C40')
                summary.set(str(exc))
                confirm.state(['disabled'])
        def accept():
            try:
                config = selected_config()
                angle = angle_for(config)
                config.tamanho_rolo(angle)
                result.append((config, media.get(), angle))
                win.destroy()
            except Exception as exc:
                messagebox.showerror('Confira as medidas', str(exc), parent=win)
        ttk.Button(buttons, text='Cancelar', command=win.destroy).pack(side='left')
        confirm = ttk.Button(buttons, text='Imprimir 1 etiqueta' if test else 'Imprimir lote', command=accept, style='Primary.TButton')
        confirm.pack(side='right')
        for var in (model, dpi, width_cm, height_cm, percent, rotation):
            var.trace_add('write', refresh)
        canvas.bind('<Configure>', refresh)
        win.after_idle(refresh)
        win.protocol('WM_DELETE_WINDOW', win.destroy)
        self.root.wait_window(win)
        return result[0] if result else None

    def _export_zpl(self):
        if self.busy or not self.labels:
            return
        path = filedialog.asksaveasfilename(title='Salvar lote ZPL', defaultextension='.zpl', initialfile='Encanta_Cliente.zpl', filetypes=[('ZPL Zebra', '*.zpl')], parent=self.window)
        if not path:
            return
        labels = list(self.labels)
        def save():
            with open(path, 'wb') as stream:
                for _, _, image, copies in labels:
                    stream.write(para_zpl(girar_imagem(image, self.labels_config.rotacao_automatica), copies))
            return path
        self._background(save, lambda p: self.status.set(f'Lote ZPL salvo: {p}'), 'Salvando lote de impressão…')

    def _export_pngs(self):
        if self.busy or not self.labels:
            messagebox.showinfo('Prévias', 'Gere as etiquetas antes de salvar as imagens.', parent=self.window)
            return
        folder = filedialog.askdirectory(title='Escolher pasta para as imagens', parent=self.window)
        if not folder:
            return
        labels = list(self.labels)
        def save():
            stamp = __import__('datetime').datetime.now().strftime('%Y%m%d_%H%M%S_%f')
            dest = Path(folder) / f'Encanta_Cliente_{stamp}'
            dest.mkdir(parents=True, exist_ok=False)
            for n, (_, p, image, _) in enumerate(labels, 1):
                code = re.sub(r'[^a-zA-Z0-9_-]', '_', p.codigo)[:40]
                image.save(dest / f'{n:03}_{code}.png', dpi=(self.labels_config.pontos_mm * 25.4,) * 2)
            return dest
        self._background(save, lambda p: self.status.set(f'Imagens salvas: {p}'), 'Salvando imagens das etiquetas…')

    def _report(self):
        if self.resultado is None:
            messagebox.showinfo('Relatório', 'Importe uma planilha primeiro.', parent=self.window)
            return
        win = tk.Toplevel(self.window)
        win.title('Relatório de importação')
        win.geometry('800x520')
        box = tk.Text(win, font=('Consolas', 10), wrap='word', padx=15, pady=15)
        box.pack(fill='both', expand=True)
        box.insert('1.0', self.resultado.relatorio())
        box.configure(state='disabled')
        def save():
            path = filedialog.asksaveasfilename(parent=win, defaultextension='.txt', initialfile='relatorio_importacao.txt')
            if path:
                Path(path).write_text(self.resultado.relatorio(), encoding='utf-8')
        ttk.Button(win, text='Salvar relatório', command=save).pack(pady=10)

    def _edit_selected(self, _event=None):
        if self.busy:
            return
        selection = self.tree.selection()
        if not selection:
            messagebox.showinfo('Editar', 'Selecione um produto na lista.', parent=self.window)
            return
        index = int(selection[0])
        original = self.produtos[index]
        win = tk.Toplevel(self.window)
        win.title('Editar etiqueta — dados somente neste aplicativo')
        win.transient(self.window)
        win.grab_set()
        frame = ttk.Frame(win, padding=20)
        frame.pack(fill='both', expand=True)
        fields = {}
        definitions = [('codigo', 'Código', original.codigo), ('descricao', 'Descrição', original.descricao),
            ('unitario', 'Preço unitário', moeda(original.unitario)), ('tipo', 'Tipo de promoção', original.tipo),
            ('quantidade', 'Quantidade levada', str(original.quantidade)), ('pague', 'Quantidade paga (leve/pague)', str(original.pague or '')),
            ('combo', 'Total do combo', moeda(original.combo) if original.combo is not None else ''),
            ('medio', 'Valor por unidade do combo', moeda(original.medio) if original.medio is not None else ''),
            ('desconto', 'Desconto da 2ª unidade (%)', str(original.desconto or '').replace('.', ',')),
            ('oferta', 'Preço da oferta unitária', moeda(original.oferta) if original.oferta is not None else ''),
            ('inicio', 'Início oferta (DD/MM/AAAA)', original.inicio.strftime('%d/%m/%Y') if original.inicio else ''),
            ('fim', 'Final oferta (DD/MM/AAAA)', original.fim.strftime('%d/%m/%Y')),
            ('copias', 'Etiquetas na planilha', str(original.copias))]
        for row, (key, label, value) in enumerate(definitions):
            ttk.Label(frame, text=label).grid(row=row, column=0, sticky='w', padx=(0, 15), pady=3)
            var = tk.StringVar(value=value)
            fields[key] = var
            widget = ttk.Combobox(frame, textvariable=var, values=TIPOS, state='readonly', width=42) if key == 'tipo' else ttk.Entry(frame, textvariable=var, width=46)
            widget.grid(row=row, column=1, sticky='ew', pady=3)
        def save():
            try:
                p = copy.deepcopy(original)
                for key in ('codigo', 'descricao', 'tipo'):
                    setattr(p, key, fields[key].get().strip())
                p.unitario = numero(fields['unitario'].get(), 'Preço unitário', True)
                p.quantidade = inteiro(fields['quantidade'].get(), 'Quantidade', maximo=99)
                p.pague = inteiro(fields['pague'].get(), 'Quantidade paga', maximo=98) if fields['pague'].get().strip() else None
                for key in ('combo', 'medio', 'desconto', 'oferta'):
                    setattr(p, key, numero(fields[key].get(), key))
                p.inicio = data(fields['inicio'].get(), 'Início')
                p.fim = data(fields['fim'].get(), 'Final')
                p.copias = inteiro(fields['copias'].get(), 'Etiquetas', maximo=999)
                p.validar()
                renderizar(p, self._get_config())
                self.produtos[index] = p
                self._invalidate()
                self._refresh_table()
                self.status.set('Produto editado neste aplicativo. Gere as etiquetas novamente.')
                win.destroy()
            except Exception as exc:
                messagebox.showerror('Editar produto', str(exc), parent=win)
        ttk.Button(frame, text='Salvar alteração', command=save, style='Primary.TButton').grid(row=len(definitions), column=1, sticky='e', pady=(12, 0))

    def _settings(self):
        if self.busy:
            return
        win = tk.Toplevel(self.window)
        win.title('Ajustes de impressão')
        win.transient(self.window)
        win.grab_set()
        frame = ttk.Frame(win, padding=22)
        frame.pack(fill='both', expand=True)
        ttk.Label(frame, textvariable=self.size_caption, font=('Segoe UI', 13, 'bold')).pack(anchor='w')
        ttk.Label(frame, text='Escolha as medidas e a escala na tela principal ou antes de imprimir.\nAqui você ajusta margens, posição e logotipo.', wraplength=490).pack(anchor='w', pady=(7, 15))
        local_vars = {}
        for key, label, global_var in [('margin', 'Margem extra (0 a 5 mm)', self.margin), ('x', 'Deslocamento horizontal (-5 a 5 mm)', self.shift_x), ('y', 'Deslocamento vertical (-5 a 5 mm)', self.shift_y)]:
            row = ttk.Frame(frame)
            row.pack(fill='x', pady=4)
            ttk.Label(row, text=label).pack(side='left')
            var = tk.StringVar(value=global_var.get())
            local_vars[key] = var
            ttk.Entry(row, textvariable=var, width=8).pack(side='right')
        logo_var = tk.StringVar(value=self.logo_path.get())
        show_var = tk.BooleanVar(value=self.show_logo.get())
        ttk.Checkbutton(frame, text='Mostrar logotipo no quadro OFERTA', variable=show_var).pack(anchor='w', pady=(13, 5))
        ttk.Label(frame, text='O padrão usa o logotipo da sua imagem. Troque somente se desejar.', wraplength=470).pack(anchor='w')
        row = ttk.Frame(frame)
        row.pack(fill='x', pady=8)
        def choose_logo():
            path = filedialog.askopenfilename(parent=win, filetypes=[('Imagens', '*.png *.jpg *.jpeg *.bmp')])
            if path:
                logo_var.set(path)
        ttk.Button(row, text='Escolher logotipo', command=choose_logo).pack(side='left')
        ttk.Button(row, text='Restaurar padrão', command=lambda: logo_var.set('')).pack(side='left', padx=7)
        ttk.Label(frame, textvariable=logo_var, wraplength=470).pack(anchor='w')
        def apply():
            try:
                cfg = replace(self._get_config(), margem_mm=float(numero(local_vars['margin'].get(), 'Margem', True)),
                    deslocamento_x_mm=float(numero(local_vars['x'].get(), 'X', True)), deslocamento_y_mm=float(numero(local_vars['y'].get(), 'Y', True)),
                    mostrar_logo=show_var.get(), logo_path=logo_var.get()).validar()
                if cfg.logo_path and not Path(cfg.logo_path).is_file():
                    raise ErroDados('Logotipo não encontrado. Escolha novamente ou restaure o padrão.')
                self.margin.set(str(cfg.margem_mm))
                self.shift_x.set(str(cfg.deslocamento_x_mm))
                self.shift_y.set(str(cfg.deslocamento_y_mm))
                self.show_logo.set(cfg.mostrar_logo)
                self.model_var.set('Com logotipo' if cfg.mostrar_logo else 'Sem logotipo')
                self.logo_path.set(cfg.logo_path)
                self._save_prefs()
                self.preview_image = None
                self._draw_preview()
                win.destroy()
            except Exception as exc:
                messagebox.showerror('Ajustes', str(exc), parent=win)
        ttk.Button(frame, text='Aplicar ajustes', command=apply, style='Primary.TButton').pack(anchor='e', pady=(15, 0))

    def _save_prefs(self):
        value = {'impressora': self.printer.get(), 'dpi': int(self.dpi.get()), 'logo_path': self.logo_path.get(),
            'mostrar_logo': self.show_logo.get(), 'margem': self.margin.get(), 'x': self.shift_x.get(), 'y': self.shift_y.get(),
            'largura_cm': self.width_cm.get(), 'altura_cm': self.height_cm.get(), 'escala_percentual': self.art_scale.get()}
        try:
            DATA_DIR.mkdir(parents=True, exist_ok=True)
            tmp = PREFS.with_suffix('.tmp')
            tmp.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding='utf-8')
            tmp.replace(PREFS)
        except OSError:
            logging.exception('Não foi possível salvar preferências')

    def _close(self):
        if self.embedded and self.on_close is not None:
            self.on_close()
            return
        if self.busy:
            if not messagebox.askyesno('Operação em andamento', 'Fechar e interromper a operação?\nEtiquetas já enviadas podem continuar na fila.', parent=self.window):
                return
            self.cancel.set()
        self._save_prefs()
        self.root.destroy()


def iniciar():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(filename=DATA_DIR / 'encanta_cliente.log', level=logging.INFO,
                        format='%(asctime)s %(levelname)s %(message)s', encoding='utf-8')
    if os.name == 'nt':
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except (AttributeError, OSError):
            pass
    root = tk.Tk()
    Aplicativo(root)
    root.mainloop()
