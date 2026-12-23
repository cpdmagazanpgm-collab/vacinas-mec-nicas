#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Central de etiquetas FarmaLÍDER — uma janela com cara de aplicativo.

Menu lateral (Início, Vacinas, Encanta Cliente), barra superior com a ajuda da área,
barra de menus, barra de status e tela de abertura. As duas áreas continuam sendo
os controladores originais, carregados sob demanda e mantidos vivos ao alternar.
"""
from __future__ import annotations

import json
import logging
import os
from datetime import datetime
from pathlib import Path
import subprocess
import sys
import traceback
import tkinter as tk
from tkinter import ttk, messagebox
from types import SimpleNamespace

from interface_compartilhada import (aplicar_tema, ScrollArea, BG, MenuLateral, BarraStatus, Abertura,
                                     escala_da_tela, ACCENT, LINE, INK, MUTED)

VERSION = '2.3'
BASE = Path(__file__).resolve().parent
LOCAL = Path(os.environ.get('LOCALAPPDATA', str(Path.home())))
DATA_DIR = LOCAL / 'CentralEtiquetasFarmaLider'
ENCANTA_DATA = LOCAL / 'EncantaCliente'
VACINAS_DATA = LOCAL / 'EtiquetasVacinasZT231'
PREFS = DATA_DIR / 'preferencias.json'
LOGO = BASE / 'Encanta_Cliente' / 'recursos' / 'farmalider.png'
ICONE_ICO = BASE / 'assets' / 'icone_central.ico'
AREAS = {'vacinas': 'Vacinas', 'encanta': 'Encanta Cliente'}
PAGINAS = {'inicio': 'Início', **AREAS}
SUBTITULOS = {
    'inicio': 'Escolha uma área para começar',
    'vacinas': 'Etiquetas de vacinas · duas vias, edição e preenchimento opcional',
    'encanta': 'Ofertas, combos e leve/pague · suas medidas e modelos do Encanta Cliente',
}
AJUDAS = {
    'inicio': BASE / 'LEIA_PRIMEIRO.txt',
    'vacinas': BASE / 'AJUDA_VACINAS.txt',
    'encanta': BASE / 'Encanta_Cliente' / 'COMO_USAR.html',
}
CARTOES = {
    'vacinas': ('vacina', 'Vacinas', 'Ctrl+1',
                'Etiquetas de vacinas, com duas vias por adesivo, edição dos dados e divisão por lote.',
                ('Importa planilhas XLSX, XLS, ODS e CSV', 'Horizontal ou vertical, com o modelo da foto',
                 'Prévia, arquivo ZPL e impressão na Zebra')),
    'encanta': ('etiqueta', 'Encanta Cliente', 'Ctrl+2',
                'Etiquetas de ofertas, combos, leve/pague e desconto na 2ª unidade, com ou sem logotipo.',
                ('Importa a planilha de ofertas (.xlsx, .xlsm ou CSV)', 'Tamanhos em centímetros — padrão 12 × 6 cm',
                 'Prévia, ZPL, PNGs e impressão na Zebra')),
}


def preferencias():
    try:
        result = json.loads(PREFS.read_text(encoding='utf-8'))
        return result if isinstance(result, dict) else {}
    except (OSError, ValueError):
        return {}


def saudacao(agora=None):
    hora = (agora or datetime.now()).hour
    return 'Bom dia' if 5 <= hora < 12 else 'Boa tarde' if 12 <= hora < 18 else 'Boa noite'


def abrir_arquivo(caminho, parent=None):
    """Abre um arquivo ou pasta no programa padrão do sistema."""
    caminho = Path(caminho)
    if not caminho.exists():
        messagebox.showinfo('Central de etiquetas', f'Não encontrei:\n{caminho}', parent=parent)
        return False
    try:
        if os.name == 'nt':
            os.startfile(str(caminho))
        elif sys.platform == 'darwin':
            subprocess.Popen(['open', str(caminho)])
        else:
            subprocess.Popen(['xdg-open', str(caminho)])
    except OSError as exc:
        messagebox.showerror('Central de etiquetas', f'Não foi possível abrir:\n{caminho}\n\n{exc}', parent=parent)
        return False
    return True


MODULOS = (('PIL', 'Pillow'), ('openpyxl', 'openpyxl'), ('xlrd', 'xlrd'))


def modulos_ausentes():
    """Bibliotecas necessárias que este Python não encontra (nome do pacote no pip)."""
    import importlib.util
    return [pacote for modulo, pacote in MODULOS if importlib.util.find_spec(modulo) is None]


def oferecer_instalacao(ausentes):
    """Explica o que falta e oferece instalar. Devolve True se um instalador foi iniciado."""
    raiz = tk.Tk()
    raiz.withdraw()
    try:
        texto = ('Faltam módulos neste Python:\n  ' + ', '.join(ausentes) +
                 f'\n\nPython em uso:\n{sys.executable}\n\nDeseja instalar agora? (precisa de internet)')
        if not messagebox.askyesno('Central de etiquetas — módulos ausentes', texto, parent=raiz):
            return False
        instalador = BASE / 'ABRIR.bat'
        if os.name == 'nt' and instalador.exists():
            os.startfile(str(instalador))
            messagebox.showinfo('Central de etiquetas', 'A preparação foi aberta.\nA central abrirá quando ela terminar.', parent=raiz)
            return True
        resultado = subprocess.run([sys.executable, '-m', 'pip', 'install', '-r', str(BASE / 'requirements.txt')])
        if resultado.returncode == 0:
            messagebox.showinfo('Central de etiquetas', 'Módulos instalados. Abra a central novamente.', parent=raiz)
            return True
        messagebox.showerror('Central de etiquetas', 'A instalação não foi concluída.\n'
                             'Execute ABRIR.bat ou instale: ' + ', '.join(ausentes), parent=raiz)
        return False
    finally:
        raiz.destroy()


def geometria_valida(texto, tela):
    """Aceita 'LxA+X+Y' salvo antes se a janela ainda ficar visível nesta tela."""
    import re
    achou = re.fullmatch(r'(\d+)x(\d+)([+-]\d+)([+-]\d+)', str(texto or ''))
    if not achou:
        return None
    largura, altura, x, y = (int(valor) for valor in achou.groups())
    if largura < 640 or altura < 420 or largura > tela[0] + 40 or altura > tela[1] + 40:
        return None
    if x < -largura + 160 or x > tela[0] - 160 or y < -10 or y > tela[1] - 120:
        return None
    return f'{largura}x{altura}{x:+d}{y:+d}'


class CentralEtiquetas:
    def __init__(self, root, *, initial_tab=None, restore=True, abertura=None):
        self.root = root
        self.abertura = abertura
        self.restore = restore
        self.controllers = {}
        self.loading = set()
        self.active = None
        self.closed = False
        self.compact = None
        self.tela_cheia = False
        self.ocupado_antes = False
        self.imagens = {}
        self.prefs = preferencias() if restore else {}
        self.menu_pref = self.prefs.get('menu_recolhido') if isinstance(self.prefs.get('menu_recolhido'), bool) else None
        self.style = aplicar_tema(root)
        self.f = escala_da_tela(root)
        try:
            from interface_extras import tema_moderno
            tema_moderno(root, self.style)
        except Exception:
            logging.exception('Tema moderno indisponível')
        self.recentes = [r for r in self.prefs.get('recentes', []) if isinstance(r, dict) and r.get('area') in AREAS
                         and isinstance(r.get('caminho'), str)][:5]
        self.fontes_vistas, self.lote_visto, self.inicio = {}, 0, None
        root.configure(bg=BG)
        root.title('FarmaLÍDER | Central de etiquetas')
        self._icone_da_janela()
        self._posicionar()
        self._menu_de_barras()
        self.status = BarraStatus(root, f'Zebra ZT231 · 203 dpi · v{VERSION}')
        self.status.pack(side='bottom', fill='x')
        corpo = tk.Frame(root, background=BG)
        corpo.pack(fill='both', expand=True)
        self._menu_lateral(corpo)
        principal = tk.Frame(corpo, background=BG)
        principal.pack(side='left', fill='both', expand=True)
        self._barra_superior(principal)
        self.conteudo = tk.Frame(principal, background=BG)
        self.conteudo.pack(fill='both', expand=True)
        self.pages, self.shown = {}, None
        for key in PAGINAS:
            self.pages[key] = tk.Frame(self.conteudo, background=BG)
        self._pagina_inicio()
        root.bind('<Configure>', self.resized, add='+')
        for chave, tecla in (('inicio', '0'), ('vacinas', '1'), ('encanta', '2')):
            root.bind(f'<Control-Key-{tecla}>', lambda _, k=chave: self.show(k))
        root.bind('<Control-b>', lambda _: self.alternar_menu())
        root.bind('<Control-q>', lambda _: self.close())
        root.bind('<F11>', lambda _: self.alternar_tela_cheia())
        root.bind('<Control-k>', lambda _: self.abrir_paleta())
        root.bind('<Control-f>', lambda _: self.focar_busca())
        root.bind('<Escape>', lambda _: self.alternar_tela_cheia(False) if self.tela_cheia else None)
        root.protocol('WM_DELETE_WINDOW', self.close)
        root.report_callback_exception = self.callback_error
        chosen = initial_tab or self.prefs.get('ultima_aba', 'inicio')
        if abertura is not None and chosen in AREAS:
            abertura.passo(f'Abrindo {AREAS[chosen]}…')
        self.show(chosen if chosen in PAGINAS else 'inicio')
        self._aplicar_menu()
        root.after(500, self._acompanhar)

    def mostrar(self):
        """Exibe a janela montada (usada depois da tela de abertura)."""
        self.root.deiconify()
        if self.maximizar:
            self.root.state('zoomed')
        self.root.lift()
        self.root.focus_force()

    # ------------------------------------------------------------------ janela
    def _icone_da_janela(self):
        try:
            from PIL import ImageTk
            import icones
            self.imagens['app'] = [ImageTk.PhotoImage(icones.icone_aplicativo(n), master=self.root) for n in (16, 32, 48, 64)]
            self.root.iconphoto(True, *self.imagens['app'])
        except Exception:
            logging.exception('Não foi possível criar o ícone da janela')
        if os.name == 'nt' and ICONE_ICO.exists():
            try:
                self.root.iconbitmap(default=str(ICONE_ICO))
            except tk.TclError:
                pass

    def _posicionar(self):
        root = self.root
        tela = (root.winfo_screenwidth(), root.winfo_screenheight())
        geometria = geometria_valida(self.prefs.get('geometria'), tela)
        if geometria is None:
            largura, altura = min(1380, tela[0] - 40), min(940, tela[1] - 90)
            geometria = f'{largura}x{altura}+{max(0, (tela[0] - largura) // 2)}+{max(0, (tela[1] - altura) // 2 - 20)}'
        root.geometry(geometria)
        root.minsize(min(640, tela[0] - 40), min(440, tela[1] - 90))
        # No Windows a janela abre maximizada, como antes. Com a janela ainda escondida (tela de
        # abertura), isso é feito em mostrar(); se ela já estiver visível, logo após montar a tela.
        self.maximizar = self.restore and os.name == 'nt' and bool(self.prefs.get('maximizada', True))
        if self.maximizar and root.state() != 'withdrawn':
            root.after_idle(lambda: root.state('zoomed'))

    def _imagem(self, nome, tamanho, cor, bloco=False):
        chave = (nome, tamanho, cor, bloco)
        if chave not in self.imagens:
            try:
                from PIL import ImageTk
                import icones
                base = icones.bloco(nome, tamanho) if bloco else icones.icone(nome, tamanho, cor)
                self.imagens[chave] = ImageTk.PhotoImage(base, master=self.root)
            except Exception:
                logging.exception('Não foi possível desenhar o ícone %s', nome)
                self.imagens[chave] = None
        return self.imagens[chave]

    def _logo(self, largura):
        chave = ('logo', largura)
        if chave not in self.imagens:
            try:
                from PIL import ImageTk
                import icones
                self.imagens[chave] = ImageTk.PhotoImage(icones.logo_branca(LOGO, largura), master=self.root)
            except Exception:
                logging.exception('Não foi possível carregar o logotipo')
                self.imagens[chave] = None
        return self.imagens[chave]

    def _menu_de_barras(self):
        barra = tk.Menu(self.root)
        arquivo = tk.Menu(barra, tearoff=False)
        arquivo.add_command(label='Abrir pasta dos dados salvos', command=lambda: abrir_arquivo(self._pasta_dados(), self.root))
        arquivo.add_separator()
        arquivo.add_command(label='Sair', accelerator='Ctrl+Q', command=self.close)
        exibir = tk.Menu(barra, tearoff=False)
        for chave, tecla in (('inicio', '0'), ('vacinas', '1'), ('encanta', '2')):
            exibir.add_command(label=PAGINAS[chave], accelerator=f'Ctrl+{tecla}', command=lambda k=chave: self.show(k))
        exibir.add_separator()
        exibir.add_command(label='Buscar ações e produtos', accelerator='Ctrl+K', command=self.abrir_paleta)
        exibir.add_command(label='Recolher ou expandir o menu lateral', accelerator='Ctrl+B', command=self.alternar_menu)
        exibir.add_command(label='Tela cheia', accelerator='F11', command=self.alternar_tela_cheia)
        ajuda = tk.Menu(barra, tearoff=False)
        ajuda.add_command(label='Ajuda da área atual', command=self.abrir_ajuda)
        ajuda.add_command(label='Ajuda das Vacinas', command=lambda: self.abrir_ajuda('vacinas'))
        ajuda.add_command(label='Como usar o Encanta Cliente', command=lambda: self.abrir_ajuda('encanta'))
        ajuda.add_command(label='Leia primeiro', command=lambda: self.abrir_ajuda('inicio'))
        ajuda.add_separator()
        ajuda.add_command(label='Sobre a Central de etiquetas', command=self.sobre)
        barra.add_cascade(label='Arquivo', menu=arquivo)
        barra.add_cascade(label='Exibir', menu=exibir)
        barra.add_cascade(label='Ajuda', menu=ajuda)
        self.root.configure(menu=barra)

    def _menu_lateral(self, corpo):
        f, tamanho = self.f, int(22 * self.f)
        self.menu = MenuLateral(corpo, f=f, logo=self._logo(int(168 * f)),
                                icone_app=self._imagem('etiqueta', int(32 * f), '#ffffff'), rodape=f'Versão {VERSION}')
        self.menu.pack(side='left', fill='y')
        def imagens(nome):
            return (self._imagem(nome, tamanho, '#b8c6e0'), self._imagem(nome, tamanho, '#ffffff'))
        self.menu.adicionar('inicio', 'Início', imagens('inicio'), lambda: self.show('inicio'), 'Ctrl+0')
        self.menu.adicionar('vacinas', 'Vacinas', imagens('vacina'), lambda: self.show('vacinas'), 'Ctrl+1')
        self.menu.adicionar('encanta', 'Encanta Cliente', imagens('etiqueta'), lambda: self.show('encanta'), 'Ctrl+2')
        self.menu.adicionar('ajuda', 'Ajuda', imagens('ajuda'), self.abrir_ajuda, rodape=True)
        self.menu.adicionar('sobre', 'Sobre', imagens('info'), self.sobre, rodape=True)

    def _barra_superior(self, principal):
        f = self.f
        barra = tk.Frame(principal, background='white', height=int(58 * f))
        barra.pack(fill='x')
        barra.pack_propagate(False)
        self.botao_menu = tk.Label(barra, image=self._imagem('menu', int(20 * f), '#44526b'), background='white',
                                   cursor='hand2', padx=int(16 * f))
        self.botao_menu.pack(side='left', fill='y')
        self.botao_menu.bind('<Button-1>', lambda _: self.alternar_menu())
        self.botao_menu.bind('<Enter>', lambda _: self.botao_menu.configure(background='#eef2f9'))
        self.botao_menu.bind('<Leave>', lambda _: self.botao_menu.configure(background='white'))
        textos = tk.Frame(barra, background='white')
        textos.pack(side='left', fill='y')
        self.title = tk.Label(textos, text='', background='white', foreground=INK, font=('Segoe UI', 15, 'bold'), anchor='w')
        self.title.pack(anchor='w', pady=(int(8 * f), 0))
        self.subtitle = tk.Label(textos, text='', background='white', foreground=MUTED, font=('Segoe UI', 9), anchor='w')
        self.subtitle.pack(anchor='w')
        self.botao_ajuda = ttk.Button(barra, text='Ajuda desta área', style='Ghost.TButton', command=self.abrir_ajuda,
                                      image=self._imagem('ajuda', int(16 * f), '#235cce'), compound='left')
        self.botao_ajuda.pack(side='right', padx=int(16 * f))
        self.botao_busca = ttk.Button(barra, text='Buscar  Ctrl+K', style='Ghost.TButton', command=self.abrir_paleta)
        self.botao_busca.pack(side='right')
        tk.Frame(principal, background=LINE, height=1).pack(fill='x')

    # ------------------------------------------------------------ tela inicial
    def _pagina_inicio(self):
        f = self.f
        rolagem = ScrollArea(self.pages['inicio'])
        rolagem.pack(fill='both', expand=True)
        coluna = tk.Frame(rolagem.inner, background=BG)
        coluna.pack(anchor='n', padx=int(24 * f), pady=int(20 * f))
        self.cartoes = {}
        self.coluna_inicio, self.disposicao_inicio = coluna, None
        for chave, dados in CARTOES.items():
            self.cartoes[chave] = self._cartao(coluna, chave, *dados)
        try:
            import interface_inicio as inicio
            destaque = inicio.Destaque(coluna, saudacao, self.abrir_paleta, f)
            resumo, numeros = inicio.painel_resumo(coluna, self.show)
            extras = tk.Frame(coluna, background=BG)
            blocos = (inicio.Guia(extras), inicio.Checagem(extras), inicio.Recentes(extras, self.abrir_recente))
            atalhos = tk.Frame(coluna, background=BG, height=30)
            chips = []
            for tecla, nome in inicio.ATALHOS:
                chip = tk.Frame(atalhos, background='#e4e9f2')
                tk.Label(chip, text=tecla, background='#d3dcec', foreground=INK, font=('Segoe UI', 8, 'bold'), padx=6, pady=2).pack(side='left')
                tk.Label(chip, text=nome, background='#e4e9f2', foreground=MUTED, font=('Segoe UI', 8), padx=6).pack(side='left')
                chips.append(chip)

            def fluir(evento):
                x = y = 0
                for chip in chips:
                    w, h = chip.winfo_reqwidth(), chip.winfo_reqheight()
                    if x and x + w > evento.width:
                        x, y = 0, y + h + 6
                    chip.place(x=x, y=y)
                    x += w + 8
                atalhos.configure(height=y + h + 2)
            atalhos.bind('<Configure>', fluir)
            self.inicio = {'destaque': destaque, 'resumo': resumo, 'numeros': numeros, 'extras': extras,
                           'blocos': blocos, 'atalhos': atalhos}
            self._atualizar_inicio()
        except Exception:
            logging.exception('Painel inicial indisponível')
        rolagem.canvas.bind('<Configure>', self._reorganizar_inicio, add='+')

    def _cartao(self, pai, chave, icone, titulo, atalho, descricao, itens):
        f = self.f
        cartao = tk.Frame(pai, background='white', highlightthickness=1, highlightbackground=LINE, cursor='hand2')
        interno = tk.Frame(cartao, background='white', cursor='hand2')
        interno.pack(fill='both', expand=True, padx=int(22 * f), pady=int(20 * f))
        topo = tk.Frame(interno, background='white', cursor='hand2')
        topo.pack(fill='x')
        tk.Label(topo, image=self._imagem(icone, int(56 * f), '#235cce', bloco=True), background='white', cursor='hand2').pack(side='left')
        tk.Label(topo, text=titulo, background='white', foreground=INK, font=('Segoe UI', 16, 'bold'),
                 cursor='hand2').pack(side='left', padx=(int(14 * f), 0))
        texto = tk.Label(interno, text=descricao, background='white', foreground=INK, font=('Segoe UI', 10), justify='left',
                         anchor='w', cursor='hand2')
        texto.pack(fill='x', pady=(int(14 * f), int(8 * f)))
        rotulos = [texto]
        for item in itens:
            linha = tk.Label(interno, text='✓  ' + item, background='white', foreground=MUTED, font=('Segoe UI', 9), justify='left',
                             anchor='w', cursor='hand2')
            linha.pack(fill='x', pady=1)
            rotulos.append(linha)
        rodape = tk.Frame(interno, background='white', cursor='hand2')
        rodape.pack(fill='x', pady=(int(16 * f), 0))
        ttk.Button(rodape, text=f'Abrir {titulo}', style='Primary.TButton', command=lambda: self.show(chave)).pack(side='left')
        tk.Label(rodape, text=atalho, background='white', foreground=MUTED, font=('Segoe UI', 9), cursor='hand2').pack(side='left', padx=12)
        def clicar(_):
            self.show(chave)
        def sobre(valor):
            cartao.configure(highlightbackground=ACCENT if valor else LINE)
        pecas = [cartao, interno, topo, rodape, *rotulos]
        for peca in pecas + [w for parte in (topo, rodape) for w in parte.winfo_children() if isinstance(w, tk.Label)]:
            peca.bind('<Button-1>', clicar)
            peca.bind('<Enter>', lambda _: sobre(True), add='+')
            peca.bind('<Leave>', lambda _: sobre(False), add='+')
        cartao.rotulos = rotulos
        return cartao

    def _reorganizar_inicio(self, evento):
        f = self.f
        disponivel = max(260, evento.width - int(48 * f))
        total = min(int(1180 * f), disponivel)
        lado_a_lado = total >= int(760 * f)
        largura = (total - int(16 * f)) // 2 if lado_a_lado else total
        chave = (lado_a_lado, total)
        if chave == self.disposicao_inicio:
            return
        self.disposicao_inicio = chave
        colunas = 2 if lado_a_lado else 1
        self.coluna_inicio.columnconfigure(0, minsize=largura)
        self.coluna_inicio.columnconfigure(1, minsize=largura + int(16 * f) if lado_a_lado else 0)
        intervalo = int(14 * f)
        for numero, cartao in enumerate(self.cartoes.values()):
            cartao.grid(row=2 if lado_a_lado else 2 + numero, column=numero if lado_a_lado else 0, sticky='nsew',
                        padx=(int(16 * f), 0) if lado_a_lado and numero else 0, pady=(0, intervalo))
            for rotulo in cartao.rotulos:
                rotulo.configure(wraplength=largura - int(52 * f))
        if not self.inicio:
            return
        partes = self.inicio
        partes['resumo'].organizar(total)
        partes['destaque'].grid(row=0, column=0, columnspan=colunas, sticky='ew', pady=(0, intervalo))
        partes['resumo'].grid(row=1, column=0, columnspan=colunas, sticky='ew', pady=(0, intervalo - 6))
        partes['extras'].grid(row=4, column=0, columnspan=colunas, sticky='ew')
        partes['atalhos'].grid(row=5, column=0, columnspan=colunas, sticky='ew', pady=(intervalo, 0))
        por_linha = 3 if total >= int(960 * f) else 2 if lado_a_lado else 1
        largura_bloco = (total - int(16 * f) * (por_linha - 1)) // por_linha
        partes['blocos'][0].ajustar(largura_bloco)
        extras = partes['extras']
        for n in range(3):
            extras.columnconfigure(n, weight=1 if n < por_linha else 0, uniform='bloco' if n < por_linha else '')
        for n, bloco in enumerate(partes['blocos']):
            bloco.grid(row=n // por_linha, column=n % por_linha, sticky='nsew',
                       padx=(int(16 * f) if n % por_linha else 0, 0), pady=(0, intervalo))

    def _atualizar_inicio(self):
        if not self.inicio:
            return
        import interface_inicio as inicio
        vacinas = inicio.resumo_vacinas(self, VACINAS_DATA)
        encanta = self.controllers.get('encanta')
        linhas, _, unidades = vacinas or ('—', '—', '—')
        produtos = len(getattr(encanta, 'produtos', []))
        prontas = sum(item[3] for item in getattr(encanta, 'labels', []))
        for cartao, valor in zip(self.inicio['numeros'], (linhas, unidades, produtos, prontas)):
            cartao.definir(valor)
        self.inicio['blocos'][2].mostrar(self.recentes)

    # --------------------------------------------------------------- navegação
    def resized(self, event):
        if event.widget is not self.root:
            return
        compact = event.width < 800 or event.height < 550
        if compact != self.compact:
            self.compact = compact
            self.title.configure(font=('Segoe UI', 13 if compact else 15, 'bold'))
            if compact:
                self.subtitle.pack_forget()
            else:
                self.subtitle.pack(anchor='w')
        self._aplicar_menu()
        if self.pages.get('inicio') is not None:
            self.root.after_idle(lambda: self._reorganizar_inicio(
                SimpleNamespace(width=self.pages['inicio'].winfo_width())))

    def _aplicar_menu(self):
        largura = self.root.winfo_width()
        try:
            largura_solicitada = int(str(self.root.geometry()).split('+', 1)[0].split('x', 1)[0])
            largura = largura_solicitada
        except (TypeError, ValueError, IndexError):
            pass
        estreita = 1 < largura < 1400
        recolher = self.menu_pref if self.menu_pref is not None else estreita
        if recolher != self.menu.recolhido:
            self.menu.recolher(recolher)

    def alternar_menu(self):
        self.menu_pref = not self.menu.recolhido
        self._aplicar_menu()

    def alternar_tela_cheia(self, valor=None):
        self.tela_cheia = (not self.tela_cheia) if valor is None else bool(valor)
        try:
            self.root.attributes('-fullscreen', self.tela_cheia)
        except tk.TclError:
            self.tela_cheia = False

    def show(self, key):
        if key not in self.pages:
            raise ValueError('Área de etiquetas não reconhecida.')
        if self.shown is not None and self.shown != key:
            self.pages[self.shown].pack_forget()
        self.pages[key].pack(fill='both', expand=True)
        self.shown = key
        self.menu.marcar(key)
        self.activate(key)

    def activate(self, key):
        if key in self.loading:
            return
        if key in AREAS and key not in self.controllers:
            if not self._abrir_area(key):
                return
        self.active = key
        if key == 'inicio':
            self._atualizar_inicio()
        self.title.configure(text=PAGINAS[key])
        self.subtitle.configure(text=SUBTITULOS[key])
        self.botao_ajuda.configure(text='Ajuda desta área' if key in AREAS else 'Leia primeiro')
        self.root.title(f'FarmaLÍDER | {PAGINAS[key]} | Central de etiquetas v{VERSION}')

    def _abrir_area(self, key):
        page = self.pages[key]
        self.loading.add(key)
        aviso = tk.Label(page, text=f'Abrindo {AREAS[key]}…', background=BG, foreground=MUTED, font=('Segoe UI', 12))
        aviso.place(relx=0.5, rely=0.45, anchor='center')
        self.status.definir(f'Abrindo {AREAS[key]}…', True)
        self.root.update_idletasks()
        before = set(self.root.tk.call('after', 'info'))
        try:
            if key == 'vacinas':
                import etiquetas_vacinas_zt231 as vacinas
                _, controller = vacinas.start_gui(run_loop=False, parent=page, on_close=self.close)
            else:
                from Encanta_Cliente.app.interface import Aplicativo as EncantaCliente
                self.encanta_scroll = ScrollArea(page)
                self.encanta_scroll.pack(fill='both', expand=True)
                controller = EncantaCliente(self.encanta_scroll.inner, embedded=True, on_close=self.close)
            self.controllers[key] = controller
            self.status.definir('Pronto')
            return True
        except Exception:
            for task in set(self.root.tk.call('after', 'info')) - before:
                self.root.tk.call('after', 'cancel', task)
            for child in page.winfo_children():
                child.destroy()
            error = traceback.format_exc()
            logging.error('Não foi possível abrir %s\n%s', AREAS[key], error)
            ttk.Label(page, text='Não foi possível abrir esta área.\nExecute ABRIR.bat e tente novamente.',
                      padding=20, wraplength=500).pack(anchor='w')
            ttk.Button(page, text='Tentar novamente', command=lambda: self.retry(key)).pack(anchor='w', padx=20)
            self.status.definir(f'Não foi possível abrir {AREAS[key]}', False)
            messagebox.showerror(AREAS[key], str(sys.exc_info()[1]), parent=self.root)
            return False
        finally:
            self.loading.discard(key)
            if aviso.winfo_exists():
                aviso.destroy()

    def retry(self, key):
        for child in self.pages[key].winfo_children():
            child.destroy()
        self.activate(key)

    def _acompanhar(self):
        if self.closed:
            return
        ocupadas = [AREAS[key] for key, app in self.controllers.items() if getattr(app, 'busy', False)]
        if ocupadas:
            self.status.definir('Operação em andamento: ' + ', '.join(ocupadas), True)
        elif self.ocupado_antes:
            self.status.definir('Pronto')
        self.ocupado_antes = bool(ocupadas)
        try:
            self._observar()
        except Exception:
            logging.exception('Falha ao acompanhar as áreas')
        self.root.after(500, self._acompanhar)

    def _observar(self):
        """Avisa quando uma planilha é carregada ou um lote fica pronto e guarda os recentes."""
        for area, atributo, lista in (('vacinas', 'source', 'records'), ('encanta', 'last_path', 'produtos')):
            controlador = self.controllers.get(area)
            caminho = getattr(controlador, atributo, '')
            if not caminho or self.fontes_vistas.get(area) == caminho:
                continue
            primeira = area not in self.fontes_vistas and area == 'vacinas'
            self.fontes_vistas[area] = caminho
            if Path(caminho).is_file() and Path(caminho).suffix.lower() != '.json':
                self.recentes = [{'area': area, 'caminho': str(caminho)}] + [
                    r for r in self.recentes if (r['area'], r['caminho']) != (area, str(caminho))]
                del self.recentes[5:]
                if not primeira:
                    self.avisar(f'{AREAS[area]}: {len(getattr(controlador, lista))} itens de {Path(caminho).name}')
        encanta = self.controllers.get('encanta')
        lote = sum(item[3] for item in getattr(encanta, 'labels', [])) if not getattr(encanta, 'busy', False) else 0
        if lote and lote != self.lote_visto:
            self.avisar(f'{lote} etiquetas prontas para imprimir')
        self.lote_visto = lote
        if self.shown == 'inicio':
            self._atualizar_inicio()

    def avisar(self, texto, tipo='ok'):
        try:
            from interface_extras import aviso
            aviso(self.root, texto, tipo)
        except Exception:
            logging.exception('Não foi possível mostrar o aviso')

    # ------------------------------------------------------- busca e recentes
    def na_area(self, area, metodo, *args):
        """Abre a área e chama uma ação do próprio controlador dela."""
        self.show(area)
        controlador = self.controllers.get(area)
        if controlador is not None:
            self.root.after(250, lambda: getattr(controlador, metodo)(*args))

    def abrir_recente(self, item):
        if not Path(item['caminho']).is_file():
            self.recentes = [r for r in self.recentes if r != item]
            self.avisar('Arquivo não encontrado; removido dos recentes.', 'alerta')
            self._atualizar_inicio()
            return
        self.na_area(item['area'], 'open_workbook' if item['area'] == 'vacinas' else '_import_path', item['caminho'])

    def focar_busca(self):
        controlador = self.controllers.get(self.shown)
        campo = getattr(controlador, 'search_entry', None)
        if campo is None:
            self.abrir_paleta()
        else:
            if self.shown == 'vacinas':
                controlador.tabs.select(0)
            campo.focus_set()
            campo.select_range(0, 'end')
        return 'break'

    def acoes(self):
        """Lista (nome, função) usada pela busca de ações."""
        def area(nome, metodo, *args):
            return lambda: self.na_area(nome, metodo, *args)
        itens = [(f'Ir para {PAGINAS[k]}', lambda k=k: self.show(k)) for k in PAGINAS]
        itens += [
            ('Vacinas: abrir planilha', area('vacinas', 'open_workbook')),
            ('Vacinas: nova etiqueta', area('vacinas', 'new_record')),
            ('Vacinas: prévia do lote', area('vacinas', 'preview_job')),
            ('Vacinas: salvar preenchimento', area('vacinas', 'save_session')),
            ('Vacinas: abrir preenchimento', area('vacinas', 'open_session')),
            ('Vacinas: exportar ZPL', area('vacinas', 'save_zpl')),
            ('Vacinas: imprimir lote marcado', area('vacinas', 'print_job')),
            ('Encanta Cliente: importar planilha', area('encanta', '_import_dialog')),
            ('Encanta Cliente: gerar etiquetas', area('encanta', '_generate')),
            ('Encanta Cliente: marcar todos os produtos', area('encanta', '_mark_all', True)),
            ('Encanta Cliente: desmarcar todos', area('encanta', '_mark_all', False)),
            ('Encanta Cliente: ajustes de impressão', area('encanta', '_settings')),
            ('Recolher ou expandir o menu lateral', self.alternar_menu),
            ('Tela cheia', self.alternar_tela_cheia),
            ('Ajuda desta área', self.abrir_ajuda),
            ('Sobre a Central de etiquetas', self.sobre),
        ]
        vacinas = self.controllers.get('vacinas')
        for r in getattr(vacinas, 'records', []):
            if r.nome:
                itens.append((f'Vacina · {r.nome} · linha {r.linha}', lambda i=r.id: self._ir_vacina(i)))
        encanta = self.controllers.get('encanta')
        for i, p in enumerate(getattr(encanta, 'produtos', [])):
            itens.append((f'Produto · {p.descricao} · {p.codigo}', lambda i=i: self._ir_produto(i)))
        return itens

    def _ir_vacina(self, record_id):
        self.show('vacinas')
        app = self.controllers['vacinas']
        app.tabs.select(0)
        app.limpar_filtros()
        if app.tree.exists(record_id):
            app.tree.selection_set(record_id)
            app.tree.see(record_id)

    def _ir_produto(self, indice):
        self.show('encanta')
        app = self.controllers['encanta']
        app.limpar_filtros()
        if app.tree.exists(str(indice)):
            app.tree.selection_set(str(indice))
            app.tree.see(str(indice))

    def abrir_paleta(self):
        anterior = getattr(self, 'paleta', None)
        if anterior is not None and anterior.winfo_exists():
            anterior.destroy()
        from interface_extras import Paleta
        self.paleta = Paleta(self.root, self.acoes())
        return 'break'

    # ------------------------------------------------------------------- ajuda
    def _pasta_dados(self):
        for pasta in (VACINAS_DATA, ENCANTA_DATA, DATA_DIR):
            if pasta.exists():
                return pasta
        return DATA_DIR

    def abrir_ajuda(self, key=None):
        abrir_arquivo(AJUDAS.get(key or self.active or 'inicio', AJUDAS['inicio']), self.root)

    def sobre(self):
        f = self.f
        janela = tk.Toplevel(self.root)
        janela.title('Sobre a Central de etiquetas')
        janela.configure(background='white')
        janela.transient(self.root)
        janela.resizable(False, False)
        corpo = tk.Frame(janela, background='white')
        corpo.pack(padx=int(30 * f), pady=int(24 * f))
        try:
            import icones
            from PIL import ImageTk
            self.imagens['sobre'] = ImageTk.PhotoImage(icones.icone_aplicativo(int(72 * f)), master=janela)
            tk.Label(corpo, image=self.imagens['sobre'], background='white').pack()
        except Exception:
            pass
        tk.Label(corpo, text='Central de etiquetas', background='white', foreground=INK, font=('Segoe UI', 16, 'bold')).pack(pady=(10, 0))
        tk.Label(corpo, text=f'FarmaLÍDER · versão {VERSION}', background='white', foreground=MUTED, font=('Segoe UI', 10)).pack()
        tk.Label(corpo, text='Vacinas e Encanta Cliente na mesma janela.\nZebra ZT231 · 203 dpi.', background='white',
                 foreground=INK, font=('Segoe UI', 10), justify='center').pack(pady=(14, 8))
        tk.Label(corpo, text=f'Dados salvos em:\n{DATA_DIR}', background='white', foreground=MUTED, font=('Segoe UI', 8),
                 justify='center').pack(pady=(0, 14))
        botoes = tk.Frame(corpo, background='white')
        botoes.pack()
        ttk.Button(botoes, text='Abrir pasta dos dados', command=lambda: abrir_arquivo(self._pasta_dados(), janela)).pack(side='left', padx=4)
        ttk.Button(botoes, text='Fechar', style='Primary.TButton', command=janela.destroy).pack(side='left', padx=4)
        janela.bind('<Escape>', lambda _: janela.destroy())
        janela.update_idletasks()
        x = self.root.winfo_rootx() + max(0, (self.root.winfo_width() - janela.winfo_width()) // 2)
        y = self.root.winfo_rooty() + max(0, (self.root.winfo_height() - janela.winfo_height()) // 3)
        janela.geometry(f'+{x}+{y}')
        janela.grab_set()
        janela.focus_set()

    # ---------------------------------------------------------- salvar e fechar
    def save(self):
        if 'vacinas' in self.controllers:
            app = self.controllers['vacinas']
            app.store_editor()
            app.sync_config()
            app.autosave()
        if 'encanta' in self.controllers:
            self.controllers['encanta']._save_prefs()
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        dados = {'ultima_aba': self.active, 'versao': VERSION, 'menu_recolhido': self.menu_pref,
                 'recentes': self.recentes}
        try:
            maximizada = self.root.state() == 'zoomed'
            dados['maximizada'] = maximizada
            if not maximizada and not self.tela_cheia:
                dados['geometria'] = self.root.geometry()
            elif self.prefs.get('geometria'):
                dados['geometria'] = self.prefs['geometria']
        except tk.TclError:
            pass
        temporary = PREFS.with_suffix('.tmp')
        temporary.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding='utf-8')
        temporary.replace(PREFS)

    def close(self):
        busy = [AREAS[key] for key, app in self.controllers.items() if app.busy]
        if busy:
            messagebox.showinfo('Operação em andamento', 'Aguarde a operação terminar em ' + ', '.join(busy) + ' antes de fechar.', parent=self.root)
            return
        try:
            self.save()
        except Exception as exc:
            messagebox.showerror('Salvar antes de fechar', f'Não foi possível salvar: {exc}\n\nCorrija o campo informado ou salve o preenchimento antes de fechar.', parent=self.root)
            return
        self.closed = True
        for task in self.root.tk.call('after', 'info'):
            # Os callbacks pertencem também aos Frames das duas áreas. O Tcl
            # cancela o agendamento; cada widget remove o próprio comando ao
            # ser destruído, evitando removê-lo duas vezes pela janela principal.
            self.root.tk.call('after', 'cancel', task)
        self.root.destroy()

    def callback_error(self, cls, value, tb):
        logging.error('Erro na central de etiquetas', exc_info=(cls, value, tb))
        messagebox.showerror('Central de etiquetas', str(value), parent=self.root)


def main():
    try:
        ausentes = modulos_ausentes()
        if ausentes:
            oferecer_instalacao(ausentes)
            return
        ENCANTA_DATA.mkdir(parents=True, exist_ok=True)
        logging.basicConfig(filename=ENCANTA_DATA / 'encanta_cliente.log', level=logging.INFO,
                            format='%(asctime)s %(levelname)s %(message)s', encoding='utf-8')
        if os.name == 'nt':
            try:
                import ctypes
                ctypes.windll.shcore.SetProcessDpiAwareness(1)
                # Agrupa a janela na barra de tarefas com o ícone próprio, não o do Python.
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('FarmaLider.CentralEtiquetas')
            except (AttributeError, OSError):
                pass
        root = tk.Tk()
        root.withdraw()
        abertura = None
        try:
            from PIL import ImageTk
            import icones
            f = escala_da_tela(root)
            logo = ImageTk.PhotoImage(icones.logo_branca(LOGO, int(220 * f)), master=root)
            abertura = Abertura(root, logo=logo, f=f)
        except Exception:
            logging.exception('Tela de abertura indisponível')
        try:
            app = CentralEtiquetas(root, abertura=abertura)
        finally:
            if abertura is not None:
                abertura.destroy()
        app.mostrar()
        root.mainloop()
    except Exception:
        error = traceback.format_exc()
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        path = DATA_DIR / 'erro_inicio.txt'
        path.write_text(error, encoding='utf-8')
        if os.name == 'nt':
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, f'Não foi possível iniciar.\nExecute ABRIR.bat.\n\nDetalhes: {path}', 'Central de etiquetas', 0x10)
        else:
            print(error, file=sys.stderr)
        raise SystemExit(1)


if __name__ == '__main__':
    main()
