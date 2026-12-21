"""Janela principal (menu lateral, navegação, preferências). Requer uma tela gráfica; sem ela, os testes são ignorados."""
import json
import sys
import tempfile
import tkinter as tk
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import patch

RAIZ = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(RAIZ))
import central_etiquetas as central


class GeometriaESaudacaoTests(unittest.TestCase):
    def test_geometria_salva_so_vale_se_a_janela_ficar_visivel(self):
        tela = (1920, 1080)
        self.assertEqual(central.geometria_valida('1200x800+100+50', tela), '1200x800+100+50')
        self.assertIsNone(central.geometria_valida('1200x800+3000+50', tela))   # monitor que não existe mais
        self.assertIsNone(central.geometria_valida('300x200+10+10', tela))      # pequena demais
        self.assertIsNone(central.geometria_valida('texto qualquer', tela))
        self.assertIsNone(central.geometria_valida(None, tela))

    def test_saudacao_muda_com_o_horario(self):
        self.assertEqual(central.saudacao(datetime(2026, 1, 1, 8)), 'Bom dia')
        self.assertEqual(central.saudacao(datetime(2026, 1, 1, 15)), 'Boa tarde')
        self.assertEqual(central.saudacao(datetime(2026, 1, 1, 21)), 'Boa noite')
        self.assertEqual(central.saudacao(datetime(2026, 1, 1, 2)), 'Boa noite')


class ModulosTests(unittest.TestCase):
    def test_detecta_modulo_ausente_pelo_nome_do_pacote(self):
        import importlib.util
        real = importlib.util.find_spec
        with patch.object(importlib.util, 'find_spec', lambda nome, *a: None if nome == 'PIL' else real(nome, *a)):
            self.assertEqual(central.modulos_ausentes(), ['Pillow'])

    def test_main_nao_abre_a_janela_quando_falta_modulo_e_oferece_instalar(self):
        with patch.object(central, 'modulos_ausentes', return_value=['xlrd']), \
                patch.object(central, 'oferecer_instalacao') as oferecer, \
                patch.object(central.tk, 'Tk') as janela:
            central.main()
        oferecer.assert_called_once_with(['xlrd'])
        janela.assert_not_called()


class JanelaTests(unittest.TestCase):
    def setUp(self):
        try:
            self.root = tk.Tk()
        except tk.TclError:
            self.skipTest('Requer uma tela grafica para conferir a interface')
        self.pasta = tempfile.TemporaryDirectory()
        self.prefs = Path(self.pasta.name) / 'preferencias.json'
        self.patches = [patch.object(central, 'PREFS', self.prefs), patch.object(central, 'DATA_DIR', Path(self.pasta.name))]
        for item in self.patches:
            item.start()

    def tearDown(self):
        for item in self.patches:
            item.stop()
        for janela in getattr(self, 'janelas', []) + [getattr(self, 'root', None)]:
            if janela is not None:
                self.fechar(janela)
        if hasattr(self, 'pasta'):
            self.pasta.cleanup()

    @staticmethod
    def fechar(janela):
        # Como a própria central: o Tcl cancela os agendamentos e cada widget remove o seu comando.
        for tarefa in janela.tk.call('after', 'info'):
            janela.tk.call('after', 'cancel', tarefa)
        janela.destroy()

    def abrir(self, raiz=None, **kwargs):
        raiz = raiz or self.root
        app = central.CentralEtiquetas(raiz, **kwargs)
        raiz.update()
        return app

    def test_abre_no_inicio_sem_carregar_as_areas(self):
        app = self.abrir(restore=False)
        self.assertEqual(app.active, 'inicio')
        self.assertEqual(app.controllers, {})
        self.assertTrue(app.pages['inicio'].winfo_ismapped())
        self.assertTrue(app.menu.itens['inicio'].ativo)

    def test_area_carrega_uma_vez_e_so_a_pagina_atual_fica_visivel(self):
        app = self.abrir(restore=False)
        app.show('encanta')
        self.root.update()
        primeiro = app.controllers['encanta']
        app.show('inicio')
        app.show('encanta')
        self.root.update()
        self.assertIs(app.controllers['encanta'], primeiro)
        self.assertTrue(app.pages['encanta'].winfo_ismapped())
        self.assertFalse(app.pages['inicio'].winfo_ismapped())
        self.assertEqual(app.title.cget('text'), 'Encanta Cliente')
        self.assertTrue(app.menu.itens['encanta'].ativo)
        self.assertFalse(app.menu.itens['inicio'].ativo)

    def test_area_desconhecida_e_recusada(self):
        app = self.abrir(restore=False)
        with self.assertRaises(ValueError):
            app.show('inexistente')

    def test_atalhos_de_teclado_trocam_de_pagina(self):
        app = self.abrir(restore=False)
        self.root.focus_force()
        self.root.event_generate('<Control-Key-2>')
        self.root.update()
        self.assertEqual(app.active, 'encanta')
        self.root.event_generate('<Control-Key-0>')
        self.root.update()
        self.assertEqual(app.active, 'inicio')

    def test_menu_lateral_recolhe_e_lembra_a_escolha(self):
        app = self.abrir(restore=False)
        self.root.geometry('1700x900')   # larga: o menu abre expandido por conta própria
        self.root.update()
        self.assertFalse(app.menu.recolhido)
        largo = app.menu.winfo_width()
        app.alternar_menu()
        self.root.update()
        self.assertTrue(app.menu.recolhido)
        self.assertLess(app.menu.winfo_width(), largo)
        self.assertEqual(app.menu_pref, True)
        app.save()
        self.assertEqual(json.loads(self.prefs.read_text(encoding='utf-8'))['menu_recolhido'], True)
        outra = tk.Tk()
        self.janelas = [outra]
        outra.geometry('1700x900')
        novo = self.abrir(raiz=outra)
        self.assertTrue(novo.menu.recolhido)   # lembrou a escolha mesmo em janela larga

    def test_reabre_na_ultima_pagina_e_na_mesma_posicao(self):
        app = self.abrir(restore=False)
        app.show('encanta')
        self.root.geometry('1100x700+30+40')
        self.root.update()
        app.save()
        salvo = json.loads(self.prefs.read_text(encoding='utf-8'))
        self.assertEqual(salvo['ultima_aba'], 'encanta')
        self.assertTrue(salvo['geometria'].startswith('1100x700'))
        self.assertEqual(central.preferencias()['ultima_aba'], 'encanta')

    def test_nao_fecha_com_operacao_em_andamento(self):
        app = self.abrir(restore=False)
        ocupada = type('Falsa', (), {'busy': True})()
        app.controllers['vacinas'] = ocupada
        with patch.object(central.messagebox, 'showinfo') as aviso:
            app.close()
        aviso.assert_called_once()
        self.assertFalse(app.closed)
        self.assertTrue(self.root.winfo_exists())
        app.controllers.clear()

    def test_barra_de_status_mostra_operacao_em_andamento(self):
        app = self.abrir(restore=False)
        app.controllers['vacinas'] = type('Falsa', (), {'busy': True})()
        app._acompanhar()
        self.assertIn('Vacinas', app.status.mensagem.cget('text'))
        app.controllers['vacinas'].busy = False
        app._acompanhar()
        self.assertEqual(app.status.mensagem.cget('text'), 'Pronto')
        app.controllers.clear()

    def test_tela_inicial_empilha_os_cartoes_em_janela_estreita(self):
        app = self.abrir(restore=False)
        self.root.geometry('760x620')
        self.root.update()
        linhas = {chave: cartao.grid_info()['row'] for chave, cartao in app.cartoes.items()}
        self.assertNotEqual(linhas['vacinas'], linhas['encanta'])
        self.root.geometry('1500x800')
        self.root.update()
        linhas = {chave: cartao.grid_info()['row'] for chave, cartao in app.cartoes.items()}
        self.assertEqual(linhas['vacinas'], linhas['encanta'])


if __name__ == '__main__':
    unittest.main()
