import sys
import tkinter as tk
import unittest
from pathlib import Path
from tkinter import ttk
from unittest.mock import patch

BASE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE))
from app.interface import Aplicativo
from app.dados import importar
from app.etiquetas import renderizar


def descendants(widget):
    for child in widget.winfo_children():
        yield child
        yield from descendants(child)


class InterfaceTests(unittest.TestCase):
    def setUp(self):
        try:
            self.root = tk.Tk()
        except tk.TclError:
            self.skipTest('Requer uma tela grafica para conferir a interface')
        with patch('app.interface.preferencias', return_value={}):
            self.app = Aplicativo(self.root)
        self.root.update_idletasks()
        self.produto = importar(BASE / 'planilhas' / 'ISDIN_OUTUBRO_ORIGINAL.xlsx').produtos[0]

    def tearDown(self):
        if hasattr(self, 'root'):
            for callback in self.root.tk.call('after', 'info'):
                self.root.after_cancel(callback)
            self.root.destroy()

    def ready(self):
        self.app.produtos = [self.produto]
        self.app.labels_config = self.app._get_config()
        self.app.labels = [(0, self.produto, renderizar(self.produto, self.app.labels_config), 1)]
        self.app._update_controls()

    def visible(self, widget):
        self.root.update_idletasks()
        self.assertTrue(widget.winfo_viewable())
        self.assertGreater(widget.winfo_width(), 30)
        self.assertGreater(widget.winfo_height(), 20)
        self.assertGreaterEqual(widget.winfo_rooty(), self.root.winfo_rooty())
        self.assertLessEqual(widget.winfo_rooty() + widget.winfo_height(), self.root.winfo_rooty() + self.root.winfo_height())

    def options(self, interact):
        errors = []
        def callback():
            try:
                interact()
            except BaseException as exc:
                errors.append(exc)
                for win in self.root.winfo_children():
                    if isinstance(win, tk.Toplevel):
                        win.destroy()
        self.root.after(10, callback)
        result = self.app._print_options(True, self.app.labels)
        if errors:
            raise errors[0]
        return result

    def test_botao_no_topo_visivel_em_janelas_menores(self):
        self.ready()
        for scale, geometry in ((1.333, '1000x650'), (2.0, '1100x700'), (2.0, '900x580')):
            self.root.tk.call('tk', 'scaling', scale)
            self.root.geometry(geometry)
            self.visible(self.app.print_button)
            self.visible(self.app.test_button)
            self.assertFalse(self.app.print_button.instate(['disabled']))

    def test_medida_padrao_e_troca_de_tamanho_invalidam_lote(self):
        self.ready()
        self.assertEqual(self.app.labels_config.tamanho, (960, 480))
        self.app.size_choice.set('5,5 × 3,5 cm')
        self.app._choose_size()
        self.assertEqual(self.app._get_config().tamanho, (440, 280))
        self.assertEqual(self.app.labels, [])
        self.assertTrue(self.app.print_button.instate(['disabled']))
        self.app.width_cm.set('8,5')
        self.assertEqual(self.app.size_choice.get(), 'Personalizado')
        self.assertEqual(self.app._get_config().largura_mm, 85)

    def test_sem_impressora_orienta_sem_enviar(self):
        self.ready()
        with patch('app.interface.messagebox.showinfo') as info, patch('app.interface.WindowsPrinter') as printer:
            self.app.print_button.invoke()
        self.assertIn('Selecione a impressora', info.call_args.args[1])
        printer.assert_not_called()

    def test_dialogo_reduz_tamanho_e_arte_antes_de_imprimir(self):
        self.ready()
        def interact():
            win = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
            widgets = list(descendants(win))
            sizes = next(w for w in widgets if isinstance(w, ttk.Combobox) and '5,5 × 3,5 cm' in w.cget('values'))
            sizes.set('5,5 × 3,5 cm')
            sizes.event_generate('<<ComboboxSelected>>')
            scale = next(w for w in widgets if isinstance(w, ttk.Spinbox))
            win.setvar(str(scale.cget('textvariable')), '80')
            confirm = next(w for w in widgets if isinstance(w, ttk.Button) and w.cget('text') == 'Imprimir 1 etiqueta')
            self.root.update_idletasks()
            self.assertTrue(confirm.winfo_viewable())
            self.assertLessEqual(confirm.winfo_rooty() + confirm.winfo_height(), win.winfo_rooty() + win.winfo_height())
            self.assertFalse(confirm.instate(['disabled']))
            confirm.invoke()
        config, _, angle = self.options(interact)
        self.assertEqual((config.largura_mm, config.altura_mm, config.escala_percentual, angle), (55, 35, 80, 0))

    def test_dialogo_nao_imprime_dimensoes_que_nao_cabem(self):
        self.ready()
        def interact():
            win = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
            widgets = list(descendants(win))
            entries = [w for w in widgets if type(w) is ttk.Entry]
            win.setvar(str(entries[0].cget('textvariable')), '12')
            win.setvar(str(entries[1].cget('textvariable')), '12')
            confirm = next(w for w in widgets if isinstance(w, ttk.Button) and w.cget('text') == 'Imprimir 1 etiqueta')
            self.assertTrue(confirm.instate(['disabled']))
            next(w for w in widgets if isinstance(w, ttk.Button) and w.cget('text') == 'Cancelar').invoke()
        self.assertIsNone(self.options(interact))


if __name__ == '__main__':
    unittest.main()
