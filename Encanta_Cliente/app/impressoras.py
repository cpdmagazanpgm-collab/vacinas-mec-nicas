"""Windows Spooler (RAW/ZPL) e driver GDI, com assinaturas para Windows 64 bits."""
from __future__ import annotations

import ctypes
import os
from ctypes import wintypes as W

from PIL import Image

from .etiquetas import para_zpl, ConfigEtiqueta, LARGURA_MM, ALTURA_MM


def girar_imagem(image, rotacao):
    if rotacao not in (0, 90, 180, 270):
        raise ErroImpressao('Rotação inválida. Use 0°, 90°, 180° ou 270°.')
    if rotacao == 0:
        return image
    orientation = {90: Image.Transpose.ROTATE_90, 180: Image.Transpose.ROTATE_180, 270: Image.Transpose.ROTATE_270}[rotacao]
    return image.transpose(orientation)


class ErroImpressao(RuntimeError):
    pass


class INFO4(ctypes.Structure):
    _fields_ = [('pPrinterName', W.LPWSTR), ('pServerName', W.LPWSTR), ('Attributes', W.DWORD)]


class DOC1(ctypes.Structure):
    _fields_ = [('pDocName', W.LPWSTR), ('pOutputFile', W.LPWSTR), ('pDatatype', W.LPWSTR)]


class DOCINFO(ctypes.Structure):
    _fields_ = [('cbSize', ctypes.c_int), ('lpszDocName', W.LPCWSTR), ('lpszOutput', W.LPCWSTR),
                ('lpszDatatype', W.LPCWSTR), ('fwType', W.DWORD)]


class DEVMODE(ctypes.Structure):
    _fields_ = [('dmDeviceName', W.WCHAR * 32), ('dmSpecVersion', W.WORD), ('dmDriverVersion', W.WORD),
                ('dmSize', W.WORD), ('dmDriverExtra', W.WORD), ('dmFields', W.DWORD),
                ('dmOrientation', W.SHORT), ('dmPaperSize', W.SHORT), ('dmPaperLength', W.SHORT),
                ('dmPaperWidth', W.SHORT), ('dmScale', W.SHORT), ('dmCopies', W.SHORT),
                ('dmDefaultSource', W.SHORT), ('dmPrintQuality', W.SHORT), ('dmColor', W.SHORT),
                ('dmDuplex', W.SHORT), ('dmYResolution', W.SHORT), ('dmTTOption', W.SHORT),
                ('dmCollate', W.SHORT), ('dmFormName', W.WCHAR * 32), ('dmLogPixels', W.WORD),
                ('dmBitsPerPel', W.DWORD), ('dmPelsWidth', W.DWORD), ('dmPelsHeight', W.DWORD),
                ('dmDisplayFlags', W.DWORD), ('dmDisplayFrequency', W.DWORD), ('dmICMMethod', W.DWORD),
                ('dmICMIntent', W.DWORD), ('dmMediaType', W.DWORD), ('dmDitherType', W.DWORD),
                ('dmReserved1', W.DWORD), ('dmReserved2', W.DWORD),
                ('dmPanningWidth', W.DWORD), ('dmPanningHeight', W.DWORD)]


class WindowsPrinter:
    def __init__(self):
        if os.name != 'nt':
            raise ErroImpressao('Impressão direta disponível no Windows 10/11. As prévias e o ZPL podem ser gerados neste sistema.')
        self.spool = ctypes.WinDLL('winspool.drv', use_last_error=True)
        self.gdi = ctypes.WinDLL('gdi32', use_last_error=True)
        self._bind(self.spool, 'EnumPrintersW', [W.DWORD, W.LPWSTR, W.DWORD, W.LPVOID, W.DWORD,
                    ctypes.POINTER(W.DWORD), ctypes.POINTER(W.DWORD)], W.BOOL)
        self._bind(self.spool, 'GetDefaultPrinterW', [W.LPWSTR, ctypes.POINTER(W.DWORD)], W.BOOL)
        self._bind(self.spool, 'OpenPrinterW', [W.LPWSTR, ctypes.POINTER(W.HANDLE), W.LPVOID], W.BOOL)
        self._bind(self.spool, 'ClosePrinter', [W.HANDLE], W.BOOL)
        self._bind(self.spool, 'StartDocPrinterW', [W.HANDLE, W.DWORD, W.LPVOID], W.DWORD)
        self._bind(self.spool, 'StartPagePrinter', [W.HANDLE], W.BOOL)
        self._bind(self.spool, 'WritePrinter', [W.HANDLE, W.LPVOID, W.DWORD, ctypes.POINTER(W.DWORD)], W.BOOL)
        self._bind(self.spool, 'EndPagePrinter', [W.HANDLE], W.BOOL)
        self._bind(self.spool, 'EndDocPrinter', [W.HANDLE], W.BOOL)
        self._bind(self.spool, 'AbortPrinter', [W.HANDLE], W.BOOL)
        self._bind(self.spool, 'DocumentPropertiesW', [W.HWND, W.HANDLE, W.LPWSTR, W.LPVOID, W.LPVOID, W.DWORD], W.LONG)
        self._bind(self.gdi, 'CreateDCW', [W.LPCWSTR, W.LPCWSTR, W.LPCWSTR, W.LPVOID], W.HDC)
        self._bind(self.gdi, 'DeleteDC', [W.HDC], W.BOOL)
        self._bind(self.gdi, 'GetDeviceCaps', [W.HDC, ctypes.c_int], ctypes.c_int)
        self._bind(self.gdi, 'StartDocW', [W.HDC, ctypes.POINTER(DOCINFO)], ctypes.c_int)
        for name in ('StartPage', 'EndPage', 'EndDoc', 'AbortDoc'):
            self._bind(self.gdi, name, [W.HDC], ctypes.c_int)
        self._bind(self.gdi, 'SetStretchBltMode', [W.HDC, ctypes.c_int], ctypes.c_int)

    @staticmethod
    def _bind(lib, name, args, result):
        function = getattr(lib, name)
        function.argtypes, function.restype = args, result

    @staticmethod
    def _error(action):
        code = ctypes.get_last_error()
        detail = ctypes.FormatError(code).strip() if code else 'O Windows recusou a operação.'
        return ErroImpressao(f'{action}: {detail} (código {code}). Verifique a fila, o driver e a conexão da impressora.')

    def listar(self):
        needed, returned = W.DWORD(), W.DWORD()
        flags = 2 | 4  # LOCAL e CONNECTIONS; nível 4 evita consultas lentas ao servidor.
        ok = self.spool.EnumPrintersW(flags, None, 4, None, 0, ctypes.byref(needed), ctypes.byref(returned))
        if not needed.value:
            if not ok and ctypes.get_last_error() not in (0, 122):
                raise self._error('Listar impressoras')
            return [], ''
        for _ in range(3):
            buf = ctypes.create_string_buffer(needed.value)
            ok = self.spool.EnumPrintersW(flags, None, 4, buf, len(buf), ctypes.byref(needed), ctypes.byref(returned))
            if ok:
                break
            if ctypes.get_last_error() != 122:
                raise self._error('Listar impressoras')
        if not ok:
            raise self._error('Atualizar lista de impressoras')
        items = ctypes.cast(buf, ctypes.POINTER(INFO4))
        names = sorted({items[i].pPrinterName for i in range(returned.value) if items[i].pPrinterName}, key=str.casefold)
        size = W.DWORD()
        self.spool.GetDefaultPrinterW(None, ctypes.byref(size))
        default = ''
        if size.value:
            name_buf = ctypes.create_unicode_buffer(size.value)
            if self.spool.GetDefaultPrinterW(name_buf, ctypes.byref(size)):
                default = name_buf.value
        return names, default

    def resolucao(self, name):
        dc = self.gdi.CreateDCW('WINSPOOL', name, None, None)
        if not dc:
            return None
        try:
            value = self.gdi.GetDeviceCaps(dc, 88)
            return 300 if 280 <= value <= 320 else 203 if 190 <= value <= 220 else None
        finally:
            self.gdi.DeleteDC(dc)

    def _open(self, name):
        handle = W.HANDLE()
        if not self.spool.OpenPrinterW(name, ctypes.byref(handle), None):
            raise self._error('Abrir impressora')
        return handle

    def enviar_raw(self, name, chunks, progress=None, cancel=None, titulo='Encanta Cliente - etiquetas'):
        handle = self._open(name)
        started = False
        try:
            doc = DOC1(titulo, None, 'RAW')
            job = self.spool.StartDocPrinterW(handle, 1, ctypes.byref(doc))
            if not job:
                raise self._error('Iniciar impressão')
            started = True
            if not self.spool.StartPagePrinter(handle):
                raise self._error('Iniciar envio à impressora')
            for index, payload in enumerate(chunks, 1):
                if cancel is not None and cancel.is_set():
                    raise ErroImpressao('Envio interrompido. Algumas etiquetas podem já ter sido impressas. Confira a fila antes de reenviar.')
                for offset in range(0, len(payload), 65536):
                    part = payload[offset:offset + 65536]
                    position = 0
                    while position < len(part):
                        remaining = part[position:]
                        buf = ctypes.create_string_buffer(remaining)
                        written = W.DWORD()
                        if not self.spool.WritePrinter(handle, buf, len(remaining), ctypes.byref(written)):
                            raise self._error('Enviar etiquetas')
                        if not written.value:
                            raise ErroImpressao('O Windows não recebeu os dados. Confira a fila antes de repetir o envio.')
                        position += written.value
                if progress:
                    progress(index)
            if not self.spool.EndPagePrinter(handle):
                raise self._error('Finalizar página')
            if not self.spool.EndDocPrinter(handle):
                raise self._error('Finalizar envio')
            started = False
            return job
        except Exception:
            if started:
                self.spool.AbortPrinter(handle)
            raise
        finally:
            self.spool.ClosePrinter(handle)

    def enviar_zpl(self, name, labels, progress=None, cancel=None, midia='Configurada na impressora', rotacao=90):
        if rotacao not in (0, 90, 180, 270):
            raise ErroImpressao('Rotação de impressão inválida.')
        chunks = (para_zpl(girar_imagem(image, rotacao), copies, midia) for image, copies in labels)
        return self.enviar_raw(name, chunks, progress, cancel)

    def _devmode(self, handle, name, tamanho_rolo=(ALTURA_MM, LARGURA_MM)):
        size = self.spool.DocumentPropertiesW(None, handle, name, None, None, 0)
        if size < ctypes.sizeof(DEVMODE):
            raise self._error('Ler formato do papel')
        buf = ctypes.create_string_buffer(size)
        if self.spool.DocumentPropertiesW(None, handle, name, buf, None, 2) != 1:
            raise self._error('Ler configuração do driver')
        devmode = ctypes.cast(buf, ctypes.POINTER(DEVMODE)).contents
        width, height = tamanho_rolo
        devmode.dmFields |= 1 | 2 | 4 | 8 | 0x10 | 0x100
        devmode.dmOrientation = 1
        devmode.dmPaperSize = 256
        devmode.dmPaperWidth = round(width * 10)
        devmode.dmPaperLength = round(height * 10)
        devmode.dmScale = 100
        devmode.dmCopies = 1
        if self.spool.DocumentPropertiesW(None, handle, name, buf, buf, 2 | 8) != 1:
            raise ErroImpressao(f'O driver não aceitou o papel {width:g} × {height:g} mm. Cadastre esse formato nas preferências da impressora.')
        accepted = ctypes.cast(buf, ctypes.POINTER(DEVMODE)).contents
        if accepted.dmFields & 0x10 and accepted.dmScale not in (0, 100):
            raise ErroImpressao('O driver manteve uma escala diferente de 100%. Desative Ajustar à página/Ampliação no driver ou use Zebra ZPL.')
        return buf

    def enviar_driver(self, name, labels, progress=None, cancel=None, rotacao=90, tamanho_mm=(LARGURA_MM, ALTURA_MM)):
        from PIL import ImageWin
        width, height = ConfigEtiqueta(largura_mm=tamanho_mm[0], altura_mm=tamanho_mm[1]).validar().tamanho_rolo(rotacao)
        handle = self._open(name)
        dc = None
        started = False
        try:
            devmode = self._devmode(handle, name, (width, height))
            dc = self.gdi.CreateDCW('WINSPOOL', name, None, devmode)
            if not dc:
                raise self._error('Abrir driver de impressão')
            cap = lambda index: self.gdi.GetDeviceCaps(dc, index)
            dpi_x, dpi_y = cap(88), cap(90)
            if dpi_x <= 0 or dpi_y <= 0:
                raise ErroImpressao('O driver não informou uma resolução válida.')
            page_width, page_height = cap(110) * 25.4 / dpi_x, cap(111) * 25.4 / dpi_y
            if abs(page_width - width) > 1.5 or abs(page_height - height) > 1.5:
                raise ErroImpressao(f'O driver está em {page_width:.1f} × {page_height:.1f} mm. Configure papel {width:g} × {height:g} mm e tente novamente.')
            offset_x, offset_y = cap(112), cap(113)
            right_margin = (cap(110) - offset_x - cap(8)) * 25.4 / dpi_x
            bottom_margin = (cap(111) - offset_y - cap(10)) * 25.4 / dpi_y
            if max(offset_x * 25.4 / dpi_x, offset_y * 25.4 / dpi_y, right_margin, bottom_margin) > 2.5:
                raise ErroImpressao('Margens não imprimíveis maiores que a borda da etiqueta. Use Zebra ZPL ou um driver sem margens.')
            doc = DOCINFO(ctypes.sizeof(DOCINFO), 'Encanta Cliente - etiquetas', None, None, 0)
            job = self.gdi.StartDocW(dc, ctypes.byref(doc))
            if job <= 0:
                raise self._error('Iniciar impressão pelo driver')
            started = True
            self.gdi.SetStretchBltMode(dc, 4)
            target_width, target_height = round(width * dpi_x / 25.4), round(height * dpi_y / 25.4)
            for index, (image, copies) in enumerate(labels, 1):
                rotated = girar_imagem(image, rotacao).convert('RGB')
                dib = ImageWin.Dib(rotated)
                for _ in range(copies):
                    if cancel is not None and cancel.is_set():
                        raise ErroImpressao('Envio interrompido. Confira a fila antes de reenviar.')
                    if self.gdi.StartPage(dc) <= 0:
                        raise self._error('Iniciar etiqueta')
                    dib.draw(dc, (-offset_x, -offset_y, target_width - offset_x, target_height - offset_y))
                    if self.gdi.EndPage(dc) <= 0:
                        raise self._error('Finalizar etiqueta')
                if progress:
                    progress(index)
            if self.gdi.EndDoc(dc) <= 0:
                raise self._error('Finalizar lote')
            started = False
            return job
        except Exception:
            if started and dc:
                self.gdi.AbortDoc(dc)
            raise
        finally:
            if dc:
                self.gdi.DeleteDC(dc)
            self.spool.ClosePrinter(handle)
