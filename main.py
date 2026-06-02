# -*- coding: utf-8 -*-
"""
EXPRESS COLORADO - Cálculo de Consumo e Conferência de OC
Aplicativo Kivy pronto para gerar APK via GitHub Actions/Buildozer.

Funções principais:
- Abrir PDF do analítico pelo seletor de arquivos do Android.
- Gerar relatório de consumo semanal em PDF/XLSX.
- Abrir PDF da Ordem de Compra pelo seletor de arquivos.
- Conferir Consumo Necessário x Ordem de Compra.
- Gerar PDF de itens faltantes, PDF de sobras e Excel de conferência.
- Escolher pasta de destino no Android via SAF (Storage Access Framework).
"""
from __future__ import annotations

import os
import shutil
import threading
import traceback
from datetime import datetime
from pathlib import Path
from typing import Callable, Optional, Dict, List

from kivy.app import App
from kivy.clock import Clock
from kivy.core.window import Window
from kivy.metrics import dp
from kivy.properties import StringProperty, BooleanProperty
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.floatlayout import FloatLayout
from kivy.uix.image import Image
from kivy.uix.label import Label
from kivy.uix.button import Button
from kivy.uix.textinput import TextInput
from kivy.uix.spinner import Spinner
from kivy.uix.scrollview import ScrollView
from kivy.uix.progressbar import ProgressBar
from kivy.uix.popup import Popup
from kivy.utils import platform

from analitico_consumo import executar_geracao_consumo, parse_periodo, ErroAnalitico
from conferencia_oc import executar_conferencia_oc, ErroConferenciaOC

Window.clearcolor = (0.015, 0.035, 0.075, 1)

APP_NAME = "Cálculo de Consumo - Express Colorado"
PRIMARY = (0.03, 0.20, 0.46, 1)
PRIMARY_2 = (0.00, 0.42, 0.85, 1)
GOLD = (1.0, 0.62, 0.00, 1)
DARK = (0.015, 0.035, 0.075, 1)
CARD = (0.03, 0.07, 0.13, 1)
CARD_2 = (0.05, 0.10, 0.18, 1)
WHITE = (0.96, 0.98, 1.0, 1)
MUTED = (0.72, 0.80, 0.90, 1)
SUCCESS = (0.12, 0.72, 0.34, 1)
ERROR = (0.95, 0.22, 0.22, 1)


def resource_path(*parts: str) -> str:
    base = getattr(App.get_running_app(), "root_dir", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, *parts)


def ensure_dir(path: str) -> str:
    os.makedirs(path, exist_ok=True)
    return path


class PremiumButton(Button):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.background_normal = ""
        self.background_down = ""
        self.background_color = kwargs.pop("bg", PRIMARY_2)
        self.color = WHITE
        self.bold = True
        self.font_size = "15sp"
        self.size_hint_y = None
        self.height = dp(54)


class SecondaryButton(PremiumButton):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.background_color = CARD_2


class GoldButton(PremiumButton):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.background_color = GOLD
        self.color = (0.02, 0.04, 0.08, 1)


class Card(BoxLayout):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.orientation = "vertical"
        self.padding = dp(14)
        self.spacing = dp(10)
        self.size_hint_y = None
        self.bind(minimum_height=self.setter("height"))
        self.canvas.before.clear()
        from kivy.graphics import Color, RoundedRectangle
        with self.canvas.before:
            Color(*CARD)
            self._rect = RoundedRectangle(radius=[dp(18)], pos=self.pos, size=self.size)
        self.bind(pos=self._update_rect, size=self._update_rect)

    def _update_rect(self, *args):
        self._rect.pos = self.pos
        self._rect.size = self.size


class TitleLabel(Label):
    def __init__(self, text="", **kwargs):
        super().__init__(text=text, **kwargs)
        self.color = WHITE
        self.bold = True
        self.font_size = "20sp"
        self.halign = "left"
        self.valign = "middle"
        self.size_hint_y = None
        self.height = dp(34)
        self.bind(size=lambda *_: setattr(self, "text_size", self.size))


class SmallLabel(Label):
    def __init__(self, text="", **kwargs):
        super().__init__(text=text, **kwargs)
        self.color = MUTED
        self.font_size = "13sp"
        self.halign = "left"
        self.valign = "top"
        self.size_hint_y = None
        self.bind(width=self._update, texture_size=self._update_height)
        self.text_size = (self.width, None)

    def _update(self, *_):
        self.text_size = (self.width, None)

    def _update_height(self, *_):
        self.height = max(dp(24), self.texture_size[1] + dp(8))


class AndroidSAF:
    REQ_ANALITICO = 701
    REQ_OC = 702
    REQ_FOLDER = 703

    def __init__(self, app):
        self.app = app
        self._callbacks: Dict[int, Callable] = {}
        if platform == "android":
            from android import activity  # type: ignore
            activity.bind(on_activity_result=self._on_activity_result)

    def pick_pdf(self, request_code: int, callback: Callable[[Optional[str]], None]):
        if platform != "android":
            self._pick_pdf_desktop(callback)
            return
        from jnius import autoclass  # type: ignore
        Intent = autoclass("android.content.Intent")
        PythonActivity = autoclass("org.kivy.android.PythonActivity")
        intent = Intent(Intent.ACTION_OPEN_DOCUMENT)
        intent.addCategory(Intent.CATEGORY_OPENABLE)
        intent.setType("application/pdf")
        intent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
        self._callbacks[request_code] = callback
        PythonActivity.mActivity.startActivityForResult(intent, request_code)

    def pick_folder(self, callback: Callable[[Optional[str]], None]):
        if platform != "android":
            self._pick_folder_desktop(callback)
            return
        from jnius import autoclass  # type: ignore
        Intent = autoclass("android.content.Intent")
        PythonActivity = autoclass("org.kivy.android.PythonActivity")
        intent = Intent(Intent.ACTION_OPEN_DOCUMENT_TREE)
        intent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
        intent.addFlags(Intent.FLAG_GRANT_WRITE_URI_PERMISSION)
        intent.addFlags(Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION)
        self._callbacks[self.REQ_FOLDER] = callback
        PythonActivity.mActivity.startActivityForResult(intent, self.REQ_FOLDER)

    def _pick_pdf_desktop(self, callback):
        try:
            from plyer import filechooser
            filechooser.open_file(title="Escolha o PDF", filters=[("PDF", "*.pdf")], on_selection=lambda s: callback(s[0] if s else None))
        except Exception:
            callback(None)

    def _pick_folder_desktop(self, callback):
        try:
            from plyer import filechooser
            if hasattr(filechooser, "choose_dir"):
                filechooser.choose_dir(title="Escolha a pasta de destino", on_selection=lambda s: callback(s[0] if s else None))
            else:
                callback(None)
        except Exception:
            callback(None)

    def _on_activity_result(self, request_code, result_code, intent):
        cb = self._callbacks.pop(request_code, None)
        if not cb:
            return
        if not intent:
            Clock.schedule_once(lambda *_: cb(None), 0)
            return
        try:
            uri = intent.getData()
            if not uri:
                Clock.schedule_once(lambda *_: cb(None), 0)
                return
            if request_code == self.REQ_FOLDER:
                self._persist_folder_permission(uri, intent)
                Clock.schedule_once(lambda *_: cb(str(uri.toString())), 0)
            else:
                out = self.copy_uri_to_cache(uri, "analitico.pdf" if request_code == self.REQ_ANALITICO else "ordem_compra.pdf")
                Clock.schedule_once(lambda *_: cb(out), 0)
        except Exception as exc:
            self.app.log(f"Erro ao abrir arquivo/pasta: {exc}", error=True)
            Clock.schedule_once(lambda *_: cb(None), 0)

    def _persist_folder_permission(self, uri, intent):
        try:
            from jnius import autoclass  # type: ignore
            PythonActivity = autoclass("org.kivy.android.PythonActivity")
            Intent = autoclass("android.content.Intent")
            flags = intent.getFlags() & (Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_WRITE_URI_PERMISSION)
            PythonActivity.mActivity.getContentResolver().takePersistableUriPermission(uri, flags)
        except Exception:
            pass

    def copy_uri_to_cache(self, uri, preferred_name: str) -> str:
        from jnius import autoclass  # type: ignore
        PythonActivity = autoclass("org.kivy.android.PythonActivity")
        activity = PythonActivity.mActivity
        resolver = activity.getContentResolver()
        stream = resolver.openInputStream(uri)
        cache_dir = ensure_dir(os.path.join(activity.getCacheDir().getAbsolutePath(), "pdfs"))
        out_path = os.path.join(cache_dir, f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{preferred_name}")
        FileInputStream = autoclass("java.io.BufferedInputStream")
        bis = FileInputStream(stream)
        with open(out_path, "wb") as py_out:
            buf = bytearray(8192)
            while True:
                n = bis.read(buf, 0, len(buf))
                if n == -1:
                    break
                py_out.write(buf[:n])
        bis.close()
        return out_path

    def copy_file_to_tree(self, source_path: str, tree_uri_str: str, display_name: str, mime: str) -> Optional[str]:
        if platform != "android" or not tree_uri_str:
            return None
        try:
            from jnius import autoclass  # type: ignore
            PythonActivity = autoclass("org.kivy.android.PythonActivity")
            Uri = autoclass("android.net.Uri")
            DocumentsContract = autoclass("android.provider.DocumentsContract")
            activity = PythonActivity.mActivity
            resolver = activity.getContentResolver()
            tree_uri = Uri.parse(tree_uri_str)
            doc_id = DocumentsContract.getTreeDocumentId(tree_uri)
            parent_doc_uri = DocumentsContract.buildDocumentUriUsingTree(tree_uri, doc_id)
            new_doc_uri = DocumentsContract.createDocument(resolver, parent_doc_uri, mime, display_name)
            out_stream = resolver.openOutputStream(new_doc_uri)
            with open(source_path, "rb") as f:
                while True:
                    chunk = f.read(8192)
                    if not chunk:
                        break
                    out_stream.write(chunk)
            out_stream.flush()
            out_stream.close()
            return str(new_doc_uri.toString())
        except Exception as exc:
            self.app.log(f"Não consegui copiar para a pasta escolhida: {exc}", error=True)
            return None


class ExpressApp(App):
    analitico_pdf = StringProperty("")
    oc_pdf = StringProperty("")
    output_folder = StringProperty("")
    output_tree_uri = StringProperty("")
    busy = BooleanProperty(False)

    def build(self):
        self.root_dir = os.path.dirname(os.path.abspath(__file__))
        self.saf = AndroidSAF(self)
        self.default_output = ensure_dir(os.path.join(self.user_data_dir, "relatorios_express"))
        self.output_folder = self.default_output
        self.logo_path = resource_path("assets", "logo_calculo_consumo.png")
        self.last_consumo_xlsx = ""
        self.last_consumo_pdf = ""
        self._build_ui()
        self.log("Aplicativo iniciado. Escolha o analítico, informe o período e selecione a pasta de destino.")
        return self.root

    def _build_ui(self):
        self.root = FloatLayout()
        main = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(10), size_hint=(1, 1))
        self.root.add_widget(main)

        # Header premium
        header = BoxLayout(orientation="vertical", size_hint_y=None, height=dp(190), spacing=dp(6))
        banner_path = resource_path("assets", "banner.webp")
        if os.path.exists(banner_path):
            header.add_widget(Image(source=banner_path, allow_stretch=True, keep_ratio=False, size_hint_y=None, height=dp(120)))
        title = Label(text="CÁLCULO DE CONSUMO E CONFERÊNCIA OC", color=WHITE, bold=True, font_size="18sp", size_hint_y=None, height=dp(34))
        subtitle = Label(text="Express Colorado • Relatórios PDF/Excel • By Maicon", color=GOLD, bold=True, font_size="13sp", size_hint_y=None, height=dp(26))
        header.add_widget(title)
        header.add_widget(subtitle)
        main.add_widget(header)

        scroll = ScrollView(size_hint=(1, 1))
        content = BoxLayout(orientation="vertical", spacing=dp(12), size_hint_y=None)
        content.bind(minimum_height=content.setter("height"))
        scroll.add_widget(content)
        main.add_widget(scroll)

        # Configuração
        card = Card()
        card.add_widget(TitleLabel("1. Configuração da semana"))
        self.periodo_input = TextInput(
            hint_text="Ex.: 11/06/2026 a 17/06/2026",
            text="11/06/2026 a 17/06/2026",
            multiline=False,
            size_hint_y=None,
            height=dp(48),
            foreground_color=WHITE,
            background_color=CARD_2,
            cursor_color=GOLD,
            padding=[dp(12), dp(12)],
        )
        card.add_widget(self.periodo_input)
        self.turno_spinner = Spinner(
            text="TODOS",
            values=("TODOS", "A - Almoço", "B - Janta", "C - Ceia"),
            size_hint_y=None,
            height=dp(50),
            background_color=PRIMARY,
            color=WHITE,
        )
        card.add_widget(self.turno_spinner)
        content.add_widget(card)

        # Arquivos
        card2 = Card()
        card2.add_widget(TitleLabel("2. Arquivos e pasta"))
        row1 = BoxLayout(size_hint_y=None, height=dp(54), spacing=dp(8))
        btn_ana = GoldButton(text="📄 Abrir Analítico")
        btn_ana.bind(on_release=lambda *_: self.escolher_analitico())
        row1.add_widget(btn_ana)
        btn_oc = PremiumButton(text="📦 Abrir OC")
        btn_oc.bind(on_release=lambda *_: self.escolher_oc())
        row1.add_widget(btn_oc)
        card2.add_widget(row1)
        btn_pasta = SecondaryButton(text="📁 Escolher pasta para salvar relatórios")
        btn_pasta.bind(on_release=lambda *_: self.escolher_pasta())
        card2.add_widget(btn_pasta)
        self.info_files = SmallLabel(text="Analítico: não selecionado\nOC: não selecionada\nSalvar em: pasta padrão do aplicativo")
        card2.add_widget(self.info_files)
        content.add_widget(card2)

        # Ações
        card3 = Card()
        card3.add_widget(TitleLabel("3. Ações"))
        btn_consumo = GoldButton(text="📊 Gerar consumo semanal")
        btn_consumo.bind(on_release=lambda *_: self.gerar_consumo())
        card3.add_widget(btn_consumo)
        btn_conferir = PremiumButton(text="✅ Conferir Ordem de Compra")
        btn_conferir.bind(on_release=lambda *_: self.conferir_oc())
        card3.add_widget(btn_conferir)
        btn_full = SecondaryButton(text="🚀 Gerar consumo + conferir OC")
        btn_full.bind(on_release=lambda *_: self.fluxo_completo())
        card3.add_widget(btn_full)
        self.progress = ProgressBar(max=100, value=0, size_hint_y=None, height=dp(8))
        card3.add_widget(self.progress)
        content.add_widget(card3)

        # Log
        card4 = Card()
        card4.add_widget(TitleLabel("Histórico e resultados"))
        self.log_label = SmallLabel(text="")
        card4.add_widget(self.log_label)
        content.add_widget(card4)

    def _turnos(self) -> List[str]:
        txt = self.turno_spinner.text
        if txt.startswith("A"):
            return ["A"]
        if txt.startswith("B"):
            return ["B"]
        if txt.startswith("C"):
            return ["C"]
        return ["A", "B", "C"]

    def _update_info_files(self):
        destino = self.output_folder
        if self.output_tree_uri:
            destino = "pasta escolhida no Android"
        self.info_files.text = (
            f"Analítico: {os.path.basename(self.analitico_pdf) if self.analitico_pdf else 'não selecionado'}\n"
            f"OC: {os.path.basename(self.oc_pdf) if self.oc_pdf else 'não selecionada'}\n"
            f"Salvar em: {destino}"
        )

    def log(self, msg: str, error: bool = False):
        marca = "❌" if error else "✅" if any(x in msg.lower() for x in ["gerado", "concluído", "sucesso", "salvo"]) else "•"
        linha = f"{marca} {datetime.now().strftime('%H:%M')} - {msg}"
        old = self.log_label.text or ""
        self.log_label.text = (linha + "\n" + old)[:5000]

    def popup(self, titulo: str, msg: str):
        box = BoxLayout(orientation="vertical", padding=dp(16), spacing=dp(12))
        label = SmallLabel(text=msg)
        label.color = WHITE
        box.add_widget(label)
        btn = GoldButton(text="OK")
        box.add_widget(btn)
        pop = Popup(title=titulo, content=box, size_hint=(0.9, 0.45), background_color=CARD)
        btn.bind(on_release=pop.dismiss)
        pop.open()

    def set_busy(self, val: bool, progress: int = 0):
        self.busy = val
        self.progress.value = progress

    def escolher_analitico(self):
        self.saf.pick_pdf(AndroidSAF.REQ_ANALITICO, self._set_analitico)

    def escolher_oc(self):
        self.saf.pick_pdf(AndroidSAF.REQ_OC, self._set_oc)

    def escolher_pasta(self):
        self.saf.pick_folder(self._set_pasta)

    def _set_analitico(self, path: Optional[str]):
        if path:
            self.analitico_pdf = path
            self.log(f"Analítico selecionado: {os.path.basename(path)}")
        else:
            self.log("Nenhum analítico selecionado.", error=True)
        self._update_info_files()

    def _set_oc(self, path: Optional[str]):
        if path:
            self.oc_pdf = path
            self.log(f"OC selecionada: {os.path.basename(path)}")
        else:
            self.log("Nenhuma OC selecionada.", error=True)
        self._update_info_files()

    def _set_pasta(self, path_or_uri: Optional[str]):
        if path_or_uri:
            if platform == "android" and str(path_or_uri).startswith("content://"):
                self.output_tree_uri = path_or_uri
                self.log("Pasta de destino Android selecionada com sucesso.")
            else:
                self.output_folder = path_or_uri
                self.output_tree_uri = ""
                self.log(f"Pasta de destino: {path_or_uri}")
        else:
            self.log("Pasta não selecionada. Usando pasta padrão do aplicativo.")
        self._update_info_files()

    def validar_base(self, precisa_oc=False):
        if not self.analitico_pdf or not os.path.exists(self.analitico_pdf):
            raise ValueError("Selecione primeiro o PDF do analítico semanal.")
        if precisa_oc and (not self.oc_pdf or not os.path.exists(self.oc_pdf)):
            raise ValueError("Selecione também o PDF da Ordem de Compra.")
        parse_periodo(self.periodo_input.text)

    def task(self, func: Callable, sucesso: Callable[[object], None]):
        if self.busy:
            self.log("Aguarde terminar o processamento atual.")
            return
        self.set_busy(True, 10)
        def run():
            try:
                result = func()
                Clock.schedule_once(lambda *_: sucesso(result), 0)
            except Exception as exc:
                tb = traceback.format_exc(limit=2)
                Clock.schedule_once(lambda *_: self._erro(str(exc), tb), 0)
            finally:
                Clock.schedule_once(lambda *_: self.set_busy(False, 0), 0)
        threading.Thread(target=run, daemon=True).start()

    def _erro(self, msg, tb=""):
        self.log(msg, error=True)
        self.popup("Erro", f"{msg}\n\nDetalhe técnico:\n{tb[-600:]}")

    def output_dir_for(self, sub: str) -> str:
        return ensure_dir(os.path.join(self.default_output, datetime.now().strftime("%Y%m%d_%H%M%S") + "_" + sub))

    def _export_files(self, files: Dict[str, str]) -> Dict[str, str]:
        exported = {}
        if self.output_tree_uri and platform == "android":
            for key, path in files.items():
                if not path or not os.path.exists(path):
                    continue
                ext = os.path.splitext(path)[1].lower()
                mime = "application/pdf" if ext == ".pdf" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                uri = self.saf.copy_file_to_tree(path, self.output_tree_uri, os.path.basename(path), mime)
                exported[key] = uri or path
        else:
            dest = ensure_dir(self.output_folder or self.default_output)
            for key, path in files.items():
                if not path or not os.path.exists(path):
                    continue
                target = os.path.join(dest, os.path.basename(path))
                if os.path.abspath(path) != os.path.abspath(target):
                    shutil.copy2(path, target)
                exported[key] = target
        return exported

    def gerar_consumo(self, callback_after: Optional[Callable] = None):
        def work():
            self.validar_base(False)
            pasta = self.output_dir_for("consumo")
            return executar_geracao_consumo(self.analitico_pdf, self.periodo_input.text, self._turnos(), pasta, logo_path=self.logo_path)
        def ok(res):
            self.progress.value = 100
            self.last_consumo_pdf = res.get("pdf", "")
            self.last_consumo_xlsx = res.get("xlsx", "")
            exported = self._export_files({"pdf": self.last_consumo_pdf, "xlsx": self.last_consumo_xlsx})
            self.log(f"Consumo semanal gerado. Registros: {res.get('itens_extraidos')} | Itens: {res.get('itens_consolidados')}")
            self.log(f"PDF: {exported.get('pdf', self.last_consumo_pdf)}")
            self.log(f"Excel: {exported.get('xlsx', self.last_consumo_xlsx)}")
            if callback_after:
                callback_after()
        self.task(work, ok)

    def conferir_oc(self):
        def work():
            self.validar_base(True)
            if not self.last_consumo_xlsx or not os.path.exists(self.last_consumo_xlsx):
                pasta_consumo = self.output_dir_for("consumo_temp")
                consumo = executar_geracao_consumo(self.analitico_pdf, self.periodo_input.text, self._turnos(), pasta_consumo, logo_path=self.logo_path)
                self.last_consumo_xlsx = consumo["xlsx"]
                self.last_consumo_pdf = consumo["pdf"]
            pasta = self.output_dir_for("conferencia_oc")
            return executar_conferencia_oc(self.last_consumo_xlsx, self.oc_pdf, pasta, logo_path=self.logo_path)
        def ok(res):
            self.progress.value = 100
            exported = self._export_files({"faltantes": res.get("pdf_faltantes"), "sobras": res.get("pdf_sobras"), "xlsx": res.get("xlsx")})
            self.log(f"Conferência concluída. Faltantes: {res.get('faltantes')} | Sobras: {res.get('sobras')}")
            self.log(f"Faltantes PDF: {exported.get('faltantes')}")
            self.log(f"Sobras PDF: {exported.get('sobras')}")
            self.log(f"Excel: {exported.get('xlsx')}")
        self.task(work, ok)

    def fluxo_completo(self):
        def work():
            self.validar_base(True)
            pasta_consumo = self.output_dir_for("consumo")
            consumo = executar_geracao_consumo(self.analitico_pdf, self.periodo_input.text, self._turnos(), pasta_consumo, logo_path=self.logo_path)
            pasta_conf = self.output_dir_for("conferencia_oc")
            conf = executar_conferencia_oc(consumo["xlsx"], self.oc_pdf, pasta_conf, logo_path=self.logo_path)
            return {"consumo": consumo, "conf": conf}
        def ok(res):
            self.progress.value = 100
            consumo = res["consumo"]
            conf = res["conf"]
            self.last_consumo_pdf = consumo["pdf"]
            self.last_consumo_xlsx = consumo["xlsx"]
            exported = self._export_files({
                "consumo_pdf": consumo["pdf"],
                "consumo_xlsx": consumo["xlsx"],
                "faltantes": conf["pdf_faltantes"],
                "sobras": conf["pdf_sobras"],
                "conferencia_xlsx": conf["xlsx"],
            })
            self.log(f"Fluxo completo concluído. Itens consolidados: {consumo.get('itens_consolidados')} | Faltantes: {conf.get('faltantes')} | Sobras: {conf.get('sobras')}")
            for k, v in exported.items():
                self.log(f"{k}: {v}")
        self.task(work, ok)


if __name__ == "__main__":
    ExpressApp().run()
