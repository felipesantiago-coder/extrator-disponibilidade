#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
extrator_gui.py — Extrator de Disponibilidade (interface gráfica, GTK 3)
=========================================================================
Aplicativo de área de trabalho para gerar as planilhas Excel de
disponibilidade a partir de mapas em PDF vetorial.

Fluxo: o usuário arrasta os PDFs (ou usa "Adicionar PDFs"), escolhe onde
salvar (opcional) e clica em "Gerar Excel". O processamento acontece em
segundo plano, com barra de progresso e resultado por arquivo.

O aplicativo também se mantém atualizado sozinho: ao abrir e a cada 6 horas
consulta o repositório GitHub e aplica novas versões automaticamente
(atualizador.py) — com token opcional nas Configurações para repositório
privado.

Execução:  python extrator_gui.py [mapa.pdf …]
Requisitos: PyGObject + GTK 3 (nativos no GNOME/Solus), PyMuPDF, openpyxl
"""

from __future__ import annotations

import os
import subprocess
import sys
import threading
from datetime import datetime

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def _registrar_erro(texto):
    """Guarda qualquer falha de inicialização em erro.log (não some sem rastro)."""
    try:
        with open(os.path.join(BASE_DIR, "erro.log"), "a", encoding="utf-8") as f:
            f.write(f"\n[{datetime.now().isoformat(timespec='seconds')}] {texto}\n")
    except Exception:  # noqa: BLE001
        pass


try:
    import gi
except ImportError as e:
    _registrar_erro(f"PyGObject (gi) não importável: {e}\n"
                    "No Solus: sudo eopkg install python3-gobject")
    print("PyGObject não encontrado. No Solus: sudo eopkg install python3-gobject")
    sys.exit(1)

try:
    # Fixar as versões ANTES do import: em sistemas com GTK 3 e GTK 4
    # instalados ao mesmo tempo (Solus e GNOME atuais, por exemplo), o Gdk
    # importado sem versão fixada carrega o 4.0 e o Gtk 3.0 não consegue
    # carregar a própria dependência Gdk-3.0 — o PyGObject devolve
    # "Requiring namespace 'Gdk' version '3.0', but '4.0' is already
    # loaded". Fixando Gdk 3.0 (e Pango 1.0) o conflito desaparece.
    gi.require_version("Gtk", "3.0")
    gi.require_version("Gdk", "3.0")
    gi.require_version("Pango", "1.0")
    from gi.repository import Gdk, GLib, Gtk, Pango
except (ValueError, ImportError) as e:
    _registrar_erro(f"GTK 3 não disponível para PyGObject: {e}\n"
                    "No Solus: sudo eopkg install libgtk-3")
    print(f"GTK 3 não disponível para PyGObject: {e}")
    print("No Solus: sudo eopkg install libgtk-3 python3-gobject")
    sys.exit(1)

if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

try:
    from processamento import processar_lote  # noqa: E402
    import atualizador  # noqa: E402
except Exception as e:  # noqa: BLE001 — dependências do motor ausentes, por exemplo
    import traceback
    _registrar_erro("falha ao importar os módulos do aplicativo:\n"
                    + traceback.format_exc())
    print(f"Falha ao carregar os módulos do aplicativo: {e}", file=sys.stderr)
    print("Execute o lançador executar.sh (ele repara o ambiente) ou consulte "
          "erro.log dentro da pasta do aplicativo.", file=sys.stderr)
    sys.exit(1)

VERSAO = "1.19"
CHECAGEM_CADA_SEG = 6 * 60 * 60   # verificação de atualizações a cada 6 h
RESP_REINICIAR = 1

VERDE = "#1a7f37"
VERMELHO = "#c01c28"
LARANJA = "#c64600"
CINZA = "#5e5c64"

ICONE_PNG = os.path.join(BASE_DIR, "icone", "extrator-disponibilidade-256.png")

(COL_CAM, COL_NOME, COL_STATUS, COL_N, COL_SAIDA, COL_COR) = range(6)


def _configurar_icone():
    if os.path.isfile(ICONE_PNG):
        try:
            Gtk.Window.set_default_icon_from_file(ICONE_PNG)
            return
        except Exception:  # noqa: BLE001
            pass
    try:
        Gtk.Window.set_default_icon_name("extrator-disponibilidade")
    except Exception:  # noqa: BLE001
        pass


class Janela(Gtk.Window):
    def __init__(self):
        super().__init__(title="Extrator de Disponibilidade")
        self.set_default_size(920, 600)
        self.set_position(Gtk.WindowPosition.CENTER)
        self.processando = False
        self.pasta_saida = None            # None = mesma pasta de cada PDF
        self.ultima_pasta_ok = None        # pasta de saída do último lote
        self._resultados = []              # resultados do último lote
        self._atualizando = False          # verificação de atualizações em curso
        self._lbl_conf_status = None       # rótulo de status do diálogo Configurações

        _configurar_icone()
        self._montar_cabecalho()
        self._montar_conteudo()
        self._atualizar_botoes()
        self._atualizar_status()

    # ---------------------------------------------------------------- UI --
    def _montar_cabecalho(self):
        hb = Gtk.HeaderBar()
        hb.set_show_close_button(True)
        hb.set_title("Extrator de Disponibilidade")
        hb.set_subtitle(f"versão {VERSAO} — PDF vetorial → Excel")
        self.set_titlebar(hb)

        self.btn_add = Gtk.Button(label="Adicionar PDFs")
        self.btn_add.set_tooltip_text("Escolher um ou mais mapas em PDF")
        self.btn_add.connect("clicked", self._on_adicionar)
        hb.pack_start(self.btn_add)

        self.btn_precos = Gtk.Button(label="Atualizar empreendimento")
        self.btn_precos.set_tooltip_text(
            "Enviar separado e organizado: PDF de disponibilidade, Excel atual "
            "e PDF de preços — cada arquivo na sua entrada, com arrastar-e-soltar")
        self.btn_precos.connect("clicked", self._abrir_precos)
        hb.pack_start(self.btn_precos)

        self.btn_gerar = Gtk.Button(label="Gerar Excel")
        self.btn_gerar.set_tooltip_text("Gerar as planilhas dos PDFs da lista")
        self.btn_gerar.get_style_context().add_class("suggested-action")
        self.btn_gerar.connect("clicked", self._on_gerar)
        hb.pack_end(self.btn_gerar)

        self.btn_config = Gtk.Button(label="Configurações")
        self.btn_config.set_tooltip_text("Token do GitHub e atualização automática")
        self.btn_config.connect("clicked", self._on_config)
        hb.pack_end(self.btn_config)

    def _abrir_precos(self, *_):
        janela = getattr(self, "_janela_precos", None)
        if janela is None:
            try:
                from precos_gui import JanelaPrecos
            except ImportError as exc:
                _registrar_erro(f"atualização de preços: {exc}")
                aviso = Gtk.MessageDialog(
                    transient_for=self, modal=True, message_type=Gtk.MessageType.ERROR,
                    buttons=Gtk.ButtonsType.OK, text="Módulo de preços incompleto.")
                aviso.format_secondary_text("Reinstale o aplicativo pelo pacote completo para carregar esta função.")
                aviso.run()
                aviso.destroy()
                return
            janela = self._janela_precos = JanelaPrecos(self)
            janela.connect("destroy", lambda *_: setattr(self, "_janela_precos", None))
        janela.present()

    def _montar_conteudo(self):
        raiz = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=8)
        raiz.set_border_width(10)
        self.add(raiz)

        # ----- aviso de nova versão (só aparece quando o app se atualiza)
        self.infobar = Gtk.InfoBar()
        self.infobar.set_message_type(Gtk.MessageType.INFO)
        self.infobar.set_no_show_all(True)
        self.lbl_infobar = Gtk.Label()
        self.lbl_infobar.set_line_wrap(True)
        area_info = self.infobar.get_content_area()
        area_info.set_border_width(4)
        area_info.add(self.lbl_infobar)
        self.infobar.add_button("Reiniciar agora", RESP_REINICIAR)
        self.infobar.connect("response", self._resp_infobar)
        raiz.pack_start(self.infobar, False, False, 0)

        dica = Gtk.Label(label="Arraste os PDFs para a lista abaixo ou use "
                               "“Adicionar PDFs”. Cada mapa gera um Excel com "
                               "as abas Unidades, Resumo e Legenda.")
        dica.set_xalign(0)
        dica.set_line_wrap(True)
        dica.get_style_context().add_class("dim-label")
        raiz.pack_start(dica, False, False, 0)

        # ----- painel de boas-vindas (só aparece com a lista vazia): botão
        # grande DENTRO da janela, impossível de não ver.
        self.painel_vazio = Gtk.Box(orientation=Gtk.Orientation.VERTICAL,
                                    spacing=16)
        self.painel_vazio.set_halign(Gtk.Align.CENTER)
        self.painel_vazio.set_valign(Gtk.Align.CENTER)
        self.painel_vazio.set_hexpand(True)
        self.painel_vazio.set_vexpand(True)
        self.painel_vazio.set_no_show_all(True)

        titulo_vazio = Gtk.Label()
        titulo_vazio.set_markup(
            "<big><b>Comece enviando os mapas em PDF</b></big>")
        self.painel_vazio.pack_start(titulo_vazio, False, False, 0)

        rotulo_enviar = Gtk.Label()
        rotulo_enviar.set_markup(
            '<span size="130%" weight="bold">Enviar PDFs</span>')
        rotulo_enviar.set_margin_top(12)
        rotulo_enviar.set_margin_bottom(12)
        self.btn_enviar = Gtk.Button()
        self.btn_enviar.add(rotulo_enviar)
        self.btn_enviar.get_style_context().add_class("suggested-action")
        self.btn_enviar.set_tooltip_text(
            "Escolher um ou mais mapas em PDF para gerar as planilhas")
        self.btn_enviar.connect("clicked", self._on_adicionar)
        self.painel_vazio.pack_start(self.btn_enviar, False, False, 0)

        sub_vazio = Gtk.Label(
            label="…ou arraste os PDFs para dentro desta janela.")
        sub_vazio.get_style_context().add_class("dim-label")
        self.painel_vazio.pack_start(sub_vazio, False, False, 0)
        raiz.pack_start(self.painel_vazio, True, True, 0)

        # ----- lista de arquivos
        self.store = Gtk.ListStore(str, str, str, int, str, str)
        tv = Gtk.TreeView(model=self.store)
        tv.set_rules_hint(True)
        tv.connect("row-activated", self._on_detalhes)
        self._treeview = tv

        def coluna(titulo, col_id, largura=None, expandir=False, cor=False,
                   alinhar=None):
            cel = Gtk.CellRendererText()
            if alinhar is not None:
                cel.set_property("xalign", alinhar)
            else:
                cel.set_property("ellipsize", Pango.EllipsizeMode.END)
            c = Gtk.TreeViewColumn(titulo, cel)
            c.set_resizable(True)
            c.add_attribute(cel, "text", col_id)
            if cor:
                c.add_attribute(cel, "foreground", COL_COR)
            if largura:
                c.set_min_width(largura)
            if expandir:
                c.set_expand(True)
            return c

        tv.append_column(coluna("#", 0, largura=40, alinhar=1.0))
        tv.append_column(coluna("Arquivo", COL_NOME, expandir=True))
        tv.append_column(coluna("Situação", COL_STATUS, largura=270, cor=True))
        tv.append_column(coluna("Unidades", COL_N, largura=86, alinhar=1.0))
        tv.append_column(coluna("Planilha gerada", COL_SAIDA, largura=240))

        sw = Gtk.ScrolledWindow()
        sw.set_policy(Gtk.PolicyType.AUTOMATIC, Gtk.PolicyType.AUTOMATIC)
        sw.set_vexpand(True)
        sw.set_hexpand(True)
        sw.set_shadow_type(Gtk.ShadowType.IN)
        sw.add(tv)
        raiz.pack_start(sw, True, True, 0)

        # arrastar e soltar PDFs — aceito na lista, no painel de boas-vindas
        # e em qualquer área da janela
        alvo = Gtk.TargetEntry.new("text/uri-list", 0, 0)
        for destino in (tv, self.painel_vazio, self):
            destino.drag_dest_set(Gtk.DestDefaults.ALL, [alvo],
                                  Gdk.DragAction.COPY)
            destino.connect("drag-data-received", self._on_arrastar)

        # ----- linha "salvar em" + CSV
        linha_saida = Gtk.Box(orientation=Gtk.Orientation.HORIZONTAL, spacing=8)
        rot = Gtk.Label(label="Salvar em:")
        rot.set_xalign(0)
        linha_saida.pack_start(rot, False, False, 0)
        self.lbl_pasta = Gtk.Label(label="(mesma pasta de cada PDF)")
        self.lbl_pasta.set_xalign(0)
        self.lbl_pasta.set_ellipsize(Pango.EllipsizeMode.START)
        self.lbl_pasta.set_hexpand(True)
        linha_saida.pack_start(self.lbl_pasta, True, True, 0)
        self.btn_pasta = Gtk.Button(label="Alterar…")
        self.btn_pasta.connect("clicked", self._on_escolher_pasta)
        linha_saida.pack_start(self.btn_pasta, False, False, 0)
        self.chk_csv = Gtk.CheckButton(label="Gerar também CSV (padrão BR, separador ;)")
        self.chk_csv.set_active(True)
        linha_saida.pack_start(self.chk_csv, False, False, 12)
        raiz.pack_start(linha_saida, False, False, 0)

        # ----- progresso
        self.pbar = Gtk.ProgressBar()
        self.pbar.set_show_text(False)
        raiz.pack_start(self.pbar, False, False, 0)

        self.lbl_status = Gtk.Label()
        self.lbl_status.set_xalign(0)
        self.lbl_status.set_line_wrap(True)
        raiz.pack_start(self.lbl_status, False, False, 0)

        # ----- botões inferiores
        baixo = Gtk.Box(orientation=Gtk.Orientation.HORIZONTAL, spacing=8)
        self.btn_add_baixo = Gtk.Button(label="Adicionar PDFs")
        self.btn_add_baixo.set_tooltip_text("Escolher um ou mais mapas em PDF")
        self.btn_add_baixo.connect("clicked", self._on_adicionar)
        baixo.pack_start(self.btn_add_baixo, False, False, 0)
        self.btn_remover = Gtk.Button(label="Remover selecionado")
        self.btn_remover.connect("clicked", self._on_remover)
        baixo.pack_start(self.btn_remover, False, False, 0)
        self.btn_limpar = Gtk.Button(label="Limpar lista")
        self.btn_limpar.connect("clicked", self._on_limpar)
        baixo.pack_start(self.btn_limpar, False, False, 0)

        self.btn_abrir = Gtk.Button(label="Abrir pasta das planilhas")
        self.btn_abrir.get_style_context().add_class("suggested-action")
        self.btn_abrir.connect("clicked", self._on_abrir_pasta)
        baixo.pack_end(self.btn_abrir, False, False, 0)
        raiz.pack_start(baixo, False, False, 0)

    # ------------------------------------------------------- utilidades --
    def _atualizar_botoes(self):
        tem = len(self.store) > 0
        self.btn_gerar.set_sensitive(tem and not self.processando)
        self.btn_add.set_sensitive(not self.processando)
        self.btn_add_baixo.set_sensitive(not self.processando)
        # show_all()/hide() (e não set_visible) para o painel: com
        # no_show_all, o show_all() da janela não revela os filhos dele
        if tem:
            self.painel_vazio.hide()
        else:
            self.painel_vazio.show_all()
        self.btn_pasta.set_sensitive(not self.processando)
        self.chk_csv.set_sensitive(not self.processando)
        self.btn_remover.set_sensitive(tem and not self.processando)
        self.btn_limpar.set_sensitive(tem and not self.processando)
        self.btn_abrir.set_sensitive(self.ultima_pasta_ok is not None)

    def _atualizar_status(self, texto=None):
        self.lbl_status.set_text(texto or self._texto_padrao())

    def _texto_padrao(self):
        n = len(self.store)
        if n == 0:
            return "Pronto — nenhum PDF na lista."
        return f"Pronto — {n} PDF(s) na lista, aguardando “Gerar Excel”."

    def _adicionar_caminhos(self, caminhos):
        existentes = {r[COL_CAM].casefold() for r in self.store}
        novos = 0
        repetidos = 0
        outros = []               # não-PDF (ex.: o Excel do empreendimento)
        for cam in caminhos:
            cam = os.path.abspath(cam)
            if not cam.lower().endswith(".pdf"):
                outros.append(os.path.basename(cam))
                continue
            if not os.path.isfile(cam):
                continue
            if cam.casefold() in existentes:
                repetidos += 1
                continue
            self.store.append([cam, os.path.basename(cam),
                               "Aguardando", 0, "", CINZA])
            existentes.add(cam.casefold())
            novos += 1
        if novos:
            self._atualizar_botoes()
            if outros:
                self._atualizar_status(
                    f"{novos} PDF(s) adicionado(s). Fora da lista: "
                    + ", ".join(outros[:3]) + ("…" if len(outros) > 3 else "")
                    + " — esta lista recebe apenas mapas; o Excel e o PDF de preços "
                    "são enviados em “Atualizar empreendimento”.")
            else:
                self._atualizar_status()
        elif outros:
            self._atualizar_status(
                "Nenhum PDF adicionado — " + ", ".join(outros[:3])
                + ("…" if len(outros) > 3 else "")
                + " não é mapa. O Excel atual e o PDF de preços têm entradas "
                "próprias (arrastar-e-soltar incluído) em “Atualizar empreendimento”.")
        elif repetidos:
            self._atualizar_status("Nenhum PDF novo adicionado "
                                   "(os arquivos já estavam na lista).")
        else:
            self._atualizar_status("Nenhum PDF novo adicionado.")

    def _linha_por_indice(self, i):
        try:
            return self.store[i]
        except IndexError:
            return None

    def _marcar(self, i, situacao, n_unid, saida, cor):
        linha = self._linha_por_indice(i)
        if linha is None:
            return
        linha[COL_STATUS] = situacao
        linha[COL_N] = n_unid
        linha[COL_SAIDA] = saida
        linha[COL_COR] = cor

    # ---------------------------------------------------------- eventos --
    def _on_adicionar(self, _botao):
        dlg = Gtk.FileChooserDialog(title="Adicionar mapas PDF", parent=self,
                                    action=Gtk.FileChooserAction.OPEN)
        dlg.add_buttons("Cancelar", Gtk.ResponseType.CANCEL,
                        "Adicionar", Gtk.ResponseType.OK)
        dlg.set_select_multiple(True)
        filtro = Gtk.FileFilter()
        filtro.set_name("Mapas PDF (*.pdf)")
        filtro.add_pattern("*.pdf")
        dlg.add_filter(filtro)
        filtro2 = Gtk.FileFilter()
        filtro2.set_name("Todos os arquivos")
        filtro2.add_pattern("*")
        dlg.add_filter(filtro2)
        resp = dlg.run()
        caminhos = dlg.get_filenames() if resp == Gtk.ResponseType.OK else []
        dlg.destroy()
        if caminhos:
            self._adicionar_caminhos(caminhos)

    def _on_arrastar(self, _widget, _ctx, _x, _y, data, _info, _tempo):
        caminhos = []
        for uri in data.get_uris():
            try:
                cam, _host = GLib.filename_from_uri(uri)
                caminhos.append(cam)
            except Exception:  # noqa: BLE001
                continue
        if caminhos:
            self._adicionar_caminhos(caminhos)

    def _on_escolher_pasta(self, _botao):
        dlg = Gtk.FileChooserDialog(title="Pasta para salvar as planilhas",
                                    parent=self,
                                    action=Gtk.FileChooserAction.SELECT_FOLDER)
        dlg.add_buttons("Cancelar", Gtk.ResponseType.CANCEL,
                        "Selecionar", Gtk.ResponseType.OK)
        dlg.set_current_folder(self.pasta_saida or os.path.expanduser("~"))
        resp = dlg.run()
        pasta = dlg.get_filename() if resp == Gtk.ResponseType.OK else None
        dlg.destroy()
        if pasta:
            self.pasta_saida = pasta
            self.lbl_pasta.set_text(pasta)

    def _on_remover(self, _botao):
        modelo, it = self._treeview.get_selection().get_selected()
        if it is not None:
            modelo.remove(it)
        self._atualizar_botoes()
        self._atualizar_status()

    def _on_limpar(self, _botao):
        self.store.clear()
        self.ultima_pasta_ok = None
        self.pbar.set_fraction(0.0)
        self._atualizar_botoes()
        self._atualizar_status()

    def _on_abrir_pasta(self, _botao):
        pasta = self.ultima_pasta_ok
        if pasta and os.path.isdir(pasta):
            subprocess.Popen(["xdg-open", pasta],
                             stdout=subprocess.DEVNULL,
                             stderr=subprocess.DEVNULL)

    # ---------------------------------------------------- processamento --
    def _on_gerar(self, _botao):
        if self.processando or len(self.store) == 0:
            return
        caminhos = [r[COL_CAM] for r in self.store]
        self.processando = True
        self.pbar.set_fraction(0.0)
        for r in self.store:
            r[COL_STATUS] = "Aguardando"
            r[COL_N] = 0
            r[COL_SAIDA] = ""
            r[COL_COR] = CINZA
        self._atualizar_botoes()
        t = threading.Thread(target=self._trabalhar,
                             args=(caminhos, self.pasta_saida,
                                   self.chk_csv.get_active()),
                             daemon=True)
        t.start()

    def _trabalhar(self, caminhos, pasta, gerar_csv):
        def prog(d):
            GLib.idle_add(self._prog_ui, d)
        try:
            resultados = processar_lote(caminhos, pasta, gerar_csv, progresso=prog)
        except Exception as e:  # noqa: BLE001
            GLib.idle_add(self._fatal_ui, f"{type(e).__name__}: {e}")
            return
        GLib.idle_add(self._fim_ui, resultados)

    def _prog_ui(self, d):
        tipo = d.get("tipo")
        n_rows = max(1, len(self.store))
        if tipo == "inicio":
            self.pbar.set_fraction(0.0)
            self.lbl_status.set_text(f"Processando 0 de {d.get('total', 1)}…")
            return GLib.SOURCE_REMOVE
        i = d.get("atual", 1)
        if tipo == "arquivo-inicio":
            self.pbar.set_fraction(min(1.0, (i - 1) / n_rows))
            self._marcar(i - 1, "Processando…", 0, "", LARANJA)
            self.lbl_status.set_text(f"Processando {i} de {n_rows} — {d.get('nome', '')}")
            return GLib.SOURCE_REMOVE
        if tipo == "arquivo":
            self.pbar.set_fraction(min(1.0, i / n_rows))
            ok = d.get("ok")
            res = d.get("res") or {}
            if ok:
                self._marcar(i - 1, d.get("msg", "…"), res.get("unidades", 0),
                             os.path.basename(res.get("xlsx") or ""), VERDE)
            else:
                self._marcar(i - 1, "Erro — " + (d.get("msg") or "")[7:127], 0, "",
                             VERMELHO)
            self.lbl_status.set_text(f"Processando {i} de {n_rows} — {d.get('nome', '')}")
            return GLib.SOURCE_REMOVE
        return GLib.SOURCE_REMOVE

    def _fim_ui(self, resultados):
        self.processando = False
        self._resultados = resultados
        total_unid = 0
        total_ok = 0
        for i, r in enumerate(resultados):
            if r["ok"]:
                total_ok += 1
                total_unid += r["unidades"]
                self.ultima_pasta_ok = os.path.dirname(r["xlsx"])
                resumo = " · ".join(f"{v} {k}" for k, v in r["status"].items() if v)
                self._marcar(i, f"Concluído — {resumo}", r["unidades"],
                             os.path.basename(r["xlsx"]), VERDE)
            else:
                self._marcar(i, "Erro — " + (r["erro"] or "")[:120], 0, "", VERMELHO)
        self.pbar.set_fraction(1.0)
        if total_ok and not any(not r["ok"] for r in resultados):
            self._atualizar_status(f"Concluído — {total_ok} mapa(s) processado(s), "
                                   f"{total_unid} unidades no total. "
                                   f"Planilhas em: {self.ultima_pasta_ok}")
        elif total_ok:
            self._atualizar_status(f"Concluído com avisos — {total_ok} mapa(s) ok, "
                                   f"{len(resultados) - total_ok} com erro. "
                                   f"Dê dois cliques numa linha com erro para ver detalhes.")
        else:
            self._atualizar_status("Nenhum mapa processado — dê dois cliques "
                                   "na linha para ver o detalhe do erro.")
        self._atualizar_botoes()
        return GLib.SOURCE_REMOVE

    def _fatal_ui(self, msg):
        self.processando = False
        self.pbar.set_fraction(0.0)
        self._atualizar_status("Falha inesperada: " + msg)
        self._atualizar_botoes()
        return GLib.SOURCE_REMOVE

    # ---------------------------------------------------------- detalhes --
    def _on_detalhes(self, _tv, caminho_col, _coluna):
        it = self.store.get_iter(caminho_col)
        if it is None:
            return
        r = self.store.get(it, COL_CAM, COL_NOME, COL_STATUS)
        cam, nome, situacao = r
        linhas = [f"Arquivo: {cam}", ""]
        if situacao.startswith("Concluído"):
            res = None
            for rr in self._ultimos_resultados():
                if rr.get("pdf") == cam:
                    res = rr
                    break
            if res:
                linhas += [
                    f"Unidades: {res['unidades']} "
                    f"(Disponível {res['status']['Disponível']} · "
                    f"Reservada {res['status']['Reservada']} · "
                    f"Vendida {res['status']['Vendida']})",
                    f"Pavimentos/páginas: {res['pavimentos']}",
                    f"Outras células (sem número): {res['outras']}",
                    f"Planilha: {res['xlsx']}",
                ]
                if res.get("csv"):
                    linhas.append(f"CSV: {res['csv']}")
                if res.get("metodo_legenda"):
                    linhas += ["", f"Método da legenda: {res['metodo_legenda']}"]
                    if res.get("usou_tom"):
                        linhas.append(
                            "Obs.: parte ou todo o status veio da REGRA DE TONS "
                            "(a legenda deste PDF não é texto vetorial); cada "
                            "unidade nessa situação traz a nota na coluna "
                            "Observação da planilha.")
                if res.get("legenda"):
                    linhas += ["", "Legenda encontrada:"]
                    linhas += [f"  • {o} → {s}  ({hx})" for o, s, hx in res["legenda"]]
                if res.get("avisos"):
                    linhas += ["", "Avisos:"]
                    linhas += [f"  • {a}" for a in res["avisos"][:30]]
                    if len(res["avisos"]) > 30:
                        linhas.append(f"  … +{len(res['avisos']) - 30} avisos")
            else:
                linhas.append(situacao)
        elif situacao.startswith("Erro"):
            res = None
            for rr in self._ultimos_resultados():
                if rr.get("pdf") == cam:
                    res = rr
                    break
            linhas.append("Erro: " + (res or {}).get("erro", situacao))
            tb = (res or {}).get("traceback")
            if tb:
                linhas += ["", "Detalhes técnicos:", tb]
        else:
            linhas.append(situacao)
        self._dialogo_texto(f"Detalhes — {nome}", "\n".join(linhas))

    def _ultimos_resultados(self):
        return getattr(self, "_resultados", [])

    def _dialogo_texto(self, titulo, texto):
        dlg = Gtk.Dialog(title=titulo, transient_for=self, flags=0)
        dlg.add_button("Fechar", Gtk.ResponseType.CLOSE)
        dlg.set_default_size(680, 460)
        area = dlg.get_content_area()
        area.set_border_width(8)
        sw = Gtk.ScrolledWindow()
        sw.set_policy(Gtk.PolicyType.AUTOMATIC, Gtk.PolicyType.AUTOMATIC)
        sw.set_size_request(660, 420)
        tv = Gtk.TextView()
        tv.set_editable(False)
        tv.set_cursor_visible(False)
        tv.set_wrap_mode(Gtk.WrapMode.WORD_CHAR)
        tv.get_buffer().set_text(texto)
        sw.add(tv)
        area.add(sw)
        dlg.show_all()
        dlg.run()
        dlg.destroy()

    # ------------------------------------------------- atualizações --
    def _iniciar_checagem_auto(self):
        cfg = atualizador.ler_config(BASE_DIR)
        if cfg["auto"]:
            self._verificar_atualizacoes(auto=True)
        return GLib.SOURCE_REMOVE

    def _timer_checagem(self):
        cfg = atualizador.ler_config(BASE_DIR)
        if cfg["auto"] and not self.processando and not self._atualizando:
            self._verificar_atualizacoes(auto=True)
        return True  # mantém o timer ativo

    def _verificar_atualizacoes(self, auto=False):
        if self._atualizando:
            return
        self._atualizando = True
        if not auto and self._lbl_conf_status is not None:
            self._lbl_conf_status.set_text("Verificando atualizações…")
        threading.Thread(target=self._trabalho_atualizacao, args=(auto,),
                         daemon=True).start()

    def _trabalho_atualizacao(self, auto):
        cfg = atualizador.ler_config(BASE_DIR)
        try:
            r = atualizador.verificar_e_atualizar(BASE_DIR, token=cfg["token"])
        except Exception as e:  # noqa: BLE001
            r = {"checado": False, "atualizado": False, "erro": str(e),
                 "mensagem": f"Falha na verificação de atualizações: {e}"}
        GLib.idle_add(self._fim_atualizacao, r, auto)

    def _fim_atualizacao(self, r, auto):
        self._atualizando = False
        msg = r.get("mensagem") or ""
        if r.get("atualizado"):
            self._mostrar_infobar(msg)
            self._atualizar_status(msg)
        elif r.get("erro"):
            # automática com erro: só avisa na barra de status, sem atrapalhar
            self._atualizar_status("Atualização: " + msg)
        elif not auto:
            self._atualizar_status(msg or "O aplicativo já está atualizado.")
        lbl = self._lbl_conf_status
        if lbl is not None:
            extra = ""
            if r.get("arquivos"):
                extra += "\nArquivos: " + ", ".join(r["arquivos"])
            if r.get("deps"):
                extra += "\nDependências: " + r["deps"]
            try:
                lbl.set_text((msg + extra).strip())
            except Exception:  # noqa: BLE001
                pass
        return GLib.SOURCE_REMOVE

    def _resp_infobar(self, _bar, resp):
        self.infobar.hide()
        if resp == RESP_REINICIAR:
            self._reiniciar()

    def _mostrar_infobar(self, msg):
        self.lbl_infobar.set_text(msg)
        self.infobar.show_all()

    def _reiniciar(self):
        if self.processando:
            self._atualizar_status("Aguarde o fim do processamento para reiniciar.")
            return
        script = os.path.join(BASE_DIR, "extrator_gui.py")
        os.execv(sys.executable, [sys.executable, script] + sys.argv[1:])

    def _on_config(self, _botao):
        dlg = Gtk.Dialog(title="Configurações", transient_for=self, flags=0)
        dlg.add_buttons("Cancelar", Gtk.ResponseType.CANCEL,
                        "Salvar", Gtk.ResponseType.OK)
        dlg.set_default_size(640, -1)
        area = dlg.get_content_area()
        area.set_border_width(12)
        area.set_spacing(10)

        cfg = atualizador.ler_config(BASE_DIR)

        grade = Gtk.Grid(column_spacing=8, row_spacing=8)
        rot = Gtk.Label(label="Token do GitHub (opcional):")
        rot.set_halign(Gtk.Align.START)
        entrada = Gtk.Entry()
        entrada.set_visibility(False)
        entrada.set_text(cfg["token"])
        entrada.set_hexpand(True)
        entrada.set_placeholder_text("necessário só se o repositório for privado")
        olho = Gtk.ToggleButton(label="Mostrar")
        olho.connect("toggled", lambda w: entrada.set_visibility(w.get_active()))
        grade.attach(rot, 0, 0, 1, 1)
        grade.attach(entrada, 1, 0, 1, 1)
        grade.attach(olho, 2, 0, 1, 1)
        area.add(grade)

        chk = Gtk.CheckButton(label="Verificar e instalar atualizações "
                                    "automaticamente (ao abrir e a cada 6 horas)")
        chk.set_active(cfg["auto"])
        area.add(chk)

        botao = Gtk.Button(label="Verificar agora")
        botao.set_halign(Gtk.Align.START)
        botao.connect("clicked", lambda _w: self._verificar_atualizacoes(auto=False))
        area.add(botao)

        sha_local = atualizador.ler_versao(BASE_DIR)
        info = Gtk.Label()
        info.set_xalign(0)
        info.set_line_wrap(True)
        info.get_style_context().add_class("dim-label")
        info.set_text(
            f"Versão {VERSAO} — commit instalado: "
            f"{sha_local[:7] if sha_local else 'desconhecido'}\n"
            "O aplicativo compara a versão instalada com o repositório GitHub "
            "e aplica novas versões sozinho. O token fica salvo somente neste "
            "computador (config.json, com acesso restrito) e é usado apenas "
            "para leitura do repositório.")
        area.add(info)

        self._lbl_conf_status = Gtk.Label()
        self._lbl_conf_status.set_xalign(0)
        self._lbl_conf_status.set_line_wrap(True)
        area.add(self._lbl_conf_status)

        dlg.show_all()
        resp = dlg.run()
        if resp == Gtk.ResponseType.OK:
            atualizador.gravar_config(BASE_DIR, token=entrada.get_text(),
                                      auto=chk.get_active())
            self._atualizar_status("Configurações salvas — atualização automática "
                                   + ("ativada." if chk.get_active()
                                      else "desativada."))
        self._lbl_conf_status = None
        dlg.destroy()

    # ------------------------------------------------------------ fechar --
    def _ao_fechar(self, _w, _evento):
        if not self.processando:
            return False
        dlg = Gtk.MessageDialog(transient_for=self, flags=0,
                                message_type=Gtk.MessageType.WARNING,
                                buttons=Gtk.ButtonsType.YES_NO,
                                text="Há um processamento em andamento.")
        dlg.format_secondary_text(
            "Fechar agora pode interromper a geração das planilhas. Fechar mesmo assim?")
        resp = dlg.run()
        dlg.destroy()
        return resp != Gtk.ResponseType.YES


def main():
    _configurar_icone()
    j = Janela()
    j.connect("delete-event", j._ao_fechar)
    j.connect("destroy", Gtk.main_quit)
    j.show_all()
    # atualizações: verifica logo após abrir e depois a cada 6 horas
    GLib.timeout_add(700, j._iniciar_checagem_auto)
    GLib.timeout_add_seconds(CHECAGEM_CADA_SEG, j._timer_checagem)
    # PDFs passados na linha de comando (ex.: "Abrir com…" no gerenciador)
    args = [a for a in sys.argv[1:] if a.lower().endswith(".pdf")]
    if args:
        j._adicionar_caminhos(args)
    if {"--precos", "--atualizar"} & set(sys.argv[1:]):
        j._abrir_precos()
    Gtk.main()


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception:
        import traceback
        _registrar_erro("falha na inicialização da janela:\n"
                        + traceback.format_exc())
        traceback.print_exc()
        sys.exit(1)
