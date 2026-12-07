"""Janela GTK para conferir e atualizar preços de venda.

Os três arquivos do empreendimento (PDF de disponibilidade, Excel atual e
PDF de preços) são enviados de forma separada e organizada: cada um tem uma
entrada própria, preenchida pelo botão ou arrastando o arquivo para o espaço
dele. As escolhas ficam lembradas entre sessões (precos_arquivos.json) e são
restauradas quando os arquivos ainda existem.
"""
import json
import re
import threading
from decimal import Decimal
from pathlib import Path

import fitz
from gi.repository import Gdk, GdkPixbuf, GLib, Gtk
from openpyxl.utils.cell import get_column_letter

from precos_motor import (auditoria, carregar_planilha, conferir, ler_precos,
                           mapa_disponibilidade, salvar_copia)

ARQ_ULTIMOS = Path(__file__).with_name("precos_arquivos.json")
PAPIS_ULTIMOS = ("disponibilidade", "excel", "precos")


def ler_ultimos():
    """Últimos arquivos enviados em cada entrada (vazios se não houver registro)."""
    try:
        dados = json.loads(ARQ_ULTIMOS.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    if not isinstance(dados, dict):
        return {}
    return {k: Path(v) for k, v in dados.items()
            if k in PAPIS_ULTIMOS and isinstance(v, str) and v.strip()}


def gravar_ultimos(selecoes):
    """Registra os caminhos atuais para restaurar na próxima abertura."""
    try:
        dados = {k: str(v) for k, v in selecoes.items()
                 if k in PAPIS_ULTIMOS and v}
        ARQ_ULTIMOS.write_text(json.dumps(dados, ensure_ascii=False, indent=2) + "\n",
                               encoding="utf-8")
    except OSError:
        pass  # sem persistência o fluxo continua; só não restaura na próxima vez


def rotulo(texto, classe=None):
    item = Gtk.Label(label=texto, xalign=0)
    item.set_line_wrap(True)
    if classe:
        item.get_style_context().add_class(classe)
    return item


def botao(texto, acao, classe=None):
    item = Gtk.Button(label=texto)
    item.connect("clicked", acao)
    if classe:
        item.get_style_context().add_class(classe)
    return item


def arquivo(janela, titulo, extensao, salvar=False, nome=None):
    action = Gtk.FileChooserAction.SAVE if salvar else Gtk.FileChooserAction.OPEN
    dialog = Gtk.FileChooserNative.new(titulo, janela, action, "Salvar" if salvar else "Abrir", "Cancelar")
    filtro = Gtk.FileFilter()
    filtro.set_name(extensao.upper())
    filtro.add_pattern("*." + extensao)
    filtro.add_pattern("*." + extensao.upper())
    dialog.add_filter(filtro)
    if nome:
        dialog.set_current_name(nome)
    caminho = Path(dialog.get_filename()) if dialog.run() == Gtk.ResponseType.ACCEPT else None
    dialog.destroy()
    if caminho and salvar and caminho.suffix.lower() != "." + extensao:
        caminho = caminho.with_name(caminho.name + "." + extensao)
    return caminho


def brl(valor):
    if valor is None or valor == "":
        return "—"
    if isinstance(valor, (int, float, Decimal)):
        return "R$ " + f"{valor:,.2f}".translate(str.maketrans(",.", ".,"))
    return str(valor)


class MapaPDF(Gtk.Dialog):
    def __init__(self, pai, path, modo, pagina):
        super().__init__(title="Marcar coluna no PDF", transient_for=pai, modal=True)
        self.set_default_size(940, 580)
        self.add_button("Cancelar", Gtk.ResponseType.CANCEL)
        self.add_button("Usar faixa", Gtk.ResponseType.OK).set_sensitive(False)
        self.doc = fitz.open(path)
        self.pagina = min(pagina, len(self.doc))
        self.faixa = None
        self.inicio = None
        self.modo = modo
        area = self.get_content_area()
        area.set_border_width(14)
        area.set_spacing(8)
        self.instrucao = rotulo(f"Arraste sobre a largura da coluna {modo}. Inclua todos os dígitos e evite colunas vizinhas.")
        area.pack_start(self.instrucao, False, False, 0)
        barra = Gtk.Box(spacing=8)
        barra.pack_start(botao("Anterior", lambda _: self.render(self.pagina - 1)), False, False, 0)
        barra.pack_start(botao("Próxima", lambda _: self.render(self.pagina + 1)), False, False, 0)
        self.pagina_label = rotulo("")
        barra.pack_start(self.pagina_label, False, False, 0)
        area.pack_start(barra, False, False, 0)
        scroll = Gtk.ScrolledWindow()
        self.imagem = Gtk.Image()
        self.canvas = Gtk.EventBox()
        self.canvas.add(self.imagem)
        self.canvas.add_events(Gdk.EventMask.BUTTON_PRESS_MASK | Gdk.EventMask.BUTTON_RELEASE_MASK |
                               Gdk.EventMask.BUTTON1_MOTION_MASK)
        self.canvas.connect("button-press-event", self.press)
        self.canvas.connect("button-release-event", self.release)
        self.canvas.connect("motion-notify-event", self.motion)
        overlay = Gtk.Overlay(halign=Gtk.Align.START, valign=Gtk.Align.START)
        overlay.add(self.canvas)
        self.marcador = Gtk.Box(halign=Gtk.Align.START, valign=Gtk.Align.FILL, no_show_all=True)
        css = Gtk.CssProvider()
        css.load_from_data(b"box { background-color: rgba(26, 115, 212, 0.30); "
                           b"border-left: 1px solid #1a73d4; border-right: 1px solid #1a73d4; }")
        self.marcador.get_style_context().add_provider(css, Gtk.STYLE_PROVIDER_PRIORITY_APPLICATION)
        overlay.add_overlay(self.marcador)
        overlay.set_overlay_pass_through(self.marcador, True)
        scroll.add(overlay)
        area.pack_start(scroll, True, True, 0)
        self.connect("destroy", lambda _: self.doc.close())
        self.render(self.pagina)
        self.show_all()

    def render(self, numero):
        if not 1 <= numero <= len(self.doc):
            return
        self.pagina = numero
        p = self.doc[numero - 1]
        self.escala = min(1.5, 870 / p.rect.width)
        img = p.get_pixmap(matrix=fitz.Matrix(self.escala, self.escala), alpha=False)
        self.pix = GdkPixbuf.Pixbuf.new_from_bytes(GLib.Bytes.new(img.samples), GdkPixbuf.Colorspace.RGB,
                                                   False, 8, img.width, img.height, img.stride)
        self.imagem.set_from_pixbuf(self.pix)
        self.pagina_label.set_text(f"Página {numero} de {len(self.doc)}")
        self.inicio = self.faixa = None
        self.set_response_sensitive(Gtk.ResponseType.OK, False)
        self.marcador.hide()

    def atualizar_marcador(self):
        if not self.faixa:
            self.marcador.hide()
            return
        left, right = self.faixa
        self.marcador.set_margin_start(int(left))
        self.marcador.set_size_request(max(1, int(right-left)), -1)
        self.marcador.show()

    def press(self, _widget, event):
        if event.button == 1:
            self.inicio = min(max(event.x, 0), self.pix.get_width())
            self.faixa = None
            self.set_response_sensitive(Gtk.ResponseType.OK, False)
            self.atualizar_marcador()

    def motion(self, _widget, event):
        if self.inicio is not None:
            fim = min(max(event.x, 0), self.pix.get_width())
            self.faixa = sorted((self.inicio, fim))
            self.atualizar_marcador()

    def release(self, widget, event):
        if event.button == 1 and self.inicio is not None:
            self.motion(widget, event)
            self.inicio = None
            self.set_response_sensitive(Gtk.ResponseType.OK, self.faixa[1] - self.faixa[0] >= 4)

    def pontos(self):
        return [round(item / self.escala, 2) for item in self.faixa]


class JanelaPrecos(Gtk.Window):
    def __init__(self, pai=None):
        super().__init__(title="Atualizar preços e disponibilidade", transient_for=pai, destroy_with_parent=True)
        self.set_default_size(960, 600)
        self.set_position(Gtk.WindowPosition.CENTER_ON_PARENT)
        self.pdf = self.pdf_status = self.xlsx = self.resultado = None
        self.pagina = 1
        self.csv_precos = None
        self.catalogo = {}
        self.fechada = False
        self.connect("destroy", lambda _: setattr(self, "fechada", True))
        self.perfil = {"pdf": {}, "excel": {}}
        header = Gtk.HeaderBar(title="Atualizar empreendimento", subtitle="Preços e disponibilidade no Excel atual")
        header.set_show_close_button(True)
        self.set_titlebar(header)
        header.pack_end(botao("Abrir perfil", self.abrir_perfil))
        header.pack_end(botao("Salvar perfil", self.salvar_perfil))
        header.pack_start(botao("Perfil Moment", self.moment))
        self.tabs = Gtk.Notebook()
        self.add(self.tabs)
        scroll = Gtk.ScrolledWindow()
        self.config = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=12, border_width=20)
        scroll.add(self.config)
        self.tabs.append_page(scroll, Gtk.Label(label="1. Arquivos e colunas"))
        titulo = rotulo("Atualize preços e status por unidade", "title")
        titulo.set_markup("<big><b>Atualize preços e status por unidade</b></big>")
        self.config.pack_start(titulo, False, False, 0)
        self.config.pack_start(rotulo("Envie cada arquivo do empreendimento na sua entrada: pelo botão ou arrastando o arquivo para o espaço dele. Confira as mudanças antes de salvar.", "dim-label"), False, False, 0)
        grid = Gtk.Grid(row_spacing=8, column_spacing=10)
        self.config.pack_start(grid, False, False, 0)
        self.slots = {}
        for row, (chave, titulo, extensao, descricao, vazio, escolher, definir) in enumerate((
                ("disponibilidade", "PDF de disponibilidade…", "pdf",
                 "o mapa de disponibilidade (PDF vetorial)", "Nenhum mapa selecionado",
                 self.escolher_disponibilidade, self.definir_disponibilidade),
                ("excel", "Excel atual…", "xlsx",
                 "a planilha atual do empreendimento (.xlsx)", "Nenhuma planilha selecionada",
                 self.escolher_excel, self.definir_excel),
                ("precos", "PDF de preços…", "pdf",
                 "a tabela de preços (PDF)", "Nenhum PDF selecionado",
                 self.escolher_pdf, self.definir_precos))):
            grid.attach(self._montar_slot(chave, titulo, extensao, descricao, vazio,
                                          escolher, definir), 0, row, 4, 1)
        self.faltantes = rotulo("", "dim-label")
        self.config.pack_start(self.faltantes, False, False, 0)
        self.aba = Gtk.ComboBoxText()
        self.col_unidade = Gtk.ComboBoxText()
        self.col_preco = Gtk.ComboBoxText()
        self.col_status = Gtk.ComboBoxText()
        self.col_pavimento = Gtk.ComboBoxText()
        self.col_tipo = Gtk.ComboBoxText()
        self.col_bloco = Gtk.ComboBoxText()
        self.aba.connect("changed", self.listar_colunas)
        self.inicial = Gtk.SpinButton.new_with_range(2, 1048576, 1)
        self.final = Gtk.Entry(placeholder_text="Última linha usada")
        self.modo = Gtk.ComboBoxText()
        self.modo.append("automatico", "Detectar cabeçalhos automaticamente")
        self.modo.append("manual", "Marcar colunas no PDF")
        self.modo.append("csv", "Importar CSV de preços revisados")
        self.modo.set_active_id("automatico")
        self.faixa_unidade = Gtk.Entry(placeholder_text="Ex.: 25, 55")
        self.faixa_preco = Gtk.Entry(placeholder_text="Ex.: 429, 493")
        campos = (("Aba do Excel", self.aba), ("Unidade no Excel", self.col_unidade),
                  ("Preço no Excel", self.col_preco), ("Status no Excel", self.col_status),
                  ("Pavimento no Excel", self.col_pavimento), ("Primeira linha de dados", self.inicial),
                  ("Última linha de dados", self.final), ("Leitura dos preços", self.modo),
                  ("Coluna de unidade no PDF de preços", self.faixa_unidade),
                  ("Coluna de valor total no PDF de preços", self.faixa_preco))
        for row, (name, widget) in enumerate(campos, start=3):
            grid.attach(rotulo(name), 0, row, 1, 1)
            widget.set_hexpand(True)
            grid.attach(widget, 1, row, 2, 1)
        self.marcar_unidade = botao("Marcar no PDF…", lambda _: self.marcar("unidade", self.faixa_unidade))
        self.marcar_preco = botao("Marcar no PDF…", lambda _: self.marcar("valor total", self.faixa_preco))
        grid.attach(self.marcar_unidade, 3, 11, 1, 1)
        grid.attach(self.marcar_preco, 3, 12, 1, 1)
        self.importar = botao("Escolher CSV revisado…", self.escolher_csv_precos)
        self.csv_precos_nome = rotulo("Nenhum CSV selecionado")
        grid.attach(self.importar, 0, 13, 1, 1)
        grid.attach(self.csv_precos_nome, 1, 13, 3, 1)
        self.modo.connect("changed", self.modo_alterado)
        avancado = Gtk.Expander(label="Opções para outros formatos")
        self.config.pack_start(avancado, False, False, 0)
        opcoes = Gtk.Grid(row_spacing=8, column_spacing=10, margin_top=8)
        self.padrao = Gtk.Entry(text=r"[0-9]{1,6}|[A-Z]+[ -]?[0-9]{1,6}")
        self.padrao_preco = Gtk.Entry(placeholder_text="Padrão monetário brasileiro")
        self.paginas = Gtk.Entry(placeholder_text="Ex.: 1, 2, 4 (vazio = todas)")
        self.faixa_y = Gtk.Entry(placeholder_text="Ex.: 120, 540 (vazio = página toda)")
        self.agrupar = Gtk.CheckButton(label="Agrupar palavras na mesma coluna")
        for row, (name, widget) in enumerate((("Padrão dos códigos", self.padrao), ("Padrão dos preços", self.padrao_preco),
                                               ("Páginas do PDF de preços", self.paginas), ("Faixa vertical no PDF de preços", self.faixa_y),
                                               ("Tipologia no Excel (opcional)", self.col_tipo),
                                               ("Bloco ou torre no Excel (opcional)", self.col_bloco))):
            opcoes.attach(rotulo(name), 0, row, 1, 1)
            widget.set_hexpand(True)
            opcoes.attach(widget, 1, row, 1, 1)
        opcoes.attach(self.agrupar, 1, 6, 1, 1)
        avancado.add(opcoes)
        self.config.pack_start(botao("Comparar unidades", self.conferir, "suggested-action"), False, False, 0)
        self.status = rotulo("", "dim-label")
        self.config.pack_start(self.status, False, False, 0)
        self.montar_conferencia()
        for widget in (self.aba, self.col_unidade, self.col_preco, self.col_status, self.col_pavimento,
                       self.col_tipo, self.col_bloco, self.inicial, self.final, self.faixa_unidade,
                       self.faixa_preco, self.padrao, self.padrao_preco, self.paginas, self.faixa_y):
            widget.connect("changed", self.invalidar)
        self.agrupar.connect("toggled", self.invalidar)
        self.show_all()
        self.ultimos = ler_ultimos()
        self._restaurar_ultimos()
        self.modo_alterado()

    def escolher_csv_precos(self, _):
        path = arquivo(self, "Escolher CSV com unidade, preço e página", "csv")
        if path:
            self.csv_precos = path
            self.csv_precos_nome.set_text(path.name)
            self.invalidar()

    def modo_alterado(self, *_):
        manual = self.modo.get_active_id() == "manual"
        for widget in (self.faixa_unidade, self.faixa_preco, self.marcar_unidade, self.marcar_preco):
            widget.set_sensitive(manual)
        csv_modo = self.modo.get_active_id() == "csv"
        self.importar.set_visible(csv_modo)
        self.csv_precos_nome.set_visible(csv_modo)
        self.invalidar()

    def invalidar(self, *_):
        self.resultado = None
        self.store.clear()
        self.alertas.set_text("")
        self.resumo.set_text("Compare os arquivos para ver a prévia.")
        self.exportar_btn.set_sensitive(False)
        self.csv_btn.set_sensitive(False)
        self._atualizar_faltantes()

    def montar_conferencia(self):
        box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=10, border_width=18)
        self.tabs.append_page(box, Gtk.Label(label="2. Conferência e exportação"))
        self.resumo = rotulo("")
        self.alertas = rotulo("", "dim-label")
        box.pack_start(self.resumo, False, False, 0)
        box.pack_start(self.alertas, False, False, 0)
        self.store = Gtk.ListStore(str, str, str, str, str, str, str, bool, bool, str)
        tree = Gtk.TreeView(model=self.store)
        for i, title in enumerate(("Unidade", "Pavimento", "Preço anterior", "Preço final", "Status anterior", "Status final", "Origem do status")):
            col = Gtk.TreeViewColumn(title, Gtk.CellRendererText(), text=i)
            col.set_resizable(True)
            col.set_expand(i in (2, 3, 4, 5, 6))
            tree.append_column(col)
        alternar = Gtk.CellRendererToggle()
        alternar.connect("toggled", self.alternar_limpeza)
        tree.append_column(Gtk.TreeViewColumn("Limpar preço", alternar, active=7, activatable=8, visible=8))
        sc = Gtk.ScrolledWindow()
        sc.add(tree)
        box.pack_start(sc, True, True, 0)
        bar = Gtk.Box(spacing=8)
        self.csv_btn = botao("Salvar conferência CSV…", self.salvar_csv)
        self.exportar_btn = botao("Salvar Excel atualizado…", self.exportar, "suggested-action")
        bar.pack_start(self.csv_btn, False, False, 0)
        bar.pack_end(self.exportar_btn, False, False, 0)
        box.pack_start(bar, False, False, 0)

    def msg(self, texto, erro=True):
        d = Gtk.MessageDialog(transient_for=self, modal=True,
                              message_type=Gtk.MessageType.ERROR if erro else Gtk.MessageType.INFO,
                              buttons=Gtk.ButtonsType.OK, text=texto)
        d.run()
        d.destroy()

    # ------------------------------------------- envio organizado --
    def _montar_slot(self, chave, titulo, extensao, descricao, vazio, escolher, definir):
        """Uma entrada separada por arquivo: botão, rótulo, Limpar e arrastar-e-soltar."""
        linha = Gtk.Box(spacing=8)
        linha.pack_start(botao(titulo, escolher), False, False, 0)
        nome = rotulo(vazio, "dim-label")
        nome.set_hexpand(True)
        linha.pack_start(nome, True, True, 0)
        limpar = botao("Limpar", lambda _b: self._limpar_slot(chave))
        limpar.set_sensitive(False)
        linha.pack_start(limpar, False, False, 0)
        area = Gtk.EventBox()
        area.add(linha)
        area.set_tooltip_text(f"Arraste para cá {descricao} ou use o botão ao lado.")
        alvo = Gtk.TargetEntry.new("text/uri-list", 0, 0)
        area.drag_dest_set(Gtk.DestDefaults.ALL, [alvo], Gdk.DragAction.COPY)
        area.connect("drag-data-received", self._ao_arrastar, chave)
        self.slots[chave] = {"nome": nome, "limpar": limpar, "extensao": extensao,
                             "descricao": descricao, "vazio": vazio, "definir": definir}
        return area

    def _ao_arrastar(self, _area, _ctx, _x, _y, data, _info, _tempo, chave):
        slot = self.slots[chave]
        for uri in data.get_uris():
            try:
                caminho, _host = GLib.filename_from_uri(uri)
            except Exception:  # noqa: BLE001
                continue
            if not caminho:
                continue
            caminho = Path(caminho)
            if caminho.suffix.lower() != "." + slot["extensao"]:
                self.status.set_text(f"“{caminho.name}” não é {slot['descricao']} — "
                                     f"este espaço recebe um arquivo .{slot['extensao']}.")
                continue
            slot["definir"](caminho)
            break

    def _preencher_slot(self, chave, path):
        slot = self.slots[chave]
        slot["nome"].set_text(path.name)
        slot["nome"].get_style_context().remove_class("dim-label")
        slot["nome"].set_tooltip_text(str(path))
        slot["limpar"].set_sensitive(True)
        self.ultimos[chave] = path
        gravar_ultimos(self.ultimos)

    def _limpar_slot(self, chave):
        atributo = {"disponibilidade": "pdf_status", "excel": "xlsx", "precos": "pdf"}[chave]
        setattr(self, atributo, None)
        slot = self.slots[chave]
        slot["nome"].set_text(slot["vazio"])
        slot["nome"].get_style_context().add_class("dim-label")
        slot["nome"].set_tooltip_text("")
        slot["limpar"].set_sensitive(False)
        self.ultimos.pop(chave, None)
        gravar_ultimos(self.ultimos)
        self.invalidar()

    def _atualizar_faltantes(self):
        selecoes = (("PDF de disponibilidade", self.pdf_status),
                    ("Excel atual", self.xlsx),
                    ("PDF de preços", self.pdf))
        faltando = ", ".join(nome for nome, caminho in selecoes if caminho is None)
        self.faltantes.set_text(("Falta enviar: " + faltando + ".") if faltando else
                                "Os três arquivos estão enviados — confira as colunas e compare as unidades.")

    def _restaurar_ultimos(self):
        rotulos = {"disponibilidade": "PDF de disponibilidade", "excel": "Excel atual",
                   "precos": "PDF de preços"}
        restaurados = []
        for chave, definir in (("disponibilidade", self.definir_disponibilidade),
                               ("excel", self._abrir_excel),
                               ("precos", self.definir_precos)):
            caminho = self.ultimos.get(chave)
            if caminho is None or not caminho.is_file():
                self.ultimos.pop(chave, None)
                continue
            try:
                aceito = definir(caminho)
            except Exception:  # noqa: BLE001 — arquivo movido/corrompido não bloqueia a abertura
                aceito = False
            if aceito:
                restaurados.append(rotulos[chave])
            else:
                self.ultimos.pop(chave, None)
        gravar_ultimos(self.ultimos)
        if restaurados:
            self.status.set_text("Restaurados da sessão anterior: "
                                 + ", ".join(restaurados) + ".")

    def escolher_disponibilidade(self, _):
        path = arquivo(self, "Escolher o mapa de disponibilidade", "pdf")
        if path:
            self.definir_disponibilidade(path)

    def escolher_pdf(self, _):
        path = arquivo(self, "Escolher tabela de vendas", "pdf")
        if path:
            self.definir_precos(path)

    def escolher_excel(self, _):
        path = arquivo(self, "Escolher planilha de unidades", "xlsx")
        if path:
            self._abrir_excel(path)

    def definir_disponibilidade(self, path):
        self.pdf_status = path
        self._preencher_slot("disponibilidade", path)
        self.invalidar()
        return True

    def definir_precos(self, path):
        self.pdf = path
        self.pagina = 1
        self._preencher_slot("precos", path)
        self.invalidar()
        return True

    def definir_excel(self, path):
        self.xlsx = path
        self._preencher_slot("excel", path)
        self.invalidar()
        return True

    def _abrir_excel(self, path):
        try:
            workbook = carregar_planilha(path)
        except Exception as exc:
            self.msg(str(exc))
            return False
        self.catalogo = {sheet.title: [cell.value for cell in sheet[1]] for sheet in workbook.worksheets}
        workbook.close()
        self.aba.remove_all()
        for sheet in self.catalogo:
            self.aba.append(sheet, sheet)
        if not self.aba.set_active_id(self.perfil["excel"].get("aba", "")):
            self.aba.set_active(0)
        return self.definir_excel(path)

    def listar_colunas(self, *_):
        sheet = self.aba.get_active_id()
        headers = self.catalogo.get(sheet, [])
        campos = (
            (self.col_unidade, "coluna_unidade", ("unidade", "apartamento", "código"), False),
            (self.col_preco, "coluna_preco", ("valor de venda", "valor total", "preço", "vtn"), False),
            (self.col_status, "coluna_status", ("status", "disponibilidade", "situação"), False),
            (self.col_pavimento, "coluna_pavimento", ("andar", "pavimento"), False),
            (self.col_tipo, "coluna_tipo", ("tipologia", "tipo"), True),
            (self.col_bloco, "coluna_bloco", ("bloco", "torre"), True),
        )
        for combo, key, alvos, opcional in campos:
            combo.remove_all()
            if opcional:
                combo.append("-", "Nenhuma")
                combo.set_active_id("-")
            exato = None
            parcial = None
            for i, name in enumerate(headers, 1):
                letra = get_column_letter(i)
                combo.append(letra, f"{letra}  ·  {name or '(sem título)'}")
                nome = str(name or "").strip().casefold()
                if nome in alvos and exato is None:
                    exato = letra
                elif any(x in nome for x in alvos) and parcial is None:
                    parcial = letra
            configurado = self.perfil["excel"].get(key) if self.perfil["excel"].get("aba") == sheet else None
            selecionado = configurado or exato or parcial
            if selecionado:
                combo.set_active_id(selecionado)

    def marcar(self, modo, widget):
        if not self.pdf:
            self.msg("Escolha o PDF antes de marcar a coluna.")
            return
        try:
            d = MapaPDF(self, self.pdf, modo, self.pagina)
            if d.run() == Gtk.ResponseType.OK:
                widget.set_text(", ".join(map(str, d.pontos())))
                self.pagina = d.pagina
            d.destroy()
        except Exception as exc:
            self.msg(str(exc))

    def carregar_perfil(self, path):
        try:
            perfil = json.loads(path.read_text(encoding="utf-8"))
            pdf, excel = perfil["pdf"], perfil["excel"]
            unidade, preco = pdf.get("unidade_x", []), pdf.get("preco_x", [])
            inicial = int(excel["linha_inicial"])
            modo = perfil.get("modo_preco", "manual" if unidade and preco else "automatico")
            if modo not in {"manual", "automatico", "csv"} or inicial < 2 or (
                    modo == "manual" and (len(unidade) != 2 or len(preco) != 2)):
                raise ValueError("Faixas ou linha inicial inválidas.")
        except (OSError, ValueError, TypeError, KeyError) as exc:
            self.msg(f"Não foi possível abrir o perfil. {exc}")
            return
        self.perfil = perfil
        self.modo.set_active_id(modo)
        self.faixa_unidade.set_text(", ".join(map(str, unidade)))
        self.faixa_preco.set_text(", ".join(map(str, preco)))
        self.faixa_y.set_text(", ".join(map(str, pdf.get("linhas_y", []))))
        self.paginas.set_text(", ".join(map(str, perfil.get("paginas", []))))
        self.padrao.set_text(perfil.get("padrao_unidade", r"[0-9]{1,6}"))
        self.padrao_preco.set_text(perfil.get("padrao_preco", ""))
        self.agrupar.set_active(pdf.get("agrupar_palavras", False))
        self.inicial.set_value(inicial)
        self.final.set_text(str(excel.get("linha_final", "")))
        self.aba.set_active_id(excel.get("aba", ""))
        self.listar_colunas()
        self.status.set_text("Perfil carregado. Confira as colunas e os arquivos selecionados.")
        self.invalidar()

    def moment(self, _):
        self.carregar_perfil(Path(__file__).with_name("precos_moment.json"))

    def abrir_perfil(self, _):
        path = arquivo(self, "Abrir perfil de colunas", "json")
        if path:
            self.carregar_perfil(path)

    def config_atual(self):
        def faixa(widget):
            limites = [float(x.strip()) for x in widget.get_text().split(",")]
            if len(limites) != 2 or not 0 <= limites[0] < limites[1] < float("inf"):
                raise ValueError("Informe duas coordenadas em ordem crescente, separadas por vírgula.")
            return limites

        campos = (("unidade", self.col_unidade), ("preco", self.col_preco),
                  ("status", self.col_status), ("pavimento", self.col_pavimento),
                  ("tipo", self.col_tipo), ("bloco", self.col_bloco))
        colunas = {nome: combo.get_active_id() for nome, combo in campos}
        obrigatorias = ("unidade", "preco", "status", "pavimento")
        if not self.aba.get_active_id() or not all(colunas[key] for key in obrigatorias):
            raise ValueError("Selecione a aba e as colunas de unidade, preço, status e pavimento.")
        usadas = [col for col in colunas.values() if col not in (None, "-")]
        if len(set(usadas)) != len(usadas):
            raise ValueError("Selecione uma coluna diferente para cada campo.")
        padrao = self.padrao.get_text()
        if not padrao.strip():
            raise ValueError("Informe o padrão dos códigos de unidade.")
        re.compile(padrao)
        modo = self.modo.get_active_id()
        pdf = self.perfil["pdf"] | {"agrupar_palavras": self.agrupar.get_active()}
        if modo == "manual":
            pdf |= {"unidade_x": faixa(self.faixa_unidade), "preco_x": faixa(self.faixa_preco)}
        if self.faixa_y.get_text().strip():
            pdf["linhas_y"] = faixa(self.faixa_y)
        else:
            pdf.pop("linhas_y", None)
        excel = self.perfil["excel"] | {"aba": self.aba.get_active_id(),
                                       "linha_inicial": self.inicial.get_value_as_int()}
        for nome, col in colunas.items():
            excel["coluna_" + nome] = col if col not in (None, "-") else None
        excel.pop("linha_final", None)
        if self.final.get_text().strip():
            excel["linha_final"] = int(self.final.get_text())
        config = self.perfil | {"pdf": pdf, "excel": excel, "padrao_unidade": padrao, "modo_preco": modo}
        config.pop("paginas", None)
        config.pop("padrao_preco", None)
        if self.paginas.get_text().strip():
            config["paginas"] = [int(i) for i in self.paginas.get_text().split(",")]
        if self.padrao_preco.get_text().strip():
            config["padrao_preco"] = self.padrao_preco.get_text()
            re.compile(config["padrao_preco"])
        return config

    def salvar_perfil(self, _):
        try:
            perfil = self.config_atual()
            path = arquivo(self, "Salvar perfil de colunas", "json", True, "perfil_precos.json")
            if path:
                with path.open("x", encoding="utf-8") as stream:
                    json.dump(perfil, stream, ensure_ascii=False, indent=2)
                    stream.write("\n")
        except (ValueError, OSError, re.error) as exc:
            self.msg(str(exc))

    def conferir(self, _):
        try:
            if not self.pdf or not self.pdf_status or not self.xlsx:
                raise ValueError("Escolha o PDF de disponibilidade, o Excel atual e o PDF de preços.")
            if self.pdf.resolve() == self.pdf_status.resolve():
                raise ValueError("Escolha arquivos distintos para disponibilidade e preços.")
            config = self.config_atual()
            if config["modo_preco"] == "csv" and not self.csv_precos:
                raise ValueError("Selecione o CSV revisado com os preços e as páginas do PDF.")
        except (ValueError, re.error) as exc:
            self.msg(str(exc))
            return
        pdf, xlsx, mapa = self.pdf, self.xlsx, self.pdf_status
        csv_precos = self.csv_precos if config["modo_preco"] == "csv" else None
        self.invalidar()
        self.set_sensitive(False)
        self.status.set_text("Comparando unidades…")

        def processar():
            try:
                prices, alertas = ler_precos(pdf, config, csv_precos)
                unidades = mapa_disponibilidade(mapa)
                resultado = conferir(xlsx.read_bytes(), config, prices, unidades)
                GLib.idle_add(self.mostrar, resultado, None, alertas)
            except Exception as exc:
                GLib.idle_add(self.mostrar, None, str(exc))

        threading.Thread(target=processar, daemon=True).start()

    def mostrar(self, resultado, erro, alertas=()):
        if self.fechada:
            return False
        self.set_sensitive(True)
        self.status.set_text("")
        if erro:
            self.msg(erro)
            return False
        self.resultado = resultado
        linhas = resultado.linhas
        precos = sum(r.preco is not None for r in linhas)
        status = sum(r.status is not None for r in linhas)
        garden = sum(r.garden for r in linhas)
        remover = sum(r.pode_limpar for r in linhas)
        resumo = (f"{len(linhas)} unidades · {precos} preços do PDF · {status} status do mapa · "
                  f"{garden} Gardens no pavimento 0.\n"
                  f"{remover} preços anteriores exigem revisão. Marque Limpar preço somente nas ausências verificadas. "
                  f"{len(linhas)-status} status anteriores preservados.")
        if resultado.precos_extras or resultado.status_extras:
            resumo += (f"\nFora da planilha: {len(resultado.precos_extras)} no PDF de preços, "
                       f"{len(resultado.status_extras)} no mapa.")
        self.resumo.set_text(resumo)
        self.alertas.set_text("\n".join(alertas[:4]) + (f"\nMais {len(alertas)-4} avisos de leitura." if len(alertas)>4 else ""))
        for r in linhas:
            origem = f"Pág. {r.pagina_status} · {r.criterio}" if r.status else "Ausente do mapa"
            final = r.preco if r.preco is not None else r.preco_anterior
            origem_preco = f"{brl(final)} · pág. {r.pagina_preco}" if r.pagina_preco else brl(final)
            self.store.append([r.unidade, "0 · Garden" if r.garden else str(r.pavimento if r.pavimento is not None else "—"),
                               brl(r.preco_anterior), origem_preco, str(r.status_anterior or "—"),
                               str(r.status or r.status_anterior or "—"), origem, False, r.pode_limpar, brl(r.preco_anterior)])
        self.exportar_btn.set_sensitive(True)
        self.csv_btn.set_sensitive(True)
        self.tabs.set_current_page(1)
        return False

    def alternar_limpeza(self, _renderer, path):
        row = self.store[path]
        if row[8]:
            row[7] = not row[7]
            row[3] = "Em branco (confirmado)" if row[7] else row[9]

    def limpezas_confirmadas(self):
        return {row[0] for row in self.store if row[7]}

    def salvar_csv(self, _):
        if self.resultado:
            path = arquivo(self, "Salvar conferência", "csv", True, "conferencia_precos.csv")
            if path:
                try:
                    auditoria(path, self.resultado, self.limpezas_confirmadas())
                    self.msg(f"Conferência salva em\n{path}", False)
                except (OSError, ValueError) as exc:
                    self.msg(str(exc))

    def exportar(self, _):
        if not self.resultado:
            return
        path = arquivo(self, "Salvar uma cópia atualizada", "xlsx", True, self.xlsx.stem + " - atualizado.xlsx")
        if not path:
            return
        try:
            salvar_copia(self.resultado, path, self.limpezas_confirmadas())
            self.msg(f"Planilha salva em\n{path}", False)
        except Exception as exc:
            self.msg(str(exc))
