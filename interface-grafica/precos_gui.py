"""Janela GTK para conferir e atualizar preços de venda."""
import json
import re
import threading
from decimal import Decimal
from pathlib import Path

import fitz
from gi.repository import Gdk, GdkPixbuf, GLib, Gtk
from openpyxl.utils.cell import get_column_letter

from precos_motor import auditoria, carregar_planilha, comparar, dados_pdf, salvar_copia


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
        super().__init__(title="Atualizar preços de venda", transient_for=pai, destroy_with_parent=True)
        self.set_default_size(960, 600)
        self.set_position(Gtk.WindowPosition.CENTER_ON_PARENT)
        self.pdf = self.xlsx = self.resultado = None
        self.pagina = 1
        self.catalogo = {}
        self.fechada = False
        self.connect("destroy", lambda _: setattr(self, "fechada", True))
        self.perfil = {"pdf": {}, "excel": {}}
        header = Gtk.HeaderBar(title="Atualizar preços", subtitle="Tabela de vendas PDF → Excel")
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
        titulo = rotulo("Atualize o valor de venda por unidade", "title")
        titulo.set_markup("<big><b>Atualize o valor de venda por unidade</b></big>")
        self.config.pack_start(titulo, False, False, 0)
        self.config.pack_start(rotulo("Selecione a tabela de vendas e o Excel. Confira as correspondências antes de exportar.", "dim-label"), False, False, 0)
        grid = Gtk.Grid(row_spacing=8, column_spacing=10)
        self.config.pack_start(grid, False, False, 0)
        self.pdf_nome = rotulo("Nenhum PDF selecionado")
        self.xlsx_nome = rotulo("Nenhuma planilha selecionada")
        for row, name, action, label in ((0, "Escolher PDF…", self.escolher_pdf, self.pdf_nome),
                                          (1, "Escolher Excel…", self.escolher_excel, self.xlsx_nome)):
            grid.attach(botao(name, action), 0, row, 1, 1)
            grid.attach(label, 1, row, 3, 1)
        self.aba = Gtk.ComboBoxText()
        self.col_unidade = Gtk.ComboBoxText()
        self.col_preco = Gtk.ComboBoxText()
        self.aba.connect("changed", self.listar_colunas)
        self.inicial = Gtk.SpinButton.new_with_range(2, 1048576, 1)
        self.final = Gtk.Entry(placeholder_text="Última linha usada")
        self.faixa_unidade = Gtk.Entry(placeholder_text="Ex.: 25, 55")
        self.faixa_preco = Gtk.Entry(placeholder_text="Ex.: 429, 493")
        for row, (name, widget) in enumerate((("Aba do Excel", self.aba), ("Unidade no Excel", self.col_unidade),
                ("Preço no Excel", self.col_preco), ("Primeira linha de dados", self.inicial),
                ("Última linha de dados", self.final), ("Coluna de unidade no PDF", self.faixa_unidade),
                ("Coluna de valor total no PDF", self.faixa_preco)), start=2):
            grid.attach(rotulo(name), 0, row, 1, 1)
            widget.set_hexpand(True)
            grid.attach(widget, 1, row, 2, 1)
        grid.attach(botao("Marcar no PDF…", lambda _: self.marcar("unidade", self.faixa_unidade)), 3, 7, 1, 1)
        grid.attach(botao("Marcar no PDF…", lambda _: self.marcar("valor total", self.faixa_preco)), 3, 8, 1, 1)
        avancado = Gtk.Expander(label="Opções para outros formatos")
        self.config.pack_start(avancado, False, False, 0)
        opcoes = Gtk.Grid(row_spacing=8, column_spacing=10, margin_top=8)
        self.padrao = Gtk.Entry(text=r"[0-9]{1,6}|[A-Z]+[ -]?[0-9]{1,6}")
        self.padrao_preco = Gtk.Entry(placeholder_text="Padrão monetário brasileiro")
        self.paginas = Gtk.Entry(placeholder_text="Ex.: 1, 2, 4 (vazio = todas)")
        self.faixa_y = Gtk.Entry(placeholder_text="Ex.: 120, 540 (vazio = página toda)")
        self.agrupar = Gtk.CheckButton(label="Agrupar palavras na mesma coluna")
        for row, (name, widget) in enumerate((("Padrão dos códigos", self.padrao), ("Padrão dos preços", self.padrao_preco),
                                               ("Páginas", self.paginas), ("Faixa vertical", self.faixa_y))):
            opcoes.attach(rotulo(name), 0, row, 1, 1)
            widget.set_hexpand(True)
            opcoes.attach(widget, 1, row, 1, 1)
        opcoes.attach(self.agrupar, 1, 4, 1, 1)
        avancado.add(opcoes)
        self.config.pack_start(botao("Comparar unidades", self.conferir, "suggested-action"), False, False, 0)
        self.status = rotulo("", "dim-label")
        self.config.pack_start(self.status, False, False, 0)
        self.montar_conferencia()
        for widget in (self.aba, self.col_unidade, self.col_preco, self.inicial, self.final, self.faixa_unidade,
                       self.faixa_preco, self.padrao, self.padrao_preco, self.paginas, self.faixa_y):
            widget.connect("changed", self.invalidar)
        self.agrupar.connect("toggled", self.invalidar)
        self.show_all()
        self.invalidar()

    def invalidar(self, *_):
        self.resultado = None
        self.store.clear()
        self.resumo.set_text("Compare os arquivos para ver a prévia.")
        self.exportar_btn.set_sensitive(False)
        self.csv_btn.set_sensitive(False)

    def montar_conferencia(self):
        box = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=10, border_width=18)
        self.tabs.append_page(box, Gtk.Label(label="2. Conferência e exportação"))
        self.resumo = rotulo("")
        box.pack_start(self.resumo, False, False, 0)
        self.store = Gtk.ListStore(str, str, str, str, str)
        tree = Gtk.TreeView(model=self.store)
        for i, title in enumerate(("Unidade", "Preço no Excel", "Preço no PDF", "Página", "Ação")):
            col = Gtk.TreeViewColumn(title, Gtk.CellRendererText(), text=i)
            col.set_resizable(True)
            col.set_expand(i in (1, 2, 4))
            # A ordem natural do Excel mantém unidades e andares agrupados.
            tree.append_column(col)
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

    def escolher_pdf(self, _):
        path = arquivo(self, "Escolher tabela de vendas", "pdf")
        if path:
            self.pdf = path
            self.pagina = 1
            self.pdf_nome.set_text(path.name)
            self.invalidar()

    def escolher_excel(self, _):
        path = arquivo(self, "Escolher planilha de unidades", "xlsx")
        if not path:
            return
        try:
            workbook = carregar_planilha(path)
        except Exception as exc:
            self.msg(str(exc))
            return
        self.xlsx = path
        self.catalogo = {sheet.title: [cell.value for cell in sheet[1]] for sheet in workbook.worksheets}
        workbook.close()
        self.xlsx_nome.set_text(path.name)
        self.aba.remove_all()
        for sheet in self.catalogo:
            self.aba.append(sheet, sheet)
        if not self.aba.set_active_id(self.perfil["excel"].get("aba", "")):
            self.aba.set_active(0)
        self.invalidar()

    def listar_colunas(self, *_):
        sheet = self.aba.get_active_id()
        headers = self.catalogo.get(sheet, [])
        for combo, key in ((self.col_unidade, "coluna_unidade"), (self.col_preco, "coluna_preco")):
            combo.remove_all()
            for i, name in enumerate(headers, 1):
                letra = get_column_letter(i)
                combo.append(letra, f"{letra}  ·  {name or '(sem título)'}")
                nome = str(name or "").casefold()
                alvos = ("unidade", "apartamento", "código") if key == "coluna_unidade" else ("valor de venda", "valor total", "preço", "vtn")
                if any(x in nome for x in alvos):
                    combo.set_active_id(letra)
            if self.perfil["excel"].get("aba") == sheet:
                combo.set_active_id(self.perfil["excel"].get(key, ""))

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
            unidade, preco = pdf["unidade_x"], pdf["preco_x"]
            inicial = int(excel["linha_inicial"])
            if len(unidade) != 2 or len(preco) != 2 or inicial < 2:
                raise ValueError("Faixas ou linha inicial inválidas.")
        except (OSError, ValueError, TypeError, KeyError) as exc:
            self.msg(f"Não foi possível abrir o perfil. {exc}")
            return
        self.perfil = perfil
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

        unit, price = self.col_unidade.get_active_id(), self.col_preco.get_active_id()
        if not self.aba.get_active_id() or not unit or not price or unit == price:
            raise ValueError("Selecione a aba e duas colunas diferentes no Excel.")
        padrao = self.padrao.get_text()
        if not padrao.strip():
            raise ValueError("Informe o padrão dos códigos de unidade.")
        re.compile(padrao)
        pdf = self.perfil["pdf"] | {"unidade_x": faixa(self.faixa_unidade), "preco_x": faixa(self.faixa_preco),
                                     "agrupar_palavras": self.agrupar.get_active()}
        if self.faixa_y.get_text().strip():
            pdf["linhas_y"] = faixa(self.faixa_y)
        else:
            pdf.pop("linhas_y", None)
        excel = self.perfil["excel"] | {"aba": self.aba.get_active_id(), "coluna_unidade": unit, "coluna_preco": price,
                                         "linha_inicial": self.inicial.get_value_as_int()}
        excel.pop("linha_final", None)
        if self.final.get_text().strip():
            excel["linha_final"] = int(self.final.get_text())
        config = self.perfil | {"pdf": pdf, "excel": excel, "padrao_unidade": padrao}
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
            if not self.pdf or not self.xlsx:
                raise ValueError("Escolha o PDF de vendas e a planilha de unidades.")
            config = self.config_atual()
        except (ValueError, re.error) as exc:
            self.msg(str(exc))
            return
        pdf, xlsx = self.pdf, self.xlsx
        self.invalidar()
        self.set_sensitive(False)
        self.status.set_text("Comparando unidades…")

        def processar():
            try:
                prices = dados_pdf(pdf, config)
                workbook = carregar_planilha(xlsx)
                changes, common, only = comparar(workbook[config["excel"]["aba"]], config, prices)
                GLib.idle_add(self.mostrar, (workbook, changes, common, only), None)
            except Exception as exc:
                GLib.idle_add(self.mostrar, None, str(exc))

        threading.Thread(target=processar, daemon=True).start()

    def mostrar(self, resultado, erro):
        if self.fechada:
            return False
        self.set_sensitive(True)
        self.status.set_text("")
        if erro:
            self.msg(erro)
            return False
        self.resultado = resultado
        _, changes, common, only = resultado
        remover = sum(n is None and cell.value not in (None, "") for _, cell, n, _ in changes)
        resumo = (f"{len(common)} em comum · {len(changes)-len(common)} ausentes do PDF · "
                  f"{remover} preços antigos serão removidos.")
        if only:
            resumo += f"  {len(only)} só no PDF: {', '.join(only[:12])}"
            if len(only) > 12:
                resumo += "…"
        self.resumo.set_text(resumo)
        for unit, cell, new, page in changes:
            acao = "Atualizar" if new is not None else "Limpar preço" if cell.value not in (None, "") else "Manter vazio"
            self.store.append([unit, brl(cell.value), brl(new), str(page or "—"), acao])
        self.exportar_btn.set_sensitive(True)
        self.csv_btn.set_sensitive(True)
        self.tabs.set_current_page(1)
        return False

    def salvar_csv(self, _):
        if self.resultado:
            path = arquivo(self, "Salvar conferência", "csv", True, "conferencia_precos.csv")
            if path:
                try:
                    auditoria(path, self.resultado[1])
                    self.msg(f"Conferência salva em\n{path}", False)
                except (OSError, ValueError) as exc:
                    self.msg(str(exc))

    def exportar(self, _):
        if not self.resultado:
            return
        path = arquivo(self, "Salvar uma cópia atualizada", "xlsx", True, self.xlsx.stem + " - preços atualizados.xlsx")
        if not path:
            return
        try:
            salvar_copia(*self.resultado[:2], path)
            self.msg(f"Planilha salva em\n{path}", False)
        except Exception as exc:
            self.msg(str(exc))
