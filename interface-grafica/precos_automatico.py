"""Leitura geométrica de tabelas de vendas com cabeçalhos identificáveis."""
from dataclasses import dataclass
import re
from statistics import median
import unicodedata

import fitz


UNIDADE = {"UNIDADE", "UNIDADES", "APT-BLOCO"}
VALOR = re.compile(r"(?:\d{1,3}(?:\.\d{3})+(?:,\d{2})?|\d{4,}(?:,\d{2})?)")
CODIGO = re.compile(r"(?:[A-Z]{1,4}-?)?\d{1,6}[A-Z]?")
BLOCO = re.compile(r"(?:[A-Z]{1,2}\d{0,3}|\d{1,3})")


def normalizar(texto):
    return "".join(c for c in unicodedata.normalize("NFKD", texto.upper())
                   if not unicodedata.combining(c)).strip(" ():.,")


@dataclass(frozen=True)
class Palavra:
    x0: float
    y0: float
    x1: float
    y1: float
    texto: str

    @property
    def x(self):
        return (self.x0 + self.x1) / 2

    @property
    def y(self):
        return (self.y0 + self.y1) / 2

    @property
    def n(self):
        return normalizar(self.texto)


@dataclass(frozen=True)
class Colunas:
    y: float
    unidade: float
    preco: float
    bloco: float | None
    largura: float
    altura: float


@dataclass
class Leitura:
    registros: list
    alertas: list[str]


def colunas_da_pagina(palavras, largura, altura):
    resultados = []
    for unidade in (p for p in palavras if p.n in UNIDADE):
        # Cabeçalhos podem ocupar várias linhas, mas unidade e preço
        # pertencem à mesma faixa horizontal de títulos.
        vizinhas = [p for p in palavras if abs(p.y - unidade.y) <= 15]
        financeiras = [p for p in vizinhas if p.x > unidade.x + 110]
        fortes = []
        for p in financeiras:
            if p.n == "VTN":
                fortes.append(p.x)
            if p.n in {"VALOR", "PRECO"}:
                total = [o for o in financeiras if o.n in {"TOTAL", "VENDA", "NEGOCIO"}
                         and abs(o.y-p.y) < 22 and (abs(o.x-p.x) <= 42 or
                         (abs(o.y-p.y) <= 4 and 0 <= o.x0-p.x1 <= 27)) and
                         (o.x >= p.x - 12 or abs(o.y-p.y) > 3)]
                # Exclui cabeçalhos de desconto, comissão, valor por m² e avaliação.
                proibido = any(o.n in {"M2", "M²", "DESCONTO", "AVALIACAO", "COMISSAO"}
                               and abs(o.x-p.x) < 24 and abs(o.y-p.y) < 9 for o in financeiras)
                if total and not proibido:
                    fortes.append(median([p.x, *[o.x for o in total]]))
        if not fortes:
            # "Total" isolado só é aceito como fechamento de uma grade de parcelas,
            # após outros cabeçalhos financeiros, e como última coluna.
            termos = {p.n for p in financeiras}
            if ("SINAL" in termos and ("MENSAIS" in termos or "FINANCIAMENTO" in termos)):
                ultima = max(financeiras, key=lambda p: p.x, default=None)
                if ultima and ultima.n == "TOTAL":
                    fortes = [ultima.x]
        if not fortes:
            continue
        if max(fortes) - min(fortes) > 45:
            raise ValueError(f"Há mais de uma coluna candidata a preço na altura {unidade.y:.0f}. Marque o valor desejado no modo manual.")
        blocos = [p.x for p in vizinhas if p.n in {"BLOCO", "TORRE"} and 12 < unidade.x - p.x < 180]
        if not blocos and unidade.n == "UNIDADE":
            # Algumas planilhas imprimem "UNIDADE / BLOCO" seguido da
            # coluna "BLOCO" real. O segundo rótulo é a coluna de dados.
            direita = sorted(p.x for p in vizinhas if p.n == "BLOCO" and 10 < p.x - unidade.x < 85)
            if len(direita) >= 2:
                blocos = [direita[-1]]
        resultados.append(Colunas(unidade.y, unidade.x, median(fortes), max(blocos, default=None), largura, altura))
    return resultados


def preco_da_linha(valor, unidade, palavras, colunas):
    perto = [p for p in palavras if abs(p.y - valor.y) <= 3.6]
    faixa = [p for p in perto if abs(p.x - colunas.unidade) <= 32]
    codigos = [p for p in faixa if CODIGO.fullmatch(p.n) and abs(p.x-unidade.x) < 30]
    if len(codigos) > 1:
        return None
    prefixos = [p for p in perto if p.x1 <= unidade.x0 + 1 and unidade.x0 - p.x1 <= 33
                and p.n in {"LOJA", "GARDEN", "GARDEM"}]
    item = unidade.n
    lateral = [p for p in perto if abs(p.x - unidade.x) < 64]
    if item.isdigit() and len(item) < 3:
        if any(p.n == "VAGA" and p.x > unidade.x for p in lateral):
            item = "VAGA " + item
        elif not prefixos and not any(p.n in {"GARDEN", "GARDEM", "APARTAMENTO"} for p in lateral):
            return None  # quantidade de itens em subtotal, sem uma tipologia identificável
    if prefixos:
        tipo = max(prefixos, key=lambda p: p.x).n
        item = ("LOJA " if tipo == "LOJA" else "G") + item
    elif any(p.n in {"GARDEN", "GARDEM"} and 0 < p.x - unidade.x < 90 for p in perto) and item.isdigit() and len(item) < 3:
        item = "G" + item
    inline = [p for p in perto if unidade.x1 < p.x < unidade.x1 + 65 and p.n == "BLOCO"]
    bloco = None
    if inline:
        marca = min(inline, key=lambda p: p.x)
        bloco = next((p.n for p in sorted(perto, key=lambda p: p.x)
                      if marca.x1 <= p.x0 and p.x0-marca.x1 < 13 and BLOCO.fullmatch(p.n)), None)
    return item, bloco


def faixa_leitura(palavras, cols, inicio, fim, bloco_anterior):
    banda_preco = [p for p in palavras if inicio < p.y < fim and abs(p.x - cols.preco) <= 27
                   and VALOR.fullmatch(p.texto.removeprefix("R$"))]
    banda_unidade = [p for p in palavras if inicio < p.y < fim and abs(p.x - cols.unidade) <= 28
                     and CODIGO.fullmatch(p.n)]
    bloco = bloco_anterior
    marcas = []
    if cols.bloco is not None:
        marcas = sorted((p for p in palavras if inicio < p.y < fim and abs(p.x-cols.bloco) < 27
                         and BLOCO.fullmatch(p.n)
                         and (not p.n.isdigit() or any(abs(v.y-p.y)<4 for v in banda_preco))),
                        key=lambda p:p.y)
    registros = []
    problemas = 0
    used = set()
    for valor in sorted(banda_preco, key=lambda p: p.y):
        while marcas and marcas[0].y <= valor.y + 3.6:
            bloco = marcas.pop(0).n
        vizinhos = [p for p in banda_unidade if abs(p.y - valor.y) <= 3.6]
        if not vizinhos:
            continue  # total, subtotal ou linha auxiliar
        if len(vizinhos) != 1 or vizinhos[0] in used:
            problemas += 1
            continue
        unidade = vizinhos[0]
        item = preco_da_linha(valor, unidade, palavras, cols)
        if item is None:
            continue
        used.add(unidade)
        registros.append((item[0], item[1] or bloco, valor.texto))
    return registros, problemas, bloco


def ler_automatico(path, paginas=None):
    registros, alertas = [], []
    anterior, bloco_anterior = None, None
    with fitz.open(path) as doc:
        paginas = paginas or list(range(1, len(doc) + 1))
        if any(n < 1 or n > len(doc) for n in paginas) or paginas != sorted(set(paginas)):
            raise ValueError("Informe páginas distintas em ordem crescente.")
        for numero in paginas:
            page = doc[numero - 1]
            palavras = [Palavra(*w[:5]) for w in page.get_text("words")]
            if not palavras:
                alertas.append(f"Página {numero}: sem texto selecionável.")
                anterior, bloco_anterior = None, None
                continue
            caixas = colunas_da_pagina(palavras, page.rect.width, page.rect.height)
            anterior_compativel = anterior and abs(anterior.largura-page.rect.width) < 2 and abs(anterior.altura-page.rect.height) < 2
            faixas = []
            if anterior_compativel and (not caixas or caixas[0].y > 210):
                faixas.append((anterior, 0, caixas[0].y - 12 if caixas else page.rect.height))
            for i, cols in enumerate(caixas):
                faixas.append((cols, cols.y + 5, caixas[i+1].y - 12 if i+1 < len(caixas) else page.rect.height))
            quantidade = 0
            for cols, inicio, fim in faixas:
                if cols.bloco is None:
                    bloco_anterior = None
                linhas, problemas, bloco_anterior = faixa_leitura(palavras, cols, inicio, fim, bloco_anterior)
                registros.extend((unidade, bloco, valor, numero) for unidade, bloco, valor in linhas)
                quantidade += len(linhas)
                if problemas:
                    alertas.append(f"Página {numero}: {problemas} associação(ões) ambígua(s) ignorada(s).")
            if caixas:
                anterior = caixas[-1]
            if quantidade == 0:
                alertas.append(f"Página {numero}: nenhuma linha de preço identificada automaticamente.")
    return Leitura(registros, alertas)
