#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
extrator_disponibilidade.py — v3 GENERALIZADA (arquitetura "célula-primeiro")
==============================================================================
Extrai, de um mapa de disponibilidade em PDF VETORIAL, a lista de unidades por
pavimento/bloco com o status de cada uma — SEM IA e SEM OCR — funcionando com
empreendimentos diferentes (layouts, códigos de unidade, legendas e paletas
distintas). Tudo o que o programa precisa está guardado no próprio PDF como
dados exatos: palavras com coordenadas, retângulos preenchidos em ordem de
pintura e as cores exatas de legenda e células.

Estratégias generalizadas (validadas em 19 mapas reais):
  1. CÉLULAS   — a unidade é o número dentro de uma célula do grid (retângulo
                 preenchido de tamanho de célula, inclusive branco explícito).
                 Números soltos (títulos, telefones, anos) são descartados por
                 ficarem fora de células ou dentro de caixas de texto.
  2. ÁREAS     — "77,33m²", "89,31 m²" (2 palavras), "(295,42m²)", "(147,20" +
                 "m²)", "35 m²" (inteiro + m² na MESMA linha), "43,11" (decimal
                 nu, como no Venice Park). Quando a maioria das células tem
                 área, ela é obrigatória só para números FORA de células —
                 nunca para descartar número dentro de célula de verdade.
  3. LEGENDA   — blocos de "ficha colorida + rótulo" pontuados pela FRAÇÃO de
                 rótulos que são palavras de status (LIVRE, VENDIDO, RESERVA,
                 FORA DE VENDA...); reservas: palavra-chave → ficha próxima;
                 texto colorido; por fim, agrupamento de cores ("COR 1"...).
  4. CORES     — cor amostrada da célula (algoritmo do pintor) casada com a
                 legenda por ΔE CIE Lab, com reserva por matiz (HSV) e por
                 luminância (tons neutros). As referências vêm do próprio PDF.
  4b. TONS     — quando a legenda NÃO é vetorial (legendas rasterizadas como
                 imagem ou rótulos convertidos em curvas — não são texto) ou
                 quando ela não cobre a cor de uma célula, entra a REGRA FIXA
                 DE TONS, determinística e sem IA: qualquer tom de AZUL ou
                 VERMELHO → VENDIDA; qualquer tom de AMARELO, VERDE, BEGE ou
                 CINZA → RESERVADA; branco (ou célula sem preenchimento) →
                 LIVRE. A família do tom fica registrada na Observação.
  4c. AJUSTES  — exceções por empreendimento, tabeladas no código (sem IA),
                 com o nome detectado do NOME DO ARQUIVO ou do título do PDF:
                 VENICE PARK — verde (legenda PERMUTANTE) → DISPONÍVEL e o
                 Excel/CSV ganham a coluna "Permutante" (sim/não);
                 ILLUMINATO e UNITÉ — verde (legenda "VENDA DIRETA SOLTEC",
                 canal de venda) → VENDIDA. Rótulo com "VENDA DIRETA" é
                 sempre Vendida, em qualquer empreendimento.
  5. PAVIMENTOS — 1º) pelos dígitos do código (101→1, 1503→15); 2º) por
                 cabeçalhos de seção ("8º PAVIMENTO", "TÉRREO", "COBERTURA");
                 3º) pelas bandas do desenho. Códigos curtos ("01" em célula
                 estreita) recebem o prefixo do pavimento da banda (01→501).
  6. BLOCOS    — rótulos "BLOCO A" / "Bloco - B" / "TORRE C1" casados à seção
                 mais próxima; prefixo de letra no código ("A 801"); ou título
                 da página ("DISPONIBILIDADE -BLOCO A").
  7. CÉLULAS SEM NÚMERO — frações "Cob" e lotes "GARDEN" vão para a aba
                 "Outras células", para nada ficar invisível.

Requisitos:  pip install pymupdf openpyxl
Uso:
  python extrator_disponibilidade.py mapa.pdf
  python extrator_disponibilidade.py mapa.pdf -o saida.xlsx --csv
  python extrator_disponibilidade.py mapa.pdf --config ajustes.json

Saída: planilha .xlsx (abas "Unidades", "Resumo", "Legenda", "Outras células")
e, opcionalmente, um .csv com os mesmos dados da aba "Unidades".
Restrição: vale para PDF VETORIAL. PDF digitalizado (imagem) exige OCR.
"""

from __future__ import annotations

import argparse
import colorsys
import collections
import csv
import math
import os
import re
import sys
import unicodedata
from dataclasses import dataclass, field

try:            # PyMuPDF novo (>=1.26) — evita o aviso de deprecação do "fitz"
    import pymupdf as fitz
except ImportError:
    import fitz  # PyMuPDF antigo

# ----------------------------------------------------------------------------
# Constantes gerais
# ----------------------------------------------------------------------------
CEL_W = (7.0, 160.0)          # largura mín/máx de célula de unidade (pt)
CEL_H = (5.5, 75.0)           # altura mín/máx
CEL_AREA_MAX = 6200.0         # área máx
CHIP_W = (3.0, 170.0)         # ficha de legenda
CHIP_H = (2.5, 32.0)
CHIP_AREA_MAX = 5200.0
DIST_FICHA_ROTULO = 22.0      # distância máx ficha↔rótulo
# rótulo de bloco ABAIXO das células (legenda/cartela sob o mapa): dono só da
# corrida de linhas imediatamente acima; um vão maior que isto, com mapa mais
# largo acima, inicia outra seção (p. ex. a torre acima da cartela
# "CASAS · BLOCO A" de uma folha de disponibilidade)
VAO_SECAO = 45.0
DIST_CLUSTER = 38.0           # união de fichas da mesma legenda
RAIO_FIXO = 26.0
RAIO_FATOR = 0.60
RAIO_MIN, RAIO_MAX = 16.0, 42.0
NEUTRA_S = 0.10
OFFSETS_AMOSTRA = [(0, 0), (2, 0), (-2, 0), (0, 2), (0, -2), (0, 4), (0, -4)]

RE_UNID = re.compile(r"^(?P<dig>\d{2,4})(?:[.\-](?P<apt>\d{2}))?(?P<suf>[A-Za-z]{0,3})?$")
RE_AREA_DEC = re.compile(r"^[(]?(?P<i>\d{1,3})[.,](?P<d>\d{1,2})\s*(?:m)?\s*(?:²|\^2|2)?[)]?(?P<suf>[A-Za-z]{0,2})?$")
RE_AREA_INT = re.compile(r"^[(]?(?P<i>\d{1,3})\s*m(?:²|\^2|2)?[)]?(?P<suf>[A-Za-z]{0,2})?$")
# Dígito fantasma colado à área: na extração de palavras o '2' de '2 QTOS'
# funde com a área quando elas se tocam (Vitta B 1211: '54,26m²2'). Exige
# âncora de área (m ou ²/^2/2 ou ')') antes do dígito, então '54,262'
# (3 decimais) NÃO é truncado.
RE_AREA_LIXO_DIGITO = re.compile(
    r"^(?P<base>[(]?\d{1,3}[.,]\d{1,2}\s*(?:m(?:²|\^2|2)?|(?:²|\^2|2))[)]?)[0-9](?P<suf>[A-Za-z]{0,2})$")
RE_M2 = re.compile(r"^[(]?m(?:²|\^2|2)?[)]?[.,]?$")
RE_COB_PAL = re.compile(r"^(COB|COBERT|COBERTURA|COB\.?)\.?$", re.I)
RE_COB_PREFIXO = re.compile(r"^(?P<pre>COB|COBERT|COBERTURA|PH|PENTHOUSE)[.\-_]*(?P<dig>\d{1,4})$", re.I)
RE_DIG = re.compile(r"^[\d.,\-]+$")
RE_BLOCO = re.compile(r"\b(BLOCO|Bloco|TORRE|Torre|ETAPA|Etapa)\s*[-–—]?\s*([A-Z0-9]{1,3})\b")
RE_CAB_PAV = re.compile(r"(?P<n>\d{1,2})\s*[ºo°]?\s*PAV|(?P<t>TÉRREO|TERREO|COBERTURA|SUBSOLO)", re.I)
RE_TIT_BLOCO = re.compile(r"BLOCO\s*[-–]?\s*([A-Z0-9]{1,3})\b", re.I)

PALAVRAS_STATUS = {
    "LIVRE", "DISPONIVEL", "RESERVA", "RESERVADO", "RESERVADA", "VENDA",
    "VENDAS", "VENDIDO", "VENDIDA", "BLOQUEADO", "PERMUTA", "PERMUTANTE",
    "TECNICA", "CONTRATO", "ASSINADO", "PROPOSTA", "LOCADO", "LOCACAO",
    "SOLTEC", "QUITADO", "DISTRATO", "INADIMPLENTE", "SEPARADO", "ESCRITURA",
    "CHAVE", "PRONTO", "EMPRESTIMO", "FINANCIADO", "FORA", "HOUSE", "QB",
    "URB", "ATTOS", "DECORADA", "DEC",
}
# rótulos que NUNCA são status (aparecem no mapa como elementos de desenho)
ROTULOS_NAO_STATUS = {"ELEV", "ELEVADOR", "ELEVADORES", "ESCADA", "ESCADAS",
                      "HALL", "TERRACO", "TERRACOS", "LOFT", "LOFTS", "JUNTA",
                      "PORTAL", "SOCIAL", "AREA", "AREAS", "APAE", "VIA",
                      "AVENIDA", "QUADRA", "LOJA", "LOJAS", "GARDEN", "GARDENS",
                      "PISCINA", "FEIRA", "ACESSO", "PORTARIA", "ESTACIONAMENTO",
                      "METRO", "NORTE", "SUL", "LESTE", "OESTE", "NOVACAP",
                      "ERIA", "MAX", "BURLE", "PARQUE", "DATA", "ENTREGA",
                      "AGOSTO", "JUNHO", "MAIO", "DE", "E", "A", "O", "N", "S",
                      "L", "SO", "SE", "NO", "NE", "M", "V01", "TORRE",
                      "LEGENDA", "BLOCO", "BLOC", "BLOCOS", "QUADRA"}


def normaliza(txt: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", txt)
                   if unicodedata.category(c) != "Mn").upper().strip()


def palavras_status(cfg: "Config") -> set:
    s = set(PALAVRAS_STATUS)
    s |= {normaliza(w) for w in cfg.legend_words}
    return s


def hex_rgb(txt: str) -> tuple:
    t = txt.strip().lstrip("#")
    return tuple(int(t[i:i + 2], 16) / 255.0 for i in (0, 2, 4))


def hex_rgb_str(rgb) -> str:
    return "#%02X%02X%02X" % tuple(max(0, min(255, round(c * 255))) for c in rgb)


@dataclass
class Config:
    status_colors: dict = field(default_factory=dict)
    legend_words: list = field(default_factory=list)
    unit_regex: str | None = None
    debug: bool = False
    # ajustes por empreendimento (tabela AJUSTES_EMPREENDIMENTO)
    empreendimento: str | None = None
    verde_status: str | None = None   # família VERDE vira este status (exceção)
    coluna_permutante: bool = False   # coluna "Permutante" (sim/não) no Excel/CSV

    def unit_re(self):
        if self.unit_regex:
            try:
                return re.compile(self.unit_regex)
            except re.error:
                print("[AVISO] unit_regex inválido — usando o padrão.")
        return RE_UNID


def carregar_config(caminho: str | None) -> Config:
    cfg = Config()
    if not caminho:
        return cfg
    import json
    with open(caminho, encoding="utf-8") as f:
        dados = json.load(f)
    cfg.status_colors = {str(k): hex_rgb(v) for k, v in dados.get("status_colors", {}).items()}
    cfg.legend_words = list(dados.get("legend_words", []))
    cfg.unit_regex = dados.get("unit_regex")
    return cfg


# ----------------------------------------------------------------------------
# Primitivas
# ----------------------------------------------------------------------------
@dataclass
class Tok:
    idx: int
    x0: float; y0: float; x1: float; y1: float
    texto: str
    tipo: str = "outro"          # unidade | area | m2 | marcador | outro
    dados: dict = field(default_factory=dict)
    bloco_letra: str = ""
    cob_prefixo: bool = False
    expandido: bool = False
    recuperado: bool = False     # veio de texto clipado fora do render (vetorial)

    @property
    def cx(self): return (self.x0 + self.x1) / 2
    @property
    def cy(self): return (self.y0 + self.y1) / 2
    @property
    def bbox(self): return fitz.Rect(self.x0, self.y0, self.x1, self.y1)


def _rects_dos_itens(d):
    """Rects individuais dos traços de um desenho (um caminho com muitos
    glifos tem bbox enorme mas pinta só pedaços)."""
    rects = []
    for it in d.get("items", []):
        try:
            if it[0] == "re":
                rects.append(fitz.Rect(it[1]))
            elif it[0] == "l":
                p1, p2 = fitz.Point(it[1]), fitz.Point(it[2])
                rects.append(fitz.Rect(min(p1.x, p2.x), min(p1.y, p2.y),
                                       max(p1.x, p2.x), max(p1.y, p2.y)))
            elif it[0] == "c":
                pts = [fitz.Point(p) for p in it[1:5]]
                xs = [p.x for p in pts]; ys = [p.y for p in pts]
                rects.append(fitz.Rect(min(xs), min(ys), max(xs), max(ys)))
        except Exception:
            pass
    return rects


def _caminho_retangular(d, rect) -> bool:
    """True se o path preenchido cobre TODO o bounding box — retângulo real.
    Células e fichas de legenda são retângulos ('re' único ou caminho de
    linhas ortogonais fechado que percorre exatamente a borda do bbox).
    Balões de chamada, ícones, setas e símbolos têm curvas ou vértices fora
    da borda do bbox: o bbox deles NÃO é área pintada e não pode ser usado
    como cor de célula (ex.: balão "Bloco - D" pintava células alheias)."""
    itens = d.get("items") or []
    if not itens:
        return False
    if all(it[0] == "re" for it in itens):
        return True
    if any(it[0] in ("c", "qu") for it in itens):
        return False
    xs, ys = set(), set()
    for it in itens:
        if it[0] != "l":
            return False
        p1, p2 = it[1], it[2]
        if abs(p1.x - p2.x) > 0.05 and abs(p1.y - p2.y) > 0.05:
            return False  # segmento diagonal → polígono não-retangular
        xs.add(round(p1.x, 1)); xs.add(round(p2.x, 1))
        ys.add(round(p1.y, 1)); ys.add(round(p2.y, 1))
    return (len(xs) <= 2 and len(ys) <= 2
            and abs((max(xs) - min(xs)) - rect.width) <= 1.0
            and abs((max(ys) - min(ys)) - rect.height) <= 1.0)


def formas_da_pagina(page):
    fill_f, all_f, fills_todos = [], [], []
    pw, ph = page.rect.width, page.rect.height
    brutas = []
    for d in page.get_drawings():
        rect = fitz.Rect(d["rect"])
        fill = d.get("fill")
        scissor = fitz.Rect(d["scissor"]) if d.get("scissor") else None
        if fill is not None:
            brutas.append((rect, tuple(fill), scissor,
                           _caminho_retangular(d, rect)))

    def _fora_da_pagina(rect):
        return (rect.x0 < -15 or rect.y0 < -15 or
                rect.x1 > pw + 15 or rect.y1 > ph + 15)

    # contagem de gêmeos gigantes de mesmo tamanho em offsets distintos
    area_pag = pw * ph
    gemeos = collections.defaultdict(set)
    for rect, fill, _sc, _rt in brutas:
        if rect.get_area() > 0.15 * area_pag:
            gemeos[(round(rect.width), round(rect.height))].add(
                (round(rect.x0), round(rect.y0)))

    def _fantasma(rect, fill):
        if _fora_da_pagina(rect) and (rect.width > pw * 0.6 or rect.height > ph * 0.6):
            return True
        if rect.get_area() > 0.15 * area_pag and max(fill) < 0.35:
            return True  # escuro gigante: nunca é conteúdo destes mapas
        chave = (round(rect.width), round(rect.height))
        if rect.get_area() > 0.15 * area_pag and len(gemeos[chave]) >= 2:
            return True  # cópias deslocadas do mesmo bloco: tiling fantasma
        return False

    for rect, fill, scissor, retangular in brutas:
        if _fantasma(rect, fill):
            continue
        fills_todos.append((rect, fill, scissor))  # p/ _em_balao (balões)
        if not retangular:
            continue  # balão/ícone/seta: o bbox não é área pintada
        fill_f.append((rect, fill, scissor))
    for d in page.get_drawings():
        rect = fitz.Rect(d["rect"])
        fill = d.get("fill")
        if fill is not None and not _caminho_retangular(d, rect):
            continue  # fill não-retangular (balão/ícone) não é ficha/célula
        if fill is not None or d.get("color") is not None:
            all_f.append((rect, fill, d.get("color")))
    return fill_f, all_f, fills_todos


def cor_no_ponto(formas_fill, x, y, min_lado=0.0):
    """Cor visível no ponto (topo da pilha de pintura). Com min_lado > 0,
    fills "linha" (menor lado ≤ min_lado pt — réguas/bordas de 1-2 pt
    desenhadas por cima das células) são ignorados: fundo de célula nunca
    tem menos de ~3 pt, já linhas de grade sempre têm."""
    ponto = fitz.Point(x, y)
    cor = None
    for rect, fill, scissor in formas_fill:
        if not rect.contains(ponto):
            continue
        if scissor is not None and not scissor.contains(ponto):
            continue
        if min_lado > 0.0 and min(rect.width, rect.height) <= min_lado:
            continue
        cor = fill
    return cor


def dist_ret(a, b) -> float:
    dx = max(0.0, max(a.x0 - b.x1, b.x0 - a.x1))
    dy = max(0.0, max(a.y0 - b.y1, b.y0 - a.y1))
    return math.hypot(dx, dy)


def contem_total(externa, interna, folga=1.0) -> bool:
    return (interna.x0 >= externa.x0 - folga and interna.x1 <= externa.x1 + folga and
            interna.y0 >= externa.y0 - folga and interna.y1 <= externa.y1 + folga)


# ----------------------------------------------------------------------------
# Classificação de palavras
# ----------------------------------------------------------------------------
def classificar(words, cfg: Config):
    toks = [Tok(i, w[0], w[1], w[2], w[3], w[4]) for i, w in enumerate(words)]
    ure = cfg.unit_re()

    m2_idx = {t.idx for t in toks if RE_M2.match(t.texto.strip())}

    def m2_mesma_linha(t: Tok, so_linha=False, direita=False) -> bool:
        for j in m2_idx:
            o = toks[j]
            if o.idx == t.idx:
                continue
            if direita and o.cx < t.cx:
                continue   # "m²) 4": o m² vem ANTES do número — não é área
            if abs(o.cy - t.cy) <= 4.5 and abs(o.cx - t.cx) <= 16.0:
                return True
            if so_linha:
                continue
            # m² logo abaixo do número (padrão "112,31 / m²" empilhado)
            if abs(o.cx - t.cx) <= 12.0 and 0 < (o.y0 - t.y1) <= 9.0:
                return True
        return False

    for t in toks:
        txt = t.texto.strip()
        limpo = txt.strip("( ).,;:")
        up = normaliza(limpo)
        # marcadores
        if RE_COB_PAL.match(limpo):
            t.tipo = "marcador"; t.dados = {"marcador": "COB"}; continue
        if up in {"V", "VARANDA"} and len(limpo) <= 7:
            t.tipo = "marcador"; t.dados = {"marcador": "V"}; continue
        if up.startswith("GARD") and len(limpo) <= 10:
            # GARDEN/GARDENS e variações com erro de digitação do próprio PDF
            # ("GARDEM", Vitta A) — marcador de fração sem numeração própria
            t.tipo = "marcador"; t.dados = {"marcador": "GARDEN"}; continue
        if RE_M2.match(txt):
            t.tipo = "m2"; continue
        # áreas
        mlixo = RE_AREA_LIXO_DIGITO.match(txt)
        if mlixo:
            txt = mlixo.group("base") + (mlixo.group("suf") or "")
        m = RE_AREA_DEC.match(txt)
        if m and ("," in txt or "(" in txt or m2_mesma_linha(t)):
            t.tipo = "area"
            t.dados = {"v": int(m.group("i")) + int(m.group("d")) / 10 ** len(m.group("d")),
                       "suf": (m.group("suf") or "").upper()}
            continue
        m = RE_AREA_INT.match(txt)
        if m:
            t.tipo = "area"
            t.dados = {"v": float(m.group("i")),
                       "suf": (m.group("suf") or "").upper()}
            continue
        if "," not in txt and "." not in txt and limpo.isdigit():
            # inteiro + m² na MESMA linha → área (ex.: "35 m²"); m² APENAS na
            # mesma linha — "320" com m² empilhado abaixo é número de unidade
            if len(limpo) <= 3 and m2_mesma_linha(t, so_linha=True, direita=True):
                t.tipo = "area"; t.dados = {"v": float(limpo)}; continue
            mu = ure.match(limpo)
            if mu and 2 <= len(limpo) <= 4:
                dig = mu.group("dig")
                t.tipo = "unidade"
                t.dados = {"dig": dig, "apt": mu.group("apt"), "suf": mu.group("suf") or "",
                           "numero": dig, "cob": False}
                continue
            mc = RE_COB_PREFIXO.match(limpo)
            if mc:
                dig = mc.group("dig")
                t.tipo = "unidade"
                t.dados = {"dig": dig, "apt": None, "suf": "COB", "numero": dig,
                           "cob": True}
                t.cob_prefixo = True
                continue
            continue
        # inteiro com sufixo colado ("109V", "12COB") → unidade
        mu = ure.match(limpo)
        if mu and limpo[0].isdigit() and "," not in limpo and len(limpo) <= 7:
            dig = mu.group("dig")
            t.tipo = "unidade"
            t.dados = {"dig": dig, "apt": mu.group("apt"), "suf": mu.group("suf") or "",
                       "numero": dig, "cob": bool(mu.group("suf") and
                                                  normaliza(mu.group("suf")).startswith("COB"))}
            if t.dados["suf"].upper() in {"V", "VV"}:
                t.dados["suf"] = t.dados["suf"].upper()
            continue
        # decimal com ponto: unidade "12.05" ou área "112.45 m2"
        m = RE_AREA_DEC.match(txt)
        if m and m2_mesma_linha(t) and not ure.match(limpo):
            t.tipo = "area"
            t.dados = {"v": int(m.group("i")) + int(m.group("d")) / 10 ** len(m.group("d"))}
            continue
        mu = ure.match(limpo)
        if mu and "." in limpo and len(limpo) <= 5:
            dig = mu.group("dig")
            t.tipo = "unidade"
            t.dados = {"dig": dig, "apt": mu.group("apt"), "suf": mu.group("suf") or "",
                       "numero": dig, "cob": False}
    return toks


# ----------------------------------------------------------------------------
# Células
# ----------------------------------------------------------------------------
@dataclass
class Celula:
    rect: fitz.Rect
    num_tok: Tok | None
    toks: list
    cor: tuple | None = None      # amostrada (pintor) no centro do número
    cor_hex: str = ""
    area: float | None = None
    cobertura: bool = False
    varanda: bool = False
    obs: str = ""
    pav: object = None            # int ou "TÉRREO"
    pav_dig: int | None = None
    bloco: str | None = None
    tem_celula_real: bool = False  # veio de um retângulo de preenchimento real
    eh_textbox: bool = False


def _celula_elegivel(rect: fitz.Rect) -> bool:
    return (CEL_W[0] <= rect.width <= CEL_W[1] and
            CEL_H[0] <= rect.height <= CEL_H[1] and
            rect.get_area() <= CEL_AREA_MAX)


def _textbox(toks_dentro) -> bool:
    """Caixa de texto (ex.: 'Data de Entrega') — ≥2 palavras longas ou >7 tokens."""
    longas = sum(1 for t in toks_dentro
                 if len(t.texto) >= 4 and any(c.isalpha() for c in t.texto)
                 and normaliza(t.texto) not in PALAVRAS_STATUS
                 and not RE_M2.match(t.texto))
    return longas >= 2 or len(toks_dentro) > 7


def promover_letra_prefixo(toks):
    """Códigos com letra de bloco ('A 801', 'B 1'): número curto precedido de
    UMA letra, se o padrão for sistemático (≥2 letras, ≥3 ocorrências)."""
    letras = [t for t in toks if re.match(r"^[A-Za-z]$", t.texto.strip())]
    pares = []
    for t in toks:
        limpo = t.texto.strip().strip("( ).,;:")
        if not limpo.isdigit() or not (1 <= len(limpo) <= 3):
            continue
        if t.tipo in ("unidade", "area", "m2"):
            continue
        for L in letras:
            if 0 < t.x0 - L.x1 <= 14 and abs(L.cy - t.cy) <= 6:
                pares.append((L.texto.strip().upper(), t, limpo))
                break
    por_letra = {}
    for letra, t, limpo in pares:
        por_letra.setdefault(letra, []).append((t, limpo))
    if len(por_letra) >= 2 and len(pares) >= 3:
        for letra, itens in por_letra.items():
            for t, limpo in itens:
                t.tipo = "unidade"
                t.dados = {"dig": limpo, "apt": None, "suf": "",
                           "numero": limpo, "cob": False}
                t.bloco_letra = letra


def promover_gardens_numerados(toks):
    """GARDENS com numeração própria de 1-2 dígitos (Vitta Bloco A: quadro
    'GARDENS' com células '4 / 75,73m² / GARDEM'): o dígito solto (tipo
    'outro' — RE_UNID exige 2-4 dígitos) vira unidade 'G<n>'. O prefixo G
    resolve a ambiguidade com as lojas do mesmo mapa, numeradas com zero à
    esquerda ('01'-'06').
    Exige o TRIO dígito+área+marcador GARDEN num raio curto: frações sem
    número (Solar Brasilis C — vão para 'Outras células') e unidades já
    numeradas '101 - GARDEN' (Solar A/B) não são tocadas."""
    gardens = [t for t in toks if t.tipo == "marcador"
               and t.dados.get("marcador") == "GARDEN"]
    if not gardens:
        return
    livres = [t for t in toks
              if t.tipo == "outro" and t.texto.strip().isdigit()
              and 1 <= len(t.texto.strip()) <= 2]
    if not livres:
        return
    areas = [t for t in toks if t.tipo == "area"]
    for g in gardens:
        cand = [d for d in livres
                if abs(d.cx - g.cx) <= 24.0 and abs(d.cy - g.cy) <= 18.0]
        if not cand:
            continue
        d = min(cand, key=lambda o: math.hypot(o.cx - g.cx, o.cy - g.cy))
        # assinatura da célula de garagem: área encostada ao dígito
        if not any(abs(a.cx - d.cx) <= 24.0 and abs(a.cy - d.cy) <= 18.0
                   for a in areas):
            continue
        n = "G" + d.texto.strip()
        d.tipo = "unidade"
        d.dados = {"dig": n, "apt": None, "suf": "", "numero": n,
                   "cob": False, "garagem": True}
        d.garagem = True
        livres.remove(d)


def excluir_unidades_loja(toks, avisos, pno):
    """Unidades sob um título 'LOJA(S)' são lojas, não apartamentos (Vitta
    Bloco A: '01'-'06' sob 'LOJAS', sem pavimento). O Excel de disponibilidade
    de unidades não deve contê-las — exclui da extração e avisa na GUI.
    Um rótulo 'Loja' SEM números de unidade logo abaixo (Rodrigo Muniz: loja
    real desenhada com rótulo próprio) não é afetado."""
    tits = [t for t in toks if normaliza(t.texto) in ("LOJA", "LOJAS")]
    if not tits:
        return
    tirar = []
    for ti in tits:
        for t in toks:
            if t.tipo != "unidade" or t.dados.get("garagem"):
                continue
            limpo = t.texto.strip()
            if not (limpo.isdigit() and len(limpo) <= 2):
                continue
            if ti.y1 - 2.0 <= t.cy <= ti.y1 + 42.0 \
                    and abs(t.cx - ti.cx) <= 130.0:
                tirar.append(t)
    for t in tirar:
        t.tipo = "outro"
        t.dados = {"loja": True}
    if tirar:
        avisos.append(f"pág {pno}: {len(tirar)} unidade(s) do tipo LOJA "
                      "excluída(s) — seção LOJAS do mapa")


def achar_celulas(toks, formas_fill, largura_max=None):
    """Menor retângulo de tamanho de célula que contém cada número de unidade.
    O número precisa estar ≥70% dentro do retângulo — balões/constrois que
    só RASPINHAM o número (número embaixo do balão) não contam.

    2ª chance (largura_max): mapas com recortes (terraço, vazio) desenham a
    célula como FAIXA LARGA que às vezes só contém UM número — ex. 252 pt no
    Portal do Parque I. Aceita a faixa se: altura de célula, número ≥50%
    dentro, centro do número dentro e ELA NÃO CONTÉM OUTRO número de unidade
    (senão seria célula compartilhada, caso tratado em montar_celulas)."""
    nums = [t for t in toks if t.tipo == "unidade"]
    cel_por_num = {}
    for t in nums:
        p = fitz.Point(t.cx, t.cy)
        melhor = None
        for rect, fill, scissor in formas_fill:
            if not _celula_elegivel(rect):
                continue
            inter = fitz.Rect(rect)
            inter.intersect(t.bbox)
            if inter.get_area() / max(t.bbox.get_area(), 0.01) < 0.70:
                continue
            if not rect.contains(p):
                continue
            if scissor is not None and not scissor.contains(p):
                continue
            if melhor is None or rect.get_area() < melhor.get_area():
                melhor = rect
        cel_por_num[t.idx] = melhor
    if largura_max is not None:
        for t in nums:
            if cel_por_num.get(t.idx) is not None:
                continue
            p = fitz.Point(t.cx, t.cy)
            melhor = None
            for rect, fill, scissor in formas_fill:
                if not (CEL_H[0] <= rect.height <= CEL_H[1]):
                    continue
                if not (CEL_W[0] <= rect.width <= largura_max):
                    continue
                if rect.get_area() > CEL_AREA_MAX:
                    continue
                inter = fitz.Rect(rect)
                inter.intersect(t.bbox)
                if inter.get_area() / max(t.bbox.get_area(), 0.01) < 0.50:
                    continue
                if not rect.contains(p):
                    continue
                if scissor is not None and not scissor.contains(p):
                    continue
                if melhor is None or rect.get_area() < melhor.get_area():
                    melhor = rect
            if melhor is not None:
                cel_por_num[t.idx] = melhor
    return cel_por_num


def _dono_irmao(o, irmaos):
    """Número irmão dono de um token dentro de faixa retangular compartilhada.
    Áreas seguem a ordem de leitura 'NUM (área) NUM (área)': a área pertence
    ao número à sua ESQUERDA (Villa Bianco C101: '(147,20' está 2,5 pt mais
    perto do 102 seguinte, mas é a área DO C101). Demais tokens (marcador V,
    COB…) continuam por proximidade euclidiana."""
    if o.tipo == "area":
        esq = [n for n in irmaos if n.cx <= o.cx + 2.0]
        if esq:
            return min(esq, key=lambda n: o.cx - n.cx)
    return min(irmaos, key=lambda n: math.hypot(o.cx - n.cx, o.cy - n.cy))


def _rival_contem(o, rect_proprio, nums, cel_por_num):
    """O token está contido (folga 1.5) no rect de OUTRO número, de rect
    diferente do meu? Contenção manda sobre as regras de borda: o dono do
    rect que o contém o reclama — reivindicar pela borda seria roubar."""
    for t2 in nums:
        r2 = cel_por_num.get(t2.idx)
        if r2 is None or r2 is rect_proprio:
            continue
        if contem_total(r2, o.bbox, folga=1.5):
            return True
    return False


def montar_celulas(toks, formas_fill, cel_por_num):
    """Agrupa tokens ao redor de cada número → células com dados completos."""
    usados = set()
    celulas = []
    nums = sorted([t for t in toks if t.tipo == "unidade"], key=lambda t: (round(t.cy, 1), t.cx))
    # Retângulo amplo compartilhado por 2+ números de unidade (faixa pintada de
    # uma vez no PDF): um token interno pertence ao número MAIS PRÓXIMO, não ao
    # primeiro processado — senão o marcador "V"/"COB" do vizinho é roubado.
    por_rect = collections.defaultdict(list)
    for t in nums:
        r = cel_por_num.get(t.idx)
        if r is not None:
            por_rect[id(r)].append(t)
    irmaos_de = {t.idx: irmaos
                 for irmaos in por_rect.values() if len(irmaos) >= 2
                 for t in irmaos}
    # FASE A (global, antes de qualquer captura por raio): áreas "hug"
    # (2..12 pt empilhadas, |dx|<=16) de células SEM retângulo têm posse
    # FORTE — na convenção destes mapas a área fica logo ABAIXO do número
    # dela, e o raio do número de cima (1º que processa) arrancava a área do
    # vizinho de baixo: cascata linha a linha (VENICE TORRE: 1020 levava a
    # área do 1028, o 1028 a do 1027, o 1027 a do 1026…). Todos os números
    # de fallback reclamam seus hugs ANTES do raio existir. Colisão (token
    # hug de 2 números): fica com o mais colado (menor dyb; empate → menor
    # |dx|) — independente da ordem. Tokens contidos em retângulo real são
    # preservados para a lógica de contenção das células com rect.
    rects_reais = [r for r in cel_por_num.values() if r is not None]
    hug_de = {}
    for t in nums:
        if cel_por_num.get(t.idx) is not None:
            continue  # célula com retângulo: quem decide é a contenção
        reiv = []
        for o in toks:
            if o.idx == t.idx or o.idx in usados or o.tipo != "area":
                continue
            if any(contem_total(r, o.bbox, folga=1.5) for r in rects_reais):
                continue  # dentro de célula real — contenção manda
            # número de CÉLULA REAL que EFETIVAMENTE reivindicará o token
            # (contenção, ou colado à borda do rect com intersecção >=50%)
            # tem prioridade — ele o recebe no laço principal (MOMENT 406/407:
            # '06' tem célula estreita própria e o vizinho '07', sem célula,
            # roubava as duas áreas na fase A). Rect que só fica PERTO não
            # reivindica: a fase A segue (VENICE p3 825/824 têm rect, mas
            # '32,60'/'32,33' estão 6 pt ACIMA dos rects — pertencem a
            # 826/823, que ficam acima deles)
            rival_rect = False
            for t2 in nums:
                if t2.idx == t.idx or t2.cy >= o.cy:
                    continue  # só número ACIMA do token pode ser dono pela convenção
                r2 = cel_por_num.get(t2.idx)
                if r2 is None:
                    continue
                wr = o.bbox
                if contem_total(r2, wr, folga=1.5) or (
                        dist_ret(r2, wr) <= 3.0
                        and min(r2.x1, wr.x1) - max(r2.x0, wr.x0)
                        >= 0.5 * max(wr.x1 - wr.x0, 0.01)):
                    rival_rect = True
                    break
            if rival_rect:
                continue
            dyb = abs(o.cy - t.cy)
            dxb = abs(o.cx - t.cx)
            if not (2.0 <= dyb <= 12.0 and dxb <= 16.0):
                continue
            if t.cy < o.cy:
                # estou ACIMA do token — sou o dono natural (área impressa
                # abaixo do número). Rival fallback também acima e mais
                # colado (dyb, depois |dx|) leva a posse.
                rivais = [t2 for t2 in nums if t2.idx != t.idx
                          and cel_por_num.get(t2.idx) is None
                          and t2.cy < o.cy
                          and 2.0 <= (o.cy - t2.cy) <= 12.0
                          and abs(o.cx - t2.cx) <= 16.0]
                if rivais:
                    melhor = min((o.cy - r.cy, abs(o.cx - r.cx))
                                 for r in rivais)
                    if (dyb, dxb) > melhor:
                        continue
            else:
                # estou ABAIXO (ou na linha) do token: só reclamo se NENHUM
                # número whatsoever fica acima dele (hug 2..12 ou stacked
                # 2..30, |dx|<=16) — o dono pela convenção é o de cima; sem
                # candidato acima o token é órfão de coluna e a posse forte
                # aqui evita o raio do vizinho de cima
                guardas = [t2 for t2 in nums if t2.idx != t.idx
                           and t2.cy < o.cy
                           and 2.0 <= abs(o.cy - t2.cy) <= 30.0
                           and abs(o.cx - t2.cx) <= 16.0]
                if guardas:
                    continue
            reiv.append(o); usados.add(o.idx)
        if reiv:
            hug_de[t.idx] = reiv
    for t in nums:
        rect = cel_por_num.get(t.idx)
        # raio de associação adaptativo; célula SEM retângulo usa o raio fixo
        # inteiro — o número e a área empilhada abaixo podem distar ~20 pt
        # (o fator 0.6 é para célula real, onde o rect já delimita o grupo)
        w = rect.width if rect else None
        raio = RAIO_FIXO if rect is None else max(RAIO_MIN, min(RAIO_MAX, w * RAIO_FATOR))
        grupo = [t]
        if rect is not None:
            irmaos = irmaos_de.get(t.idx, [])
            for o in toks:
                if o.idx == t.idx or o.tipo == "unidade" or o.idx in usados:
                    continue
                wr = o.bbox
                if contem_total(rect, wr, folga=1.5):
                    if irmaos:
                        dono = _dono_irmao(o, irmaos)
                        if dono is not t:
                            continue  # pertence ao número vizinho
                    grupo.append(o); usados.add(o.idx); continue
                # regras de borda (token FORA do rect): se o token já está
                # contido no rect de OUTRO número (folga 1.5), contenção manda —
                # o dono contido o reclama (MOMENT 'Cob' do 607 encostado a
                # 0,7 pt da banda do 606: não é do 606)
                if (_rival_contem(o, rect, nums, cel_por_num)):
                    continue
                # área desenhada logo fora da célula (abaixo/acima, mesma coluna)
                if o.tipo == "area" and dist_ret(rect, wr) <= 3.0:
                    interx = min(rect.x1, wr.x1) - max(rect.x0, wr.x0)
                    if interx >= 0.5 * (wr.x1 - wr.x0):
                        if irmaos:
                            dono = _dono_irmao(o, irmaos)
                            if dono is not t:
                                continue
                        grupo.append(o); usados.add(o.idx); continue
                if dist_ret(rect, wr) <= 2.0 and abs(o.cy - t.cy) <= 10:
                    if irmaos:
                        dono = _dono_irmao(o, irmaos)
                        if dono is not t:
                            continue
                    grupo.append(o); usados.add(o.idx)
        else:
            # 1ª fase (pré-computada): áreas "hug" de posse forte (FASE A global)
            grupo.extend(hug_de.get(t.idx, []))
            # 2ª fase — raio (comportamento anterior) para o restante
            for o in toks:
                if o.idx == t.idx or o.tipo == "unidade" or o.idx in usados:
                    continue
                d = math.hypot(o.cx - t.cx, o.cy - t.cy)
                if d <= raio and abs(o.cy - t.cy) <= raio:
                    grupo.append(o); usados.add(o.idx)
        cel = Celula(rect=rect if rect else t.bbox, num_tok=t, toks=grupo,
                     tem_celula_real=rect is not None)
        celulas.append(cel)
    return celulas


def _cor_celula(formas_fill, cel):
    """Cor da célula: para células com retângulo real, amostra o CENTRO DO
    RETÂNGULO (imune a glifos/balões que encostam no número); para células
    fallback (só o bbox do número), moda de 9 amostras ao redor do número,
    ignorando pretos (ícones/janelas)."""
    t = cel.num_tok
    # min_lado=2.5: ignora fills "linha" (grades/réguas de 1-2 pt) ao amostrar
    if cel.tem_celula_real and cel.rect is not None:
        r = cel.rect
        cx, cy = (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2
        c = cor_no_ponto(formas_fill, cx, cy, min_lado=2.5)
        if c is not None:
            # se o centro caiu em preto sólido (ícone), tenta 4 desvios
            if max(c) < 0.16:
                for dx, dy in ((r.width/4, 0), (-r.width/4, 0), (0, r.height/4), (0, -r.height/4)):
                    c2 = cor_no_ponto(formas_fill, cx + dx, cy + dy, min_lado=2.5)
                    if c2 is not None and max(c2) >= 0.16:
                        return c2
            return c
        # Centro vazio: célula NÃO pintada (papel). Tenta só pontos a 1/4 do
        # centro — a 25% das bordas, onde o fill do vizinho não alcança — e
        # devolve None se nada pintar ali. AMOSTRAS DE BORDA (x0+0.5, x1-0.5…)
        # ficariam no fill transbordado do vizinho e pintavam a célula alheia.
        # Última chance: amostra NO PRÓPRIO NÚMERO (faixas largas com recorte
        # no centro — terraço — têm o fill longe do centro do retângulo).
        nb = t.bbox
        extras = [(t.cx, t.cy),
                  (min(max(nb.x0 + 1.0, r.x0 + 0.5), r.x1 - 0.5), min(max(t.cy, r.y0 + 0.5), r.y1 - 0.5)),
                  (min(max(nb.x1 - 1.0, r.x0 + 0.5), r.x1 - 0.5), min(max(t.cy, r.y0 + 0.5), r.y1 - 0.5))]
        for px, py in extras:
            c2 = cor_no_ponto(formas_fill, px, py, min_lado=2.5)
            if c2 is not None:
                return c2
        for dx, dy in ((r.width/4, 0), (-r.width/4, 0), (0, r.height/4), (0, -r.height/4),
                       (r.width/6, r.height/6), (-r.width/6, -r.height/6),
                       (r.width/6, -r.height/6), (-r.width/6, r.height/6)):
            c2 = cor_no_ponto(formas_fill, cx + dx, cy + dy, min_lado=2.5)
            if c2 is not None:
                return c2
        return None
    nb = t.bbox
    xc, yc = t.cx, t.cy
    pts = [(xc, yc),
           (nb.x0 - 2, nb.y0 - 2), (nb.x1 + 2, nb.y0 - 2),
           (nb.x0 - 2, nb.y1 + 2), (nb.x1 + 2, nb.y1 + 2),
           (nb.x0 - 3, yc), (nb.x1 + 3, yc), (xc, nb.y0 - 3), (xc, nb.y1 + 3)]
    if cel.rect is not None:
        r = cel.rect
        pts = [(min(max(px, r.x0 + 0.5), r.x1 - 0.5),
                min(max(py, r.y0 + 0.5), r.y1 - 0.5)) for px, py in pts]
    # Só podem votar fills que cobrem boa parte do PRÓPRIO número (≥35% do
    # bbox dele): células vizinhas transbordam 0,5-2 pt por baixo da grade
    # preta e alcançavam as amostras de borda — pintavam a célula alheia
    # (o render mostra branco, o vetor dizia vermelho/azul). Números sobre
    # faixa/ficha ficam ≥50% dentro; transbordo de vizinho fica ≤20%.
    area_nb = max(nb.get_area(), 0.01)
    candidatas = []
    for rect, fill, scissor in formas_fill:
        if min(rect.width, rect.height) <= 2.5:
            continue
        inter = fitz.Rect(rect)
        inter.intersect(nb)
        if inter.get_area() / area_nb < 0.35:
            continue
        if scissor is not None:
            si = fitz.Rect(scissor)
            si.intersect(nb)
            if si.get_area() / area_nb < 0.35:
                continue
        candidatas.append((rect, fill))
    if not candidatas:
        return None  # papel — nada pinta o número de verdade (célula LIVRE)
    cores, pretas = [], 0
    for px, py in pts:
        # topo da pilha ENTRE as candidatas no ponto
        escolhida = None
        p = fitz.Point(px, py)
        for rect, fill in candidatas:
            if rect.contains(p):
                escolhida = fill
        if escolhida is None:
            continue
        if max(escolhida) < 0.16:
            pretas += 1
            continue  # glifo/marcador preto não é cor de célula
        cores.append(hex_rgb_str(escolhida))
    if not cores:
        return (0.0, 0.0, 0.0) if pretas else None
    cont = collections.Counter(cores)
    melhor_n = max(cont.values())
    cand = [c for c, n in cont.items() if n == melhor_n]
    p_c = fitz.Point(xc, yc)
    centro = None
    for rect, fill in candidatas:
        if rect.contains(p_c):
            centro = fill
    hx_centro = hex_rgb_str(centro) if (centro and max(centro) >= 0.16) else None
    escolhida = hx_centro if hx_centro in cand else sorted(cand)[0]
    return hex_rgb(escolhida)


def enriquecer_celulas(celulas, toks, formas_fill, cfg: Config):
    """Texto da célula, área, marcadores, cor amostrada."""
    for cel in celulas:
        t = cel.num_tok
        xc, yc = t.cx, t.cy
        cel.cor = _cor_celula(formas_fill, cel)
        cel.cor_hex = hex_rgb_str(cel.cor) if cel.cor else "#Papel"
        obs, area, cob, varanda = [], None, bool(t.dados.get("cob")), False
        if (t.dados.get("suf") or "").upper() in {"V", "VV"}:
            varanda = True
        for o in cel.toks:
            if o.idx == t.idx:
                continue
            limpo = o.texto.strip().strip("( ).,;:")
            if o.tipo == "area":
                if area is None:
                    area = o.dados["v"]
                # área com sufixo V colado ("159,09m²V") marca varanda da unidade
                if (o.dados.get("suf") or "").upper() in {"V", "VV"}:
                    varanda = True
                continue
            if o.tipo == "m2":
                continue
            if o.tipo == "marcador":
                marc = o.dados["marcador"]
                if marc == "COB": cob = True
                elif marc == "V": varanda = True
                elif marc == "GARDEN": obs.append("GARDEN")
                continue
            nt = normaliza(limpo).rstrip(".")
            if RE_COB_PAL.match(limpo):
                cob = True; continue
            if nt in {"V"}:
                varanda = True; continue
            if nt and nt not in ROTULOS_NAO_STATUS and not RE_DIG.match(limpo):
                obs.append(limpo)
        cel.area = area
        cel.cobertura = cob
        cel.varanda = varanda
        cel.obs = " ".join(obs).strip()
        # textbox? (número sem célula real e rodeado de texto)
        if cel.rect is None:
            cel.eh_textbox = True
    # posse de áreas: quem AGRUPOU a área no cluster da célula (montar_celulas)
    # é o dono — a posição relativa dentro da célula (número em cima, área
    # embaixo) é evidência mais forte que a distância bruta ao número. Em
    # grades empilhadas a área do pé da célula de cima fica MAIS PERTA do
    # número da linha de baixo, e a regra "número mais próximo" deslocava
    # todas as áreas uma linha (QPG T2: 101 herdava área de 104).
    # Só ficam sem dono as áreas não agrupadas em célula nenhuma: nessas,
    # vale o número mais próximo (limite RAIO_MAX+12).
    areas_todos = [t for t in toks if t.tipo == "area"]
    agrupadas = {a.idx: cel for cel in celulas for a in cel.toks
                 if a.tipo == "area"}
    for a in areas_todos:
        if a.idx in agrupadas:
            a.dados["dono"] = id(agrupadas[a.idx])
            continue
        melhor, d_melhor = None, None
        for cel in celulas:
            t = cel.num_tok
            d = math.hypot(a.cx - t.cx, a.cy - t.cy)
            if d_melhor is None or d < d_melhor:
                melhor, d_melhor = cel, d
        a.dados["dono"] = id(melhor) if (melhor is not None and d_melhor <= RAIO_MAX + 12) else None
    # --- ARBITRAGEM DE POSSE DA ÁREA (metragem) --------------------------------
    # Um token de área pode ser engolido pela faixa larga da célula vizinha
    # (DEMARTINI 208/308: faixa do 206/310 cobre a coluna toda) ou, ficando
    # órfão, cair no número errado (MOMENT 108/308/408; VENICE: cascatas
    # linha a linha, 909→901, 908→909…). Se existe célula SEM ÁREA NENHUMA
    # cujo número está EMPILHADO com o token (mesma coluna, 2-30 pt) e o dono
    # atual não tem ligação espacial forte com o token, a posse passa para a
    # célula carente. Nunca desloca valor de quem já exibe área própria:
    # só preenche lacunas. Critérios (determinísticos, sem IA):
    #   B1 dono sem ligação espacial com o token (|dx|>15 ou dy fora de 2..30)
    #      e candidato "colado" (2<=dy<=12, |dx|<=16, intersecção >=50%);
    #   B2 token flutua ACIMA do número do dono (>12 pt) — padrão invertido;
    #   B3 dono já tem outro token empilhado próprio (LEGIT) e o candidato
    #      está mais perto do token (dy<=12 e menor que a distância do dono);
    #   B4 mesma linha: token entre o número do dono e o do candidato na
    #      horizontal, com dono tendo token próprio empilhado.
    own = {}
    tem_area = set()  # id(cel) que já possuem algum token de área
    for a in areas_todos:
        d = a.dados.get("dono")
        if d is None:
            continue
        for cel in celulas:
            if id(cel) == d:
                own[a.idx] = cel
                tem_area.add(id(cel))
                break

    def _interx50(cel, a):
        if cel.rect is None:
            return True
        r, wr = cel.rect, a.bbox
        ix = min(r.x1, wr.x1) - max(r.x0, wr.x0)
        return ix >= 0.5 * max(wr.x1 - wr.x0, 0.01)

    # rects PRIVADOS (um único número de unidade) — contenção neles é forte
    por_rect_enr = collections.defaultdict(list)
    for cel in celulas:
        if cel.tem_celula_real and cel.rect is not None:
            por_rect_enr[id(cel.rect)].append(cel)
    rects_privados = {k for k, v in por_rect_enr.items() if len(v) == 1}

    def _geometria(cel, a):
        dyb = abs(a.cy - cel.num_tok.cy)
        dxb = abs(a.cx - cel.num_tok.cx)
        if dyb <= 3.0:
            return ("linha", dyb, dxb)     # mesma linha visual do número
        if dxb > 16:
            return None
        if 2.0 <= dyb <= 12.0:
            return ("hug", dyb, dxb)       # colado: empilhamento apertado
        if 2.0 <= dyb <= 30.0:
            return ("stacked", dyb, dxb)   # empilhado amplo
        return None

    def _legit(cel, exc_idx):
        """O dono tem OUTRO token empilhado próprio (2..30 pt, |dx|<=16)?"""
        for a in areas_todos:
            if a.idx == exc_idx or own.get(a.idx) is not cel:
                continue
            if (2.0 <= abs(a.cy - cel.num_tok.cy) <= 30
                    and abs(a.cx - cel.num_tok.cx) <= 16):
                return True
        return False

    # Cadeias de posse (padrão xadrez do VENICE: token do 804 com o 803, do
    # 803 com o 802, do 802 com o 801) precisam de MAIS DE UMA PASSADA: na
    # 1ª, o vizinho certo ainda segura token alheio (não está carente); quando
    # a 1ª passada esvazia o vizinho, a 2ª move o token dele. Um token pode
    # mudar de dono MAIS DE UMA VEZ, mas cada mudança tem de MELHORAR
    # ESTRITAMENTE a classe de ligação (hug > stacked > linha) ou a distância
    # dentro da mesma classe — monotônico, sem oscilação.
    _RANK_G = {"hug": 1, "stacked": 2, "linha": 3}
    for _passada in range(4):
        mudou = False
        for a in sorted(areas_todos, key=lambda t: (round(t.cy, 1), t.cx)):
            A = own.get(a.idx)
            if A is None:
                continue
            carentes = []
            cels_carentes = []
            for cel in celulas:
                if cel is A or id(cel) in tem_area:
                    continue  # célula já tem área — nunca deslocar
                g = _geometria(cel, a)
                if g is not None:
                    carentes.append((g, cel))
                    cels_carentes.append(cel)
            if not carentes:
                continue
            dxa = a.cx - A.num_tok.cx
            dya = a.cy - A.num_tok.cy
            legit = _legit(A, a.idx)
            eleito = None
            isento = False  # B4/B5b têm guardas próprias — ficam de fora do gate
            # B1 — dono sem ligação espacial forte com o token → hug/stacked
            if abs(dxa) > 15 or abs(dya) > 30 or abs(dya) < 2:
                hs = [(g, c) for g, c in carentes if g[0] in ("hug", "stacked")]
                if hs:
                    eleito = min(hs, key=lambda gc: (gc[0][1], gc[0][2]))
            # B2 — token ACIMA do número do dono (padrão invertido) → stacked
            if eleito is None and (A.num_tok.cy - a.cy) > 12:
                ss = [(g, c) for g, c in carentes if g[0] in ("hug", "stacked")]
                if ss:
                    eleito = min(ss, key=lambda gc: (gc[0][1], gc[0][2]))
            # B3 — dono já tem token empilhado próprio e candidato está mais
            # perto; SÓ quando o token NÃO está "hug" com o dono (|dya|<=12):
            # token colado ao dono tem posse forte e não se desaloja
            if eleito is None and legit and abs(dya) > 12:
                hs = [(g, c) for g, c in carentes
                      if g[0] in ("hug", "stacked")
                      and g[1] <= 12 and g[1] < abs(dya)]
                if hs:
                    eleito = min(hs, key=lambda gc: (gc[0][1], gc[0][2]))
            # B5 — dono com ligação fraca (12 < |dya| <= 30) e candidato próximo;
            # transfere apenas se o dono ficar com OUTRO token (não esvazia)
            if eleito is None and 12 < abs(dya) <= 30:
                hs = [(g, c) for g, c in carentes if g[0] == "hug" and g[1] <= 12]
                if hs and any(own.get(t2.idx) is A and t2.idx != a.idx
                              for t2 in areas_todos):
                    eleito = min(hs, key=lambda gc: (gc[0][1], gc[0][2]))
            # B5b — token contido no RECT PRIVADO de célula carente (1 número
            # só; faixas largas compartilhadas não contam) e dono com ligação
            # fraca, ficando com outro token: Venice p9, '53,46' dentro do
            # rect do 225 era levado pelo 226 (sem rect) a 19 pt
            if eleito is None and (abs(dya) > 12 or abs(dxa) > 15):
                cs = [(c.num_tok.cy, c) for c in cels_carentes
                      if c.tem_celula_real and c.rect is not None
                      and id(c.rect) in rects_privados
                      and contem_total(c.rect, a.bbox, folga=1.5)]
                if cs and any(own.get(t2.idx) is A and t2.idx != a.idx
                              for t2 in areas_todos):
                    eleito = (None, min(cs, key=lambda t_: t_[0])[1])
            # B4 — mesma linha do número, token entre candidato e dono; só quando
            # o token TAMBÉM está na linha do dono (dya<=4.5): se o token está
            # empilhado sob o dono (dya 5-15), ele já tem dono legítimo.
            if eleito is None and legit and abs(dya) <= 4.5:
                ls = [(g, c) for g, c in carentes if g[0] == "linha"
                      and min(c.num_tok.cx, A.num_tok.cx) < a.cx
                      < max(c.num_tok.cx, A.num_tok.cx)]
                if ls:
                    eleito = min(ls, key=lambda gc: (gc[0][2], gc[0][1]))
                    isento = True
            if eleito is None:
                continue
            B = eleito[1]
            # melhoria estrita (só para B1/B2/B3/B5 — B4/B5b têm guardas
            # próprias): a nova ligação tem de ser de classe melhor (hug <
            # stacked < linha) ou, na mesma classe, mais perto — o token pode
            # migrar em cadeia (208->203->207) sem oscilar
            if eleito[0] is not None and not isento:
                g_new = eleito[0]
                s_new = (_RANK_G[g_new[0]], g_new[1], g_new[2])
                g_cur = _geometria(A, a)
                s_cur = ((9, 10 ** 6, 10 ** 6) if g_cur is None
                         else (_RANK_G[g_cur[0]], g_cur[1], g_cur[2]))
                if s_new >= s_cur:
                    continue
            own[a.idx] = B
            mudou = True
            if a in A.toks:
                A.toks.remove(a)
            B.toks.append(a)
            a.dados["dono"] = id(B)
            tem_area.add(id(B))
            # se o dono anterior ficou sem nenhum token, volta a ser carente
            if not any(c is A for c in own.values()):
                tem_area.discard(id(A))
        if not mudou:
            break
    # a arbitragem pode ter movido tokens entre grupos: o valor provisório
    # da 1ª varredura fica obsoleto — recalcula a partir da posse final
    for cel in celulas:
        cel.area = None
    for cel in celulas:
        minhas = [a for a in areas_todos if a.dados.get("dono") == id(cel)]
        if minhas:
            xc, yc = cel.num_tok.cx, cel.num_tok.cy
            melhor_a = min(minhas, key=lambda a: math.hypot(a.cx - xc, a.cy - yc))
            cel.area = melhor_a.dados["v"]
            if (melhor_a.dados.get("suf") or "").upper() in {"V", "VV"}:
                cel.varanda = True
    return celulas


# ----------------------------------------------------------------------------
# Blocos
# ----------------------------------------------------------------------------
_MESES = {"JANEIRO", "FEVEREIRO", "MARCO", "ABRIL", "MAIO", "JUNHO", "JULHO",
          "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO",
          "JAN", "FEV", "MAR", "ABR", "MAI", "JUN", "JUL", "AGO",
          "SET", "OUT", "NOV", "DEZ"}


def _palavra_vertical(x0, y0, x1, y1, w):
    """Palavra rotacionada 90° (altura ≫ largura, comprida): 'TORRE' escrito
    de cima para baixo ao lado do código da torre (Venice Park C1/C2)."""
    return (y1 - y0) > 1.6 * (x1 - x0) and (y1 - y0) > 8.0 and len(w) >= 4


def detectar_blocos(words, titulo_bloco: str | None):
    """Rótulos 'BLOCO A' / 'Bloco - B' / 'TORRE C1' com posição.

    - Palavras VERTICAIS não entram em linhas horizontais: antes, o 'TORRE'
      rotacionado caía na mesma faixa de y de um número de unidade e formava
      rótulos falsos ('TORRE 602', 'TORRE 25') que roubavam células da torre;
    - Passada VERTICAL própria: palavra-chave rotacionada + código encostado
      acima/abaixo com sobreposição de x → 'TORRE C1';
    - Linhas com MÊS (quadro 'Data de Entrega: … JUNHO 2022') não geram
      rótulo: o 'Bloco D1' dentro do quadro de datas roubava células reais.
    """
    linhas = {}
    verticais = []
    for x0, y0, x1, y1, w, *rest in words:
        if _palavra_vertical(x0, y0, x1, y1, w):
            verticais.append((x0, y0, x1, y1, w))
            continue
        chave = round(y0 / 3.0)
        linhas.setdefault(chave, []).append((x0, y0, x1, y1, w))
    # linha de texto mais alta da página = carimbo/título (marca rótulos
    # dela para a regra da CARTULA ÚNICA em atribuir_blocos)
    chave_topo = min(linhas) if linhas else None
    rotulos = []
    for chave, itens in linhas.items():
        itens.sort()
        # segmentos: rótulos lado a lado na MESMA linha ("BLOCO A - 2º PAV
        #   [vão grande]   BLOCO C - 3º PAV", UNION) são frases independentes;
        # descrições contíguas ficam num segmento só ("LAJE TÉCNICA - BLOCO D")
        segs = [[itens[0]]]
        for it in itens[1:]:
            if it[0] - segs[-1][-1][2] > 40.0:
                segs.append([it])
            else:
                segs[-1].append(it)
        for seg in segs:
            txt = " ".join(w for *_, w in seg)
            if any(normaliza(w) in _MESES for *_, w in seg):
                continue                      # quadro de datas, não rótulo
            for m in RE_BLOCO.finditer(txt):
                # match precedido de 2+ palavras descritivas (alfabéticas, sem
                # dígitos, sem palavra-chave de bloco) é descrição/título, não
                # rótulo: "LAJE TÉCNICA - BLOCO D" da UNION. Números e códigos
                # não contam — os rótulos TORRE D1/D2 do Venice dividem a
                # linha com códigos de célula ("817 810 TORRE D1 805 TORRE
                # D2") e o próprio par "TORRE D1" não pode contar como
                # descrição do "TORRE D2" seguinte; "CRNW 511 - BLOCO A",
                # "DISPONIBILIDADE - BLOCO B" e "CASAS · BLOCO A" (1 palavra
                # descritiva antes) continuam valendo.
                if len([p for p in txt[:m.start()].split()
                        if len(p) >= 2
                        and any(ch.isalpha() for ch in p)
                        and not any(ch.isdigit() for ch in p)
                        and normaliza(p) not in
                        {"-", "–", "—", "·", "•", "|", ":",
                         "BLOCO", "TORRE", "ETAPA"}]) >= 2:
                    continue
                # "BLOCO A LOTE 1": título de página (bloco + lote), não rótulo
                if re.search(r"LOTE\b", txt[m.end():m.end() + 14],
                             re.I):
                    continue
                # bbox do trecho casado
                prefixo = txt[:m.start()].count(" ")
                sufixo = txt[:m.end()].count(" ")
                if prefixo < len(seg):
                    x0 = seg[prefixo][0]; y0 = seg[prefixo][1]
                    x1 = seg[min(sufixo, len(seg) - 1)][2]
                    y1 = seg[min(sufixo, len(seg) - 1)][3]
                    # declaração de pavimento no título ("BLOCO D - 1º PAVIMENTO",
                    # "BLOCO B - MEZANINO"): desempata células de códigos iguais
                    # em mapas lado a lado (UNION p2: as células do 1º pav do
                    # Bloco D encostam no rótulo MEZANINO do Bloco B)
                    cauda = txt[m.end():]
                    pav_txt = None
                    mp = re.search(r"(\d{1,2})\s*[ºo°]?\s*PAV", cauda, re.I)
                    if mp:
                        pav_txt = int(mp.group(1))
                    else:
                        mt = re.search(r"MEZANINO|TÉRREO|TERREO|COBERTURA",
                                       normaliza(cauda))
                        if mt:
                            pav_txt = normaliza(mt.group(0))
                            if pav_txt == "TERREO":
                                pav_txt = "TÉRREO"
                    rotulos.append({"texto": f"{m.group(1).upper()} {m.group(2).upper()}",
                                    "tipo": m.group(1).upper(),
                                    "pav_txt": pav_txt,
                                    "rect": fitz.Rect(x0, y0, x1, y1),
                                    "topo": chave == chave_topo})
    # --- rótulos verticais: palavra-chave rotacionada + código encostado ---
    for x0, y0, x1, y1, w in verticais:
        kw = w.strip(" .:,;").upper()
        # 'JUNTA' no lugar de 'TORRE': a página de térreo do Venice Park rotula
        # as seções da faixa lateral como 'JUNTA C2'/'JUNTA C3' — mesmo
        # tratamento, normalizando o nome para TORRE
        if kw not in ("BLOCO", "TORRE", "ETAPA", "JUNTA"):
            continue
        tipo_eff = "TORRE" if kw == "JUNTA" else kw
        comp = None; dcomp = None
        for x2, y2, x22, y22, w2, *rest in words:
            if (x2, y2, x22, y22, w2) == (x0, y0, x1, y1, w):
                continue
            ov = min(x1, x22) - max(x0, x2)
            if ov < 0.4 * min(x1 - x0, x22 - x2):
                continue
            w2n = w2.strip(" .:,;")
            if "," in w2 or len(w2n) > 4 or \
                    not re.fullmatch(r"[A-Za-z0-9]{1,4}", w2n):
                continue
            abaixo = y2 >= y1
            gap = (y2 - y1) if abaixo else (y0 - y22)
            if gap < -2.0 or gap > 8.0:
                # 'Bloco - C' vertical: um traço '-' entre a palavra-chave e o
                # código — aceita código até 16 pt se o vão contém só símbolos
                if gap < -2.0 or gap > 16.0:
                    continue
                lo, hi = (y1, y2) if abaixo else (y22, y0)
                meio = [ww for a, b2, c2, d2, ww, *r2 in words
                        if ww not in (w, w2)
                        and min(x1, c2) - max(x0, a) >= 0.4 * min(x1 - x0, c2 - a)
                        and lo - 0.5 <= b2 and d2 <= hi + 0.5
                        and not re.fullmatch(r"[A-Za-z0-9]+", ww.strip(" .:,;"))]
                if not meio:
                    continue
            if dcomp is None or gap < dcomp:
                comp, dcomp = (x2, y2, x22, y22, w2n), gap
        rect_v = fitz.Rect(x0, y0, x1, y1)
        texto = tipo_eff
        if comp is not None:
            texto = f"{tipo_eff} {comp[4].upper()}"
            rect_v |= fitz.Rect(comp[0], comp[1], comp[2], comp[3])
        rotulos.append({"texto": texto, "tipo": tipo_eff, "pav_txt": None,
                        "rect": rect_v, "topo": False})
    return rotulos, titulo_bloco


RE_NOME_CODIGO = re.compile(r"^(TORRE|BLOCO|ETAPA)\s+([A-Z0-9]{1,3})$")
BLOCOS_NUOS = {"TORRE", "BLOCO", "ETAPA", ""}


def reconciliar_blocos(preps, avisos):
    """Reconcilia o nome do bloco pela FAMÍLIA DE CÓDIGOS das unidades.

    Dois defeitos que a geometria sozinha não resolve em mapas com uma
    página por pavimento e as mesmas torres repetidas (ex.: Venice Park):
      1. página sem o código da torre — o rótulo vertical existe ('TORRE')
         mas o nome fica sem o código ('C1') e a mesma torre muda de nome
         entre páginas;
      2. torre sem rótulo na página — as células caem no rótulo vizinho
         ('TORRE D2' recebendo células da TORRE C3).
    A família de códigos identifica a torre: os sufixos dos códigos
    (1010 → 10) se repetem de página em página e cada torre ocupa posição
    própria no layout. Regras determinísticas, sem IA:
      - referência: bloco com código presente em ≥3 páginas; sufixo legítimo
        se aparece em ≥2 páginas diferentes;
      - suspeitas: bloco nu ('TORRE'/'BLOCO'/'ETAPA'/vazio) ou célula cujo
        (comprimento, sufixo) não é legítimo no bloco dela;
      - suspeitas são agrupadas por proximidade vertical (mesma torre) e o
        grupo só é renomeado se ≥60% dos códigos casarem com UMA torre de
        referência que também seja a mais próxima pela posição no layout.
    """
    nuvem = collections.defaultdict(lambda: collections.defaultdict(list))
    for prep in preps:
        W = prep["page"].rect.width or 1.0
        H = prep["page"].rect.height or 1.0
        for cel in prep["celulas"]:
            n = cel.num_tok.dados.get("numero", "")
            if not n.isdigit():
                continue
            nuvem[cel.bloco or ""][prep["pno"]].append(
                (cel.num_tok.cx / W, cel.num_tok.cy / H,
                 len(n), int(n) % 100, cel))
    ref, posm = {}, {}
    for b, por_pag in nuvem.items():
        if not RE_NOME_CODIGO.match(b) or len(por_pag) < 3:
            continue
        cont = collections.Counter()
        for lst in por_pag.values():
            for ls in {(l, s) for _, _, l, s, _ in lst}:
                cont[ls] += 1
        ref[b] = {ls for ls, k in cont.items() if k >= 2}
        posm[b] = {p: (sum(x for x, _, _, _, _ in lst) / len(lst),
                       sum(y for _, y, _, _, _ in lst) / len(lst))
                   for p, lst in por_pag.items()}

    def dist_pos(b, xn, yn):
        melhor = None
        for px, py in posm.get(b, {}).values():
            d = ((px - xn) ** 2 + (py - yn) ** 2) ** 0.5
            if melhor is None or d < melhor:
                melhor = d
        return melhor

    sus = collections.defaultdict(list)
    for b, por_pag in nuvem.items():
        nu = b.strip().upper()
        for pág, lst in por_pag.items():
            for xn, yn, l, s, cel in lst:
                if nu in BLOCOS_NUOS or (b in ref and (l, s) not in ref[b]):
                    sus[pág].append((yn, xn, cel, b, l, s))
    renomeadas = 0
    for pág, itens in sus.items():
        itens.sort()
        clusters, atual = [], [itens[0]]
        for it in itens[1:]:
            if it[0] - atual[-1][0] > 0.05:      # ~30 pt: outra torre
                clusters.append(atual)
                atual = [it]
            else:
                atual.append(it)
        clusters.append(atual)
        for cl in clusters:
            cand = {}
            for _, xn, _, b, l, s in cl:
                for T, legit in ref.items():
                    if T != b and (l, s) in legit:
                        cand[T] = cand.get(T, 0) + 1
            if not cand:
                continue
            xm = sum(x for _, x, _, _, _, _ in cl) / len(cl)
            ym = sum(y for y, _, _, _, _, _ in cl) / len(cl)
            dpos = {T: dist_pos(T, xm, ym) for T in cand}
            if any(d is None for d in dpos.values()):
                continue
            # só candidatos na banda de posição da torre (os códigos se
            # repetem entre torres — a posição no layout é o discriminador)
            dmin = min(dpos.values())
            banda = max(3.0 * dmin, 0.03)
            perto = [T for T, d in dpos.items() if d <= banda]
            if not perto:
                continue
            # dentro da banda, vence a maioria de votos; empate só se resolve
            # pela posição com margem CLARA (2×): os 101-109 do térreo do
            # Venice casam tanto com a TORRE C1 quanto com a TORRE D1 (9×9) —
            # a distância ao layout decide (C1 ~0.15 vs D1 ~0.40)
            v_max = max(cand[T] for T in perto)
            top = [T for T in perto if cand[T] == v_max]
            if len(top) > 1 and v_max >= 0.6 * len(cl):
                ordem = sorted(top, key=lambda T: dpos[T])
                if dpos[ordem[0]] * 2.0 <= dpos[ordem[1]]:
                    top = [ordem[0]]
            if len(top) != 1 or v_max < 0.6 * len(cl):
                continue
            T = top[0]
            origem = cl[0][3]
            if origem in posm and dpos[T] >= dist_pos(origem, xm, ym):
                continue                          # posição favorece o nome atual
            for _, _, cel, b, _, _ in cl:
                if cel.bloco != T:
                    cel.bloco = T
                    cel.obs = (cel.obs + " bloco reconciliado pela família "
                               f"de códigos (era {b or '—'})").strip()
                    renomeadas += 1
    # página com UM único nome de bloco: as células sem bloco herdam esse
    # nome (mapa de um bloco só — o rótulo longe de parte das células não
    # pode deixá-las sem bloco; ex. Solar Brasilis B/C). Com um só nome no
    # DOCUMENTO inteiro (mapa de 2 páginas, Solar B), preenche também as
    # páginas sem rótulo algum.
    todos_os_nomes = set()
    por_pag = {}
    for prep in preps:
        nomes, sem = por_pag.get(prep["pno"], (set(), []))
        for cel in prep["celulas"]:
            if cel.bloco:
                nomes.add(cel.bloco)
                todos_os_nomes.add(cel.bloco)
            else:
                sem.append(cel)
        por_pag[prep["pno"]] = (nomes, sem)
    for pno, (nomes, sem) in por_pag.items():
        if len(nomes) == 1:
            alvo = next(iter(nomes))
        elif len(todos_os_nomes) == 1:
            alvo = next(iter(todos_os_nomes))
        else:
            alvo = None
        if alvo is not None:
            for cel in sem:
                cel.bloco = alvo
    if renomeadas:
        avisos.append(f"{renomeadas} célula(s) com bloco reconciliado pela "
                      "família de códigos das unidades")
    return renomeadas


def titulo_da_pagina(page):
    """Título grande do topo — e 'BLOCO X' dentro dele, se houver."""
    ws = page.get_text("words")
    topo = [w for w in ws if w[1] < 70]
    txt = " ".join(w[4] for w in sorted(topo, key=lambda w: (w[1], w[0])))
    m = RE_TIT_BLOCO.search(txt)
    return m.group(1).upper() if m else None


def atribuir_blocos(celulas, rotulos, titulo_bloco, cfg: Config):
    # CARTULA ÚNICA (página de um bloco só): a linha de título do topo nomeia
    # exatamente um bloco X e TODO rótulo fora dela aponta para um único
    # outro bloco Y ≠ X, sem declarar pavimento — anotação da torre VIZINHA
    # desenhada na borda do mapa, não cabeçalho de seção (Vitta A: 'BLOCO B'
    # vertical na margem esquerda, colado à fileira do pav. 1; Vitta B:
    # 'BLOCO A' sob a fileira do pav. 1). Sem seção legítima, a página
    # inteira descreve o bloco do título: todas as células → X, senão o
    # rótulo vizinho captura por proximidade a fileira do pav. 1 inteira.
    # Mapas legítimos de vários blocos ficam de fora: PORTAL_DO_PARQUE II
    # traz A e B na PRÓPRIA linha de título (2 rótulos topo); UNION/Venice
    # têm ≥3 letras e rótulos de seção (com pavimento declarado); QPG não
    # tem rótulo de bloco na linha mais alta.
    _topo = [r for r in rotulos if r.get("topo")]
    if (len(_topo) == 1 and len(rotulos) >= 2
            and len(_topo[0]["texto"].split()) == 2):
        _letra_x = _topo[0]["texto"].split()[1]
        _fora = [r for r in rotulos if r is not _topo[0]]
        _letras_y = {r["texto"].split()[-1].upper() for r in _fora}
        if (len(_letras_y) == 1 and _letra_x not in _letras_y
                and all(r.get("pav_txt") is None for r in _fora)):
            for cel in celulas:
                cel.bloco = cel.num_tok.bloco_letra or _topo[0]["texto"]
            for cel in celulas:      # letra solta ('A' do código) vira o
                if cel.bloco and len(cel.bloco) <= 3 \
                        and cel.bloco.strip().upper() == _letra_x:
                    cel.bloco = _topo[0]["texto"]   # nome completo do título
            return
    # Vários rótulos distintos na página (dois mapas lado a lado, torres
    # empilhadas): a célula pertence ao rótulo MAIS PRÓXIMO, sem teto de
    # distância — em páginas assim o teto curto deixava as faixas inferiores
    # sem rótulo e elas caíam no título da página (que, com dois mapas,
    # traz a letra de UM deles — atribuindo o bloco errado a metade do mapa).
    # Com um único rótulo mantém o teto: evita que nota de rodapé distante
    # com "BLOCO X" roube células de um mapa sem título próprio.
    distintos = {r["texto"].upper() for r in rotulos}
    teto = None if len(distintos) >= 2 else 260.0

    # Mapa-pirâmide com UM rótulo BLOCO centrado sob a grade e rótulos TORRE
    # nas bordas (QPG: "BLOCO 1" embaixo, "TORRE 03" vertical à esquerda):
    # o rótulo BLOCO é o dono de topo da página e os rótulos TORRE verticais
    # só disputam as células dentro da própria banda vertical (± 45 pt) — sem
    # isso o "TORRE 03" do pav. 1 alcançava metade dos pavimentos de cima por
    # ser o rótulo mais próximo, e o nome real do prédio perdia essas células.
    dono_de_topo = None
    _blocos_kw = [r for r in rotulos if r.get("tipo") == "BLOCO"]
    if (len(_blocos_kw) == 1
            and any(r.get("tipo") == "TORRE" for r in rotulos) and celulas):
        _xs0 = min(c.num_tok.x0 for c in celulas)
        _xs1 = max(c.num_tok.x1 for c in celulas)
        _r0 = _blocos_kw[0]
        _centro_rot = (_r0["rect"].x0 + _r0["rect"].x1) / 2
        _centro_grid = (_xs0 + _xs1) / 2
        if abs(_centro_rot - _centro_grid) <= 0.10 * max(_xs1 - _xs0, 1.0):
            dono_de_topo = _r0

    def candidato(r, cel):
        rect = r["rect"]
        # TORRE VERTICAL empilhada com o dono de topo AUSENTE (a tira de
        # torres do Venice Park: 'TORRE C1'/'TORRE C3' verticais com as
        # células dos DOIS lados): o rótulo só disputa células na própria
        # banda x (±40 do centro). As células da torre abraçam o rótulo
        # (|Δx| ≤ ~25); a ponta da laje do prédio vizinho fica a ≥50 —
        # sem a banda, o rótulo da tira capturava por proximidade a seção
        # direita do Bloco B (unidades 13-15) quando o rótulo completo
        # faltava na página. No mapa-pirâmide (QPG: 'BLOCO 1' dono de topo
        # e 'TORRE 03' vertical na BORDA, células só de um lado, Δx até
        # ~72) a banda x não se aplica.
        if (r.get("tipo") == "TORRE" and rect.height > rect.width
                and dono_de_topo is None
                and abs(cel.num_tok.cx - (rect.x0 + rect.x1) / 2) > 40.0):
            return False
        if dono_de_topo is None or r is dono_de_topo:
            return True
        if rect.height <= rect.width:
            return True
        return rect.y0 - 45.0 <= cel.num_tok.cy <= rect.y1 + 45.0

    # distância efetiva: o título que DECLARA o pavimento da célula
    # ("BLOCO D - 1º PAVIMENTO" para códigos 1xx) ganha bônus; o que declara
    # pavimento DIFERENTE (ou andar nomeado, "MEZANINO") perde — desempata
    # células na costura entre mapas lado a lado. O bônO vale SÓ dentro da
    # TIRA do rótulo (as bandas de células separadas por vão > 25 pt): sem
    # isso o título "1º PAV" da tira de cima puxava as células 1xx da tira
    # de baixo (UNION p2).
    competicao = len(distintos) >= 2
    bandas_t = _bandas_de(celulas, altura_tip=16.0)
    banda_range = []
    banda_de_cel = {}
    for i, b in enumerate(bandas_t):
        banda_range.append((min(c.num_tok.cy for c in b),
                            max(c.num_tok.cy for c in b)))
        for c in b:
            banda_de_cel[id(c)] = i

    def banda_de_y(y):
        melhor, d_m = None, None
        for i, (a, b2) in enumerate(banda_range):
            d = max(a - y, y - b2, 0.0)
            if d_m is None or d < d_m:
                melhor, d_m = i, d
        return melhor

    banda_rotulo = {id(r): banda_de_y((r["rect"].y0 + r["rect"].y1) / 2)
                    for r in rotulos}

    def dist_ef(r, cel):
        d = dist_ret(r["rect"], cel.num_tok.bbox)
        ir = banda_rotulo.get(id(r))
        ic = banda_de_cel.get(id(cel))
        if competicao and ir is not None and ic is not None:
            pt = r.get("pav_txt")
            dig = cel.num_tok.dados.get("dig") or ""
            pref = dig[:-2] if len(dig) >= 3 else None
            if pt is not None and pref and pref.isdigit():
                pref_i = int(pref)
                delta_b = abs(ir - ic)
                if pt == pref_i and delta_b <= 1:
                    d -= 500.0 if delta_b == 0 else 250.0
                elif pt != pref_i and delta_b <= 1:
                    d += 500.0
        return d

    # 1ª passada: rótulo mais próximo de cada célula
    vencedor = {}
    for cel in celulas:
        melhor, d_melhor = None, None
        for r in rotulos:
            if not candidato(r, cel):
                continue
            d = dist_ef(r, cel)
            if teto is not None and dist_ret(r["rect"], cel.num_tok.bbox) > teto:
                continue
            if d_melhor is None or d < d_melhor:
                melhor, d_melhor = r, d
        vencedor[id(cel)] = melhor

    # 2ª passada: rótulo ABAIXO das células que ele venceu (legenda/cartela
    # sob o mapa, ex. "CASAS · BLOCO A" no rodapé) só é dono da CORRIDA de
    # linhas de células imediatamente acima dele. O corte acontece no primeiro
    # vão vertical alto cujo bloco de linhas acima seja um mapa MAIS LARGO
    # (contém e ultrapassa o x-span da seção de baixo) — é a torre desenhada
    # acima da cartela das casas. Vão igualmente alto entre linhas do MESMO
    # mapa (x-span igual ou menor acima) NÃO corta — mapas verticais legítimos
    # (Venice Park, QPG) têm seções afastadas com a mesma largura.
    soltos = {}   # id(célula) -> rótulo que abre mão dela
    for r in rotulos:
        vencidas = [c for c in celulas if vencedor.get(id(c)) is r
                    and r["rect"].y0 > c.num_tok.cy
                    and not c.num_tok.dados.get("garagem")]
        # (garagens fora da análise de corridas: com elas o x-span acumulado
        #  infla e o corte que devolve as torres ao rótulo de cima não abre)
        if len(vencidas) < 2:
            continue
        linhas = {}
        for c in vencidas:
            linhas.setdefault(round(c.num_tok.cy), []).append(c)
        ordem = sorted(linhas, reverse=True)   # da mais próxima da legenda p/ cima
        rx0 = rx1 = None                        # x-span acumulado da corrida
        cortou = None
        for i, cy in enumerate(ordem):
            cs = linhas[cy]
            lx0 = min(c.num_tok.x0 for c in cs)
            lx1 = max(c.num_tok.x1 for c in cs)
            if i > 0 and ordem[i - 1] - cy > VAO_SECAO and rx0 is not None \
                    and lx0 <= rx0 + 5.0 and lx1 >= rx1 - 5.0 \
                    and (lx1 - lx0) - (rx1 - rx0) > 40.0:
                cortou = cy        # acima daqui é outro mapa (mais largo)
                break
            rx0 = lx0 if rx0 is None else min(rx0, lx0)
            rx1 = lx1 if rx1 is None else max(rx1, lx1)
        if cortou is not None:
            for cy in ordem:
                if cy <= cortou:   # a linha do corte já é do mapa de cima
                    for c in linhas[cy]:
                        soltos[id(c)] = r

    for cel in celulas:
        b = None
        if cel.num_tok.bloco_letra:
            b = cel.num_tok.bloco_letra
        if b is None and cel.num_tok.dados.get("garagem"):
            # GARDEN numerado ('G1'…) herda o bloco da COLUNA de células
            # acima, na mesma faixa x — o rótulo mais próximo engana quando
            # o quadro de garagens fica sob a coluna de outro bloco (Vitta A:
            # quadro GARDENS sob a coluna 2xx do BLOCO A, com o rótulo
            # vertical 'BLOCO B' mais perto à esquerda). As células de cima
            # já foram atribuídas (ordem crescente de cy).
            acima = [c2 for c2 in celulas
                     if c2 is not cel
                     and not c2.num_tok.dados.get("garagem")
                     and c2.bloco
                     and c2.num_tok.cy < cel.num_tok.cy - 5.0
                     and not (c2.num_tok.x1 < cel.num_tok.x0 - 20.0
                              or c2.num_tok.x0 > cel.num_tok.x1 + 20.0)]
            if acima:
                viz = min(acima, key=lambda c2: dist_ret(
                    c2.num_tok.bbox, cel.num_tok.bbox))
                b = viz.bloco
        if b is None and rotulos:
            excluir = soltos.get(id(cel))
            melhor, d_melhor = None, None
            for r in rotulos:
                if r is excluir or not candidato(r, cel):
                    continue
                d = dist_ef(r, cel)
                if teto is not None and dist_ret(r["rect"], cel.num_tok.bbox) > teto:
                    continue
                if d_melhor is None or d < d_melhor:
                    melhor, d_melhor = r, d
            if melhor is not None:
                b = melhor["texto"]
        if b is None:
            b = titulo_bloco
        cel.bloco = b
    # unifica nomes curtos ('A', letra do código "A 801" ou do título) com
    # rótulos completos da mesma página ('BLOCO A') — um bloco, um nome só
    por_letra = {}
    for r in rotulos:
        partes = r["texto"].split()
        if len(partes) == 2:
            por_letra.setdefault(partes[1].upper(), partes[0].upper() + " " + partes[1].upper())
    for cel in celulas:
        if cel.bloco and len(cel.bloco) <= 3:
            cheio = por_letra.get(cel.bloco.strip().upper())
            if cheio:
                cel.bloco = cheio

    # COSTURA ENTRE MAPAS LADO A LADO (UNION): na corrida de células de uma
    # banda, as células da borda de um mapa recebiam o rótulo vizinho e os
    # códigos delas ("305"…) duplicavam os do mapa de cima. O prefixo do
    # código (dígitos do pavimento) é a assinatura da família: dentro de uma
    # banda, se o prefixo da célula difere do prefixo DOMINANTE das células
    # do PRÓPRIO bloco, ela pertence ao outro mapa — vence o rótulo com
    # maioria NO grupo do prefixo dela. Em mapas com um prefixo só (Venice:
    # todos os pavimentos 9xx lado a lado) a regra não mexe.
    if len(distintos) >= 2 and celulas:
        def _prefixo(c):
            dig = c.num_tok.dados.get("dig") or ""
            return dig[:-2] if len(dig) >= 3 else None
        for banda in _bandas_de(celulas, altura_tip=16.0):
            por_prefixo = collections.defaultdict(list)
            for c in banda:
                p = _prefixo(c)
                if p is not None and c.bloco:
                    por_prefixo[p].append(c)
            for p, grupo in por_prefixo.items():
                if len(grupo) < 3:
                    continue
                cont = collections.Counter(c.bloco for c in grupo)
                if len(cont) < 2:
                    continue
                (maj, n_maj), = cont.most_common(1)
                if n_maj <= sum(v for k, v in cont.items() if k != maj):
                    continue            # sem maioria clara — não mexe
                # o bloco minoritário do grupo tem família dominante diferente?
                dominante = {}
                for L in cont:
                    propios = [c for c in banda if c.bloco == L]
                    cps = collections.Counter(
                        _prefixo(c) for c in propios if _prefixo(c) is not None)
                    if cps:
                        dominante[L], _ = cps.most_common(1)[0]
                for c in grupo:
                    if c.bloco != maj and dominante.get(c.bloco) not in (None, p):
                        c.obs = (c.obs + " bloco ajustado pela família de "
                                 "códigos da corrida").strip()
                        c.bloco = maj


def costurar_lajes(celulas, rotulos, avisos, pno):
    """Costura as LAJES entre prédios vizinhos: pares de rótulos cujos
    ENVELOPES deixam um vão entre si, com células atribuídas a um deles
    dentro do vão.

    Três defeitos de proximidade que sobrevivem à atribuição por rótulo
    mais próximo (Venice Park):
      - célula na COSTURA entre duas torres do mesmo prédio (a fração
        "205 42,05" entre TORRE D1 e TORRE D2): o rótulo da direita fica
        alguns pontos mais perto e a captura, embora o sufixo (05)
        preenche um buraco da laje da esquerda (01-10) e não existe na
        laje pintada da direita (11-19);
      - células da PONTA da laje de um prédio (a seção direita do Bloco E:
        16, 17, 18) capturadas pelo rótulo TORRE D1 do vizinho — o sufixo
        preenche o buraco da laje do Bloco E (01-22) e está fora do
        intervalo pintado de D1 (01-10);
      - a fração da PONTA esquerda de um prédio (o "310 42,05" do Bloco B,
        encostado no vão entre os prédios A e B) capturada pelo balão do
        Bloco A — e o caso espelho: DUAS células com o mesmo código (a
        legítima, dentro do corpo, e a roubada, na ponta) no mesmo bloco.

    A LAJE de cada prédio é um intervalo contínuo de sufixos (2 últimos
    dígitos). O NÚCLEO da laje é a maior cadeia contígua de sufixos
    PINTADOS (fill ≠ branco/papel — as frações brancas têm buracos
    legítimos); o envelope do prédio é o maior aglomerado x das células
    cujo sufixo pertence ao núcleo — células com sufixo fora do núcleo
    (a seção roubada de outro prédio, a fração da costura) ficam FORA do
    envelope e o vão entre prédios vizinhos se abre. As células do vão
    são julgadas pela família de sufixos EXCLUINDO-as dos dois lados (o
    ladrão não valida o próprio roubo): muda para o lado cuja laje tem o
    sufixo como BURACO (nota 2) contra nada/estender (nota ≤ 1); 2×2 cai
    para o envelope mais próximo (margem ≥ 2×). Prédios empilhados (faixas
    verticais distintas) nunca são vizinhos. Regras determinísticas, sem
    caso de arquivo embutido.
    """
    def _pintada(c):
        # fill branco #FFFFFF (célula pintada de branco, não papel) não conta
        return c.cor is not None and not all(v >= 0.98 for v in c.cor)

    def sufixo(c):
        n = c.num_tok.dados.get("numero") or ""
        return int(n[-2:]) if len(n) >= 3 and n[-2:].isdigit() else None

    por = collections.defaultdict(list)
    for c in celulas:
        if c.num_tok and c.bloco:
            por[c.bloco].append(c)
    info = {}
    for texto, celss in por.items():
        sufs = [s for s in (sufixo(c) for c in celss) if s is not None]
        pint = [c for c in celss if _pintada(c) and sufixo(c) is not None]
        if len(sufs) < 3 or len(pint) < 2:
            continue
        # núcleo: maior cadeia contígua de sufixos pintados (vão > 4 quebra —
        # o buraco de 3 células roubadas, 16-18 da ponta do Bloco E, não
        # parte a laje 01-22 em duas cadeias)
        ufs = sorted({sufixo(c) for c in pint})
        cadeias, atual = [], [ufs[0]]
        for s in ufs[1:]:
            if s - atual[-1] > 4:
                cadeias.append(atual)
                atual = [s]
            else:
                atual.append(s)
        cadeias.append(atual)
        cd = max(cadeias, key=lambda c2: (c2[-1] - c2[0], len(c2)))
        lo, hi = cd[0], cd[-1]
        nuc = {s for s in ufs if lo <= s <= hi}
        # a laje nunca repete unidade: células pintadas com o MESMO sufixo —
        # a cópia mais distante do centro do corpo é célula capturada por
        # engano (a ponta estrangeira) e sai do envelope (v1.13)
        cxs = sorted(c.num_tok.cx for c in celss)
        med = cxs[len(cxs) // 2]
        por_suf = collections.defaultdict(list)
        for c in pint:
            por_suf[sufixo(c)].append(c)
        fica = set()
        for celss_s in por_suf.values():
            fica.add(id(min(celss_s, key=lambda c2: abs(c2.num_tok.cx - med))))
        # envelope: maior aglomerado x das células do núcleo (vão > 25 quebra)
        nuc_cels = sorted((c for c in celss
                           if sufixo(c) is not None and sufixo(c) in nuc
                           and (not _pintada(c) or id(c) in fica)),
                          key=lambda c: c.num_tok.x0)
        agl, atual = [], [nuc_cels[0]]
        for c in nuc_cels[1:]:
            if c.num_tok.x0 - max(x.num_tok.x1 for x in atual) > 25.0:
                agl.append(atual)
                atual = [c]
            else:
                atual.append(c)
        agl.append(atual)
        corpo = max(agl, key=lambda p: (len(p),
                     max(x.num_tok.x1 for x in p) - min(x.num_tok.x0 for x in p)))
        info[texto] = {
            "painted": {sufixo(c) for c in pint},
            "lo": lo, "hi": hi,
            "x0": min(c.num_tok.x0 for c in corpo),
            "x1": max(c.num_tok.x1 for c in corpo),
            "y0": min(c.num_tok.cy for c in celss),
            "y1": max(c.num_tok.cy for c in celss),
        }
    if len(info) < 2:
        return 0

    def nota(T, s):
        d = info[T]
        S = d["painted"]
        if s in S:
            return 0            # a laje do T já tem esse número pintado
        if S and d["lo"] <= s <= d["hi"]:
            return 2            # preenche buraco da laje do T
        if S and (s == d["hi"] + 1 or s == d["lo"] - 1):
            return 1            # estende a laje do T
        return 0

    nomes = list(info)
    movidas = 0
    for i, U in enumerate(nomes):
        iu = info[U]
        for V in nomes[i + 1:]:
            iv = info[V]
            # prédios empilhados (faixas verticais distintas) não se tocam
            if iu["y1"] < iv["y0"] - 10.0 or iv["y1"] < iu["y0"] - 10.0:
                continue
            if iu["x1"] < iv["x0"]:
                esq, dir_ = U, V
            elif iv["x1"] < iu["x0"]:
                esq, dir_ = V, U
            else:
                continue
            le, ri = info[esq], info[dir_]
            if ri["x0"] - le["x1"] < 12.0:
                continue
            # vizinhança: nenhum outro prédio da mesma faixa vertical tem
            # envelope estritamente entre os dois (senão o par não é a
            # fronteira real — o vizinho de além é o dono do vão)
            if any(W not in (U, V)
                   and info[W]["x0"] > le["x1"] and info[W]["x1"] < ri["x0"]
                   and info[W]["y0"] < max(iu["y1"], iv["y1"])
                   and info[W]["y1"] > min(iu["y0"], iv["y0"])
                   for W in nomes):
                continue
            go = [c for c in celulas
                  if c.num_tok and c.bloco in (U, V)
                  and sufixo(c) is not None
                  and le["x1"] < c.num_tok.cx < ri["x0"]]
            if not go:
                continue
            for c in go:
                s = sufixo(c)
                e, dd = nota(esq, s), nota(dir_, s)
                alvo = None
                if e == 2 and dd == 0:
                    alvo = esq
                elif dd == 2 and e == 0:
                    alvo = dir_
                elif e == 2:
                    # 2×2: a célula é ≥2× mais perto de um dos envelopes
                    de = c.num_tok.cx - le["x1"]
                    di = ri["x0"] - c.num_tok.cx
                    if di >= 2.0 * de:
                        alvo = esq
                    elif de >= 2.0 * di:
                        alvo = dir_
                if alvo and alvo != c.bloco:
                    era = c.bloco
                    c.bloco = alvo
                    c.obs = (c.obs + " bloco corrigido pela costura da laje "
                             f"(era {era})").strip()
                    movidas += 1
    if movidas:
        avisos.append(f"pág {pno}: {movidas} célula(s) com bloco corrigido "
                      "pela costura da laje entre prédios vizinhos")
    return movidas


# ----------------------------------------------------------------------------
# Pavimentos
# ----------------------------------------------------------------------------
def _bandas_de(celulas, altura_tip):
    """Agrupa células em bandas horizontais (uma ou mais por linha do mapa)."""
    ordenadas = sorted(celulas, key=lambda c: c.num_tok.cy)
    bandas, atual = [], []
    for c in ordenadas:
        if atual and c.num_tok.cy - max(x.num_tok.cy for x in atual) > altura_tip * 0.9:
            bandas.append(atual); atual = [c]
        else:
            atual.append(c)
    if atual:
        bandas.append(atual)
    return bandas


def detectar_cabecalhos(words):
    """Cabeçalhos 'Nº PAVIMENTO' / 'TÉRREO' / 'COBERTURA' com posição.

    A linha é partida em segmentos por vão horizontal (> 40 pt): seções lado
    a lado têm cabeçalhos na MESMA linha (Villa Bianco: "5º PAVIMENTO  …
    TÉRREO") e um só match comia o outro."""
    linhas = {}
    for x0, y0, x1, y1, w, *rest in words:
        chave = round(y0 / 4.0)
        linhas.setdefault(chave, []).append((x0, y0, x1, y1, w))
    cab = []
    for chave, itens in linhas.items():
        itens.sort()
        segs = [[itens[0]]]
        for it in itens[1:]:
            if it[0] - segs[-1][-1][2] > 40.0:
                segs.append([it])
            else:
                segs[-1].append(it)
        for seg in segs:
            txt = " ".join(w for *_, w in seg)
            for m in RE_CAB_PAV.finditer(txt):
                prefixo = txt[:m.start()].count(" ")
                sufixo = txt[:m.end()].count(" ")
                if prefixo >= len(seg):
                    continue
                x0 = seg[prefixo][0]; y0 = seg[prefixo][1]
                x1 = seg[min(sufixo, len(seg) - 1)][2]
                y1 = max(i[3] for i in seg)
                if m.group("t"):
                    val = normaliza(m.group("t"))
                    if val == "TERREO":
                        val = "TÉRREO"
                else:
                    val = int(m.group("n"))
                cab.append({"valor": val, "rect": fitz.Rect(x0, y0, x1, y1)})
    return cab


def definir_pavimentos(celulas, words, page_h):
    """Prioridade: dígitos do código → cabeçalhos de seção → bandas."""
    # 1) dígitos
    com_dig = [c for c in celulas if len(c.num_tok.dados["dig"]) >= 3]
    frac = len(com_dig) / len(celulas) if celulas else 0
    if frac >= 0.5:
        for c in celulas:
            dig = c.num_tok.dados["dig"]
            if len(dig) == 3:
                c.pav_dig = int(dig[0])
            elif len(dig) == 4:
                c.pav_dig = int(dig[:2])
            else:
                c.pav_dig = None
        # expansão de códigos curtos (células estreitas "01" → "501")
        bandas = _bandas_de(celulas, altura_tip=16.0)
        for banda in bandas:
            prefs = {}
            for c in banda:
                if c.pav_dig is not None:
                    prefs[c.pav_dig] = prefs.get(c.pav_dig, 0) + 1
            if not prefs:
                continue
            pref = max(prefs, key=prefs.get)
            if max(prefs.values()) / len(banda) < 0.5:
                continue  # banda com pavimentos mistos sem maioria — não expande
            for c in banda:
                if c.num_tok.dados.get("garagem"):
                    continue  # 'G1' não vira '1G1' — garagem não tem pavimento
                dig = c.num_tok.dados["dig"]
                if len(dig) < 3:
                    novo = f"{pref}{dig.zfill(2)}"
                    existentes = {x.num_tok.dados["numero"] for x in celulas}
                    if novo not in existentes:
                        c.num_tok.dados["numero"] = novo
                        c.num_tok.dados["dig"] = novo
                        c.num_tok.expandido = True
                        c.pav_dig = pref
                    elif len(dig) <= 2:
                        c.obs = (c.obs + " código curto").strip()
        # segunda chance (mapa escalonado): célula com código curto entre as
        # DUAS sub-fileiras do MESMO andar — o número de cima e o de baixo
        # têm o mesmo dígito de pavimento. Ex.: '01' entre as linhas 602/604
        # e 603/605 → 601. A expansão por banda acima falha quando o vão do
        # escalonamento passa do limite da banda, e o código ficava curto
        # ('01') e sem pavimento.
        com_dg = [x for x in celulas if x.pav_dig is not None]
        for c in celulas:
            if (c.pav_dig is not None or len(c.num_tok.dados["dig"]) >= 3
                    or c.num_tok.dados.get("garagem")):
                continue
            acima = [x for x in com_dg if x.num_tok.cy < c.num_tok.cy]
            abaixo = [x for x in com_dg if x.num_tok.cy > c.num_tok.cy]
            if not acima or not abaixo:
                continue
            p_acima = min(acima, key=lambda x: c.num_tok.cy - x.num_tok.cy).pav_dig
            p_abaixo = min(abaixo, key=lambda x: x.num_tok.cy - c.num_tok.cy).pav_dig
            if p_acima != p_abaixo:
                continue
            dig = c.num_tok.dados["dig"]
            if len(dig) <= 2 and len(str(p_acima)) + max(2, len(dig)) <= 4:
                novo = f"{p_acima}{dig.zfill(2)}"
                if novo not in {x.num_tok.dados["numero"] for x in celulas}:
                    c.num_tok.dados["numero"] = novo
                    c.num_tok.dados["dig"] = novo
                    c.num_tok.expandido = True
                    c.pav_dig = p_acima
                else:
                    c.obs = (c.obs + " código curto").strip()
        for c in celulas:
            c.pav = c.pav_dig
        # códigos curtos ainda sem pavimento sob cabeçalho 'TERREO' — ex.
        # Villa Bianco, seção TERREO com unidades "A 1"…"D 5" (1 dígito)
        cab_ter = [h for h in detectar_cabecalhos(words)
                   if h["valor"] == "TÉRREO"]
        if cab_ter:
            for c in celulas:
                if c.pav is None:
                    t = c.num_tok
                    if any(h["rect"].y1 <= t.y0 + 6
                           and not (h["rect"].x1 < t.x0 - 160
                                    or h["rect"].x0 > t.x1 + 160)
                           for h in cab_ter):
                        c.pav = "TÉRREO"
        return "dígitos do código"
    # 2) cabeçalhos
    cab = detectar_cabecalhos(words)
    if cab:
        ok = 0
        for c in celulas:
            melhor, d_melhor = None, None
            for h in cab:
                if h["rect"].y1 <= c.num_tok.y0 + 6 and dist_ret(h["rect"], c.num_tok.bbox) <= 120:
                    d = abs(c.num_tok.cy - h["rect"].y1)
                    if d_melhor is None or d < d_melhor:
                        melhor, d_melhor = h, d
            if melhor is not None:
                c.pav = melhor["valor"]
                if isinstance(melhor["valor"], str) and melhor["valor"] == "COBERTURA":
                    c.cobertura = True
                ok += 1
        if ok >= max(2, int(0.6 * len(celulas))):
            return "cabeçalhos de seção"
    # 3) bandas de cima para baixo = pav N..1 (mapa em torre) — COB no topo
    bandas = _bandas_de(celulas, altura_tip=16.0)
    tem_cob = any(c.cobertura for c in celulas)
    n = len(bandas)
    inicio = n - (1 if tem_cob else 0)
    for i, banda in enumerate(bandas):
        for c in banda:
            c.pav = inicio - i
            if c.cobertura and i == 0:
                c.pav = inicio + 1
    return "bandas do desenho"


# ----------------------------------------------------------------------------
# Legenda
# ----------------------------------------------------------------------------
@dataclass
class LegendaItem:
    status: str
    rgb: tuple
    neutra: bool
    ordem: int
    origem: str = "legenda do PDF"
    rect: fitz.Rect | None = None
    extras: list = field(default_factory=list)   # hexes adicionais do mesmo status
    rotulo_original: str = ""                    # rótulo tal como está no PDF
    criterio_canon: str = ""                     # por que virou Disponível/Reservada/Vendida


def _chip_elegivel(rect, fill, stroke, celulas):
    if not (CHIP_W[0] <= rect.width <= CHIP_W[1] and
            CHIP_H[0] <= rect.height <= CHIP_H[1] and
            rect.get_area() <= CHIP_AREA_MAX):
        return False
    if fill is not None and max(fill) < 0.15:
        return False  # barra preta (título "LEGENDA") nunca é ficha de status
    for cel in celulas:
        if contem_total(rect, cel.rect, folga=1.0):   # chip contém célula
            return False
        if cel.rect is not None and contem_total(cel.rect, rect, folga=0.0):
            return False                              # chip DENTRO de célula
    return True


def _rotulo_valido(txt, pal_status):
    t = txt.strip().strip("( ).,;:")
    if len(t) < 2 or RE_DIG.match(t):
        return False
    if t[0].isdigit():                 # códigos de tipologia "(3Q)", "2Q"…
        return False
    nt = normaliza(t).rstrip(".")
    if nt in ROTULOS_NAO_STATUS:
        return False
    return True


def _palavras_de_linha(words):
    linhas = {}
    for i, (x0, y0, x1, y1, w, *rest) in enumerate(words):
        chave = round(y0 / 3.0)
        linhas.setdefault(chave, []).append((x0, y0, x1, y1, w))
    return linhas


class _Chip:
    __slots__ = ("rect", "fill", "stroke")

    def __init__(self, rect, fill, stroke):
        self.rect = rect
        self.fill = fill
        self.stroke = stroke


def _pareamento_proximo(chips, words, celulas, pal_status):
    """Reserva: cada ficha casa com seu rótulo válido mais próximo."""
    linhas = _palavras_de_linha(words)
    pares = []
    for c in chips:
        candidatas = []
        for chave, itens in linhas.items():
            for (x0, y0, x1, y1, w) in itens:
                wr = fitz.Rect(x0, y0, x1, y1)
                d = dist_ret(c.rect, wr)
                if d <= DIST_FICHA_ROTULO and _rotulo_valido(w, pal_status):
                    if any(contem_total(cel.rect, wr, folga=0.5) for cel in celulas):
                        continue
                    candidatas.append((d, wr, w))
        if not candidatas:
            continue
        candidatas.sort(key=lambda q: (q[0], q[1].x0, q[1].y0))
        d0, wr0, w0 = candidatas[0]
        mesma = [q for q in candidatas if abs(q[1].y0 - wr0.y0) <= 3.0 and
                 (q[1].x0 - wr0.x1) < 14.0 and q[1].x0 >= wr0.x0 - 1.0]
        mesma.sort(key=lambda q: q[1].x0)
        texto = " ".join(q[2] for q in mesma)
        pares.append((c.rect, c.fill, texto))
    return [p for p in pares if p[2]]


def _linhas_rotulo_de_cluster(chips, words, celulas, pal_status, margem=22.0):
    """Linhas de rótulo associadas a um grupo de fichas (palavras válidas
    próximas de alguma ficha, fora de células)."""
    linhas = _palavras_de_linha(words)
    rs = [c.rect for c in chips]
    sel = []
    for chave, itens in sorted(linhas.items()):
        pega = []
        for (x0, y0, x1, y1, w) in itens:
            wr = fitz.Rect(x0, y0, x1, y1)
            if any(dist_ret(r, wr) <= margem for r in rs):
                if any(contem_total(cel.rect, wr, folga=0.5) for cel in celulas):
                    continue
                if _rotulo_valido(w, pal_status):
                    pega.append((x0, y0, x1, y1, w))
        if pega:
            sel.append({"y0": min(p[1] for p in pega),
                        "x0": min(p[0] for p in pega),
                        "texto": " ".join(p[4] for p in sorted(pega, key=lambda p: p[0])),
                        "rects": [fitz.Rect(p[0], p[1], p[2], p[3]) for p in pega]})
    sel.sort(key=lambda l: l["y0"])
    return sel


def _emparelhar_por_ordem(chips, linhas, vertical=True):
    """Legendas reais: i-ésima ficha ↔ i-ésimo rótulo (mesma coluna/linha)."""
    if len(chips) != len(linhas) or len(chips) < 3:
        return None
    chips_o = sorted(chips, key=lambda c: (c.rect.y0 if vertical else c.rect.x0))
    linhas_o = sorted(linhas, key=lambda l: (l["y0"] if vertical else l["x0"]))
    return [(c.rect, c.fill, l["texto"]) for c, l in zip(chips_o, linhas_o)]


def _emparelhar_alinhamento(chips, linhas, margem=26.0, custo_gap=40.0):
    """Alinhamento ordenado (DP) entre fichas e rótulos: preserva a ordem do
    topo para baixo, permite pular ficha sem rótulo ou rótulo quebrado em duas
    linhas — e NUNCA troca pares vizinhos. O custo favorece o rótulo que
    SOBREPÕE a ficha (rótulos escritos dentro de barras transbordam da borda)."""
    n, m = len(chips), len(linhas)
    if n < 2 or m < 2:
        return None
    GRANDE = 1e6

    def custo_par(chip, lin):
        melhor = GRANDE
        for wr in lin["rects"]:
            d = dist_ret(chip.rect, wr)
            oh = min(chip.rect.y1, wr.y1) - max(chip.rect.y0, wr.y0)
            ow = min(chip.rect.x1, wr.x1) - max(chip.rect.x0, wr.x0)
            bonif = min(max(oh, 0.0), 6.0) if (oh > 0 and ow > 0) else 0.0
            melhor = min(melhor, d - bonif)
        return melhor

    custo = [[GRANDE] * m for _ in range(n)]
    for i, c in enumerate(chips):
        for j, l in enumerate(linhas):
            d = custo_par(c, l)
            custo[i][j] = d if d <= margem else GRANDE
    INF = float("inf")
    dp = [[INF] * (m + 1) for _ in range(n + 1)]
    back = [[None] * (m + 1) for _ in range(n + 1)]
    dp[0][0] = 0.0
    for i in range(n + 1):
        for j in range(m + 1):
            if dp[i][j] == INF:
                continue
            if i < n and j < m and custo[i][j] < GRANDE:
                v = dp[i][j] + custo[i][j]
                if v < dp[i + 1][j + 1]:
                    dp[i + 1][j + 1] = v
                    back[i + 1][j + 1] = ("par", i, j)
            if i < n:
                v = dp[i][j] + custo_gap          # ficha sem rótulo
                if v < dp[i + 1][j]:
                    dp[i + 1][j] = v
                    back[i + 1][j] = ("ficha", i, j)
            if j < m:
                v = dp[i][j] + custo_gap          # rótulo sem ficha
                if v < dp[i][j + 1]:
                    dp[i][j + 1] = v
                    back[i][j + 1] = ("rotulo", i, j)
    pares = []
    i, j = n, m
    while i > 0 or j > 0:
        tipo, pi, pj = back[i][j]
        if tipo == "par":
            pares.append((chips[pi].rect, chips[pi].fill, linhas[pj]["texto"], custo[pi][pj]))
        i, j = pi, pj
    pares = [p for p in pares if p[3] <= margem]
    pares.reverse()
    return [(r, f, t) for r, f, t, _c in pares]


def _dedup_chips(chips):
    """Fichas coincidentes (barra colorida + contorno stroke-only no mesmo
    lugar) viram UMA ficha — prefere a que tem preenchimento colorido.
    Fichas CONTIDAS numa ficha maior (faixa branca do rótulo dentro da barra)
    são descartadas: não são status independentes.
    Antes disso, funde GÊMEAS EMPILHADAS: legendas desenham a mesma ficha
    como 2+ retângulos da mesma cor, colados (sobreposição de 0,1 pt entre
    eles) — sem a fusão a contagem de fichas dobra e o emparelhamento
    ficha↔rótulo escorrega uma linha (LIVRE herdava a cor de baixo)."""
    mudou = True
    while mudou:
        mudou = False
        for i in range(len(chips)):
            for j in range(i + 1, len(chips)):
                a, b = chips[i], chips[j]
                if a.fill is None or b.fill is None or tuple(a.fill) != tuple(b.fill):
                    continue
                ox = min(a.rect.x1, b.rect.x1) - max(a.rect.x0, b.rect.x0)
                if ox < 0.7 * min(a.rect.width, b.rect.width):
                    continue
                if dist_ret(a.rect, b.rect) > 2.0:
                    continue
                r = fitz.Rect(a.rect)
                r |= b.rect
                if (r.height > CHIP_H[1] + 0.5 or r.width > CHIP_W[1] + 0.5):
                    continue
                chips[i] = _Chip(r, a.fill, a.stroke)
                chips.pop(j)
                mudou = True
                break
            if mudou:
                break
    saida = []
    for c in chips:
        dup = False
        for i, s in enumerate(saida):
            if s.rect.intersects(c.rect):
                r = fitz.Rect(s.rect)
                r.intersect(c.rect)
                inter = r.get_area()
            else:
                inter = 0.0
            menor = min(s.rect.get_area(), c.rect.get_area())
            if menor > 0 and inter / menor >= 0.7:
                dup = True
                if c.fill is not None and s.fill is None:
                    saida[i] = c
                break
        if not dup:
            saida.append(c)
    # contenção: menor dentro de maior (≥2× a área) sai
    finais = []
    for c in saida:
        contida = False
        for s in saida:
            if s is c:
                continue
            if s.rect.get_area() >= 1.6 * c.rect.get_area() and contem_total(s.rect, c.rect, folga=2.0):
                contida = True
                break
        if not contida:
            finais.append(c)
    return finais


def legenda_por_fichas(words, toks, formas_all, celulas, pal_status, formas_fill=None):
    """Estratégia A: fichas coloridas + rótulos próximos; cluster = bloco de
    legenda; escolhe o cluster com maior fração de rótulos-palavra de status."""
    chips = []
    for rect, fill, stroke in formas_all:
        if _chip_elegivel(rect, fill, stroke, celulas):
            chips.append(_Chip(rect, fill, stroke))
    chips = _dedup_chips(chips)
    if not chips:
        return []
    # agrupa por proximidade — legendas empilham fichas em coluna/linha; exige
    # sobreposição relativa à ficha MAIOR, o que impede encadeamento em
    # zigue-zague através de fatias estreitas do mapa
    n = len(chips)
    pai = list(range(n))

    def achar(i):
        while pai[i] != i:
            pai[i] = pai[pai[i]]; i = pai[i]
        return i

    for i in range(n):
        for j in range(i + 1, n):
            ri, rj = chips[i].rect, chips[j].rect
            if dist_ret(ri, rj) > DIST_CLUSTER:
                continue
            ox = min(ri.x1, rj.x1) - max(ri.x0, rj.x0)
            oy = min(ri.y1, rj.y1) - max(ri.y0, rj.y0)
            coluna = ox >= 0.7 * max(ri.width, rj.width)     # empilhadas
            linha_apertada = (oy >= 0.7 * max(ri.height, rj.height)
                              and dist_ret(ri, rj) <= 10.0)  # lado a lado, coladas
            if coluna or linha_apertada:
                pai[achar(i)] = achar(j)
    grupos = {}
    for i in range(n):
        grupos.setdefault(achar(i), []).append(chips[i])

    melhor, score_melhor = None, -1.0
    for g in grupos.values():
        if len(g) < 2:
            continue
        vertical = True
        ys = [c.rect.y0 for c in g]
        if max(ys) - min(ys) < 0.5 * max(c.rect.height for c in g):
            vertical = False  # fichas lado a lado (linha)
        g_ord = sorted(g, key=lambda c: ((c.rect.y0, c.rect.x0) if vertical
                                         else (c.rect.x0, c.rect.y0)))
        linhas = _linhas_rotulo_de_cluster(g_ord, words, celulas, pal_status)
        pares = _emparelhar_alinhamento(g_ord, linhas) or []
        # rótulos sem ficha sobre fundo de papel/branco: barra LIVRE desenhada
        # só com bordas finas (ou invisível) — sintetiza ficha branca
        faltando = [l for l in linhas if not any(t == l["texto"] for _, _, t in pares)]
        sinteticos = []
        if faltando and formas_fill is not None:
            x0m = min(c.rect.x0 for c in g_ord)
            x1m = max(c.rect.x1 for c in g_ord)
            for l in faltando:
                yc = (l["y0"] + max(wr.y1 for wr in l["rects"])) / 2
                xc = (l["x0"] + max(wr.x1 for wr in l["rects"])) / 2
                cor = cor_no_ponto(formas_fill, xc, yc)
                if cor is None or all(v >= 0.92 for v in cor):
                    rect_s = fitz.Rect(x0m, l["y0"] - 3, x1m, l["y0"] + 9)
                    sinteticos.append(_Chip(rect_s, None, None))
        if sinteticos:
            g2 = sorted(g_ord + sinteticos,
                        key=lambda c: ((c.rect.y0, c.rect.x0) if vertical
                                       else (c.rect.x0, c.rect.y0)))
            pares2 = _emparelhar_alinhamento(g2, linhas)
            if pares2 and len(pares2) > len(pares):
                pares = pares2
        if not pares:
            continue
        nomes = set()
        kw = 0
        for _, _, txt in pares:
            palavras = normaliza(txt).replace(".", " ").split()
            if any(p in pal_status for p in palavras):
                kw += 1
                nomes.add(normaliza(txt))
        frac = kw / len(pares)
        unicos = len(nomes)
        if unicos < 2 or frac < 0.6 or len(pares) < 2:
            continue  # legenda de verdade tem ≥2 rótulos DIFERENTES de status
        score = 1000 * frac + 150 * min(unicos, 8) + min(len(pares), 10)
        if score > score_melhor:
            melhor, score_melhor = pares, score
    if melhor is None:
        return []
    itens = []
    melhor.sort(key=lambda p: (round(p[0].y0 / 8.0), p[0].x0))
    for i, (rect, fill, texto) in enumerate(melhor):
        rgb = tuple(fill) if fill is not None else (1.0, 1.0, 1.0)
        h, s, v = colorsys.rgb_to_hsv(*rgb)
        itens.append(LegendaItem(status=texto, rgb=rgb, neutra=(s < NEUTRA_S),
                                 ordem=i, origem="legenda do PDF", rect=rect))
    return itens


def _rotulo_sem_digitos(txt):
    """Rótulo de legenda nunca contém número de unidade ('420 DEC')."""
    for p in txt.replace("/", " ").replace(".", " ").split():
        if p.isdigit() and 2 <= len(p) <= 4:
            return False
    return True


def legenda_por_palavra_chave(words, toks, formas_all, celulas, pal_status):
    """Estratégia B: palavra de status → ficha colorida mais próxima."""
    chips = []
    for rect, fill, stroke in formas_all:
        if _chip_elegivel(rect, fill, stroke, celulas):
            chips.append((rect, fill, stroke))
    pares, usados = [], set()
    linhas = _palavras_de_linha(words)
    for chave, itens in linhas.items():
        itens.sort()
        validas = [i for i in itens if _rotulo_valido(i[4], pal_status)]
        if not validas:
            continue
        txt = " ".join(w for *_, w in validas)
        ps = normaliza(txt).replace(".", " ").split()
        hit = [p for p in ps if p in pal_status and p not in ROTULOS_NAO_STATUS]
        if not hit or not _rotulo_sem_digitos(txt):
            continue
        x0 = min(i[0] for i in itens); x1 = max(i[2] for i in itens)
        y0 = min(i[1] for i in itens); y1 = max(i[3] for i in itens)
        wr = fitz.Rect(x0, y0, x1, y1)
        if any(contem_total(cel.rect, wr, folga=0.5) for cel in celulas):
            continue
        melhor, d_melhor = None, None
        for rect, fill, stroke in chips:
            d = dist_ret(rect, wr)
            if d <= DIST_FICHA_ROTULO + 8 and (d_melhor is None or d < d_melhor):
                melhor, d_melhor = (rect, fill), d
        if melhor is not None and id(melhor) not in usados:
            usados.add(id(melhor))
            pares.append((melhor[0], melhor[1], txt.strip()))
    if len(pares) < 2:
        return []
    pares.sort(key=lambda p: (round(p[0].y0 / 8.0), p[0].x0))
    # gate: legenda de verdade tem rótulos de status na maioria das fichas
    palavras_kw = [normaliza(t).replace(".", " ").split() for _, _, t in pares]
    kw = sum(1 for ps in palavras_kw if any(p in pal_status for p in ps))
    unicos = len({normaliza(t) for _, _, t in pares})
    if kw < 2 or kw / len(pares) < 0.6 or unicos < 2:
        return []
    itens = []
    for i, (rect, fill, texto) in enumerate(pares):
        rgb = tuple(fill) if fill is not None else (1.0, 1.0, 1.0)
        h, s, v = colorsys.rgb_to_hsv(*rgb)
        itens.append(LegendaItem(status=texto, rgb=rgb, neutra=(s < NEUTRA_S),
                                 ordem=i, origem="palavra-chave + ficha", rect=rect))
    return itens


def legenda_por_texto_colorido(page, celulas, legendas_existentes):
    """Estratégia C: rótulos escritos direto em cor (complemento das outras)."""
    itens = []
    for bloco in page.get_text("dict")["blocks"]:
        for linha in bloco.get("lines", []):
            for span in linha.get("spans", []):
                c = span.get("color", 0)
                rgb = ((c >> 16) & 255, (c >> 8) & 255, c & 255)
                rgb = tuple(v / 255.0 for v in rgb)
                if max(rgb) < 0.30 or min(rgb) > 0.90:
                    continue  # texto preto ou branco não é legenda
                txt = span["text"].strip()
                if not _rotulo_valido(txt, set()):
                    continue
                nt = normaliza(txt)
                if any(nt.startswith(p) for p in ("BLOC", "LEGENDA", "PAG")):
                    continue
                palavras = nt.replace(".", " ").split()
                if not any(p in PALAVRAS_STATUS for p in palavras):
                    continue
                if any(contem_total(cel.rect, fitz.Rect(span["bbox"]), folga=0.5)
                       for cel in celulas):
                    continue
                if any(delta_e(rgb, it.rgb) < 12 for it in legendas_existentes):
                    continue  # cor já coberta pela legenda de fichas
                itens.append(LegendaItem(status=txt, rgb=rgb, neutra=False,
                                         ordem=0, origem="texto colorido",
                                         rect=fitz.Rect(span["bbox"])))
    for i, it in enumerate(itens):
        it.ordem = 1000 + i
    return itens


def legenda_por_cores_celulas(celulas):
    """Sem legenda no PDF: agrupa as cores das células em COR 1, COR 2…"""
    cont = collections.Counter()
    for cel in celulas:
        if cel.cor is not None:
            cont[cel.cor_hex] += 1
    ordenadas = sorted(cont.items(), key=lambda kv: -kv[1])
    itens = []
    for i, (hx, n) in enumerate(ordenadas[:8], start=1):
        rgb = hex_rgb(hx)
        h, s, v = colorsys.rgb_to_hsv(*rgb)
        itens.append(LegendaItem(status=f"COR {i} ({n} unid.)", rgb=rgb,
                                 neutra=(s < NEUTRA_S), ordem=i,
                                 origem="agrupamento de cores — PDF sem legenda"))
    return itens


def _legenda_por_fichas_sem_rotulo(words, toks, formas_all, celulas, pal_status):
    """Fichas empilhadas cujos rótulos NÃO são texto (traçado vetorial, como
    no MOMENT-2): nomeia por posição na legenda — COR 1, COR 2…"""
    chips = [_Chip(r, f, s) for r, f, s in formas_all
             if _chip_elegivel(r, f, s, celulas)]
    chips = _dedup_chips(chips)
    if not chips:
        return []
    n = len(chips)
    pai = list(range(n))

    def achar(i):
        while pai[i] != i:
            pai[i] = pai[pai[i]]; i = pai[i]
        return i

    for i in range(n):
        for j in range(i + 1, n):
            ri, rj = chips[i].rect, chips[j].rect
            if dist_ret(ri, rj) > DIST_CLUSTER:
                continue
            ox = min(ri.x1, rj.x1) - max(ri.x0, rj.x0)
            if ox >= 0.7 * max(ri.width, rj.width):
                pai[achar(i)] = achar(j)
    grupos = {}
    for i in range(n):
        grupos.setdefault(achar(i), []).append(chips[i])
    melhor = None
    for g in grupos.values():
        if len(g) < 3:
            continue
        distintos = len({hex_rgb_str(c.fill) if c.fill is not None else "#FFFFFF"
                         for c in g})
        if distintos < 3:
            continue  # legenda de verdade tem várias cores diferentes
        chave = (distintos, len(g))
        if melhor is None or chave > melhor[0]:
            melhor = (chave, g)
    if melhor is None:
        return []
    melhor = melhor[1]
    melhor.sort(key=lambda c: (c.rect.y0, c.rect.x0))
    itens = []
    for i, c in enumerate(melhor, start=1):
        rgb = tuple(c.fill) if c.fill is not None else (1.0, 1.0, 1.0)
        h, s, v = colorsys.rgb_to_hsv(*rgb)
        itens.append(LegendaItem(status=f"COR {i}", rgb=rgb, neutra=(s < NEUTRA_S),
                                 ordem=i, origem="ficha da legenda (rótulo não é texto)",
                                 rect=c.rect))
    return itens


def detectar_legenda(page, words, toks, formas_all, celulas, pal_status, formas_fill=None):
    itens = legenda_por_fichas(words, toks, formas_all, celulas, pal_status, formas_fill)
    if itens:
        extra = legenda_por_texto_colorido(page, celulas, itens)
        if extra:
            return itens + extra, "fichas coloridas + rótulos do PDF"
        return itens, "fichas coloridas + rótulos do PDF"
    itens = legenda_por_palavra_chave(words, toks, formas_all, celulas, pal_status)
    if itens:
        extra = legenda_por_texto_colorido(page, celulas, itens)
        return (itens + extra) if extra else itens, "palavras-chave de status + fichas"
    itens = _legenda_por_fichas_sem_rotulo(words, toks, formas_all, celulas, pal_status)
    if itens:
        return itens, "fichas da legenda — rótulos vetoriais, nomes por posição"
    itens = legenda_por_texto_colorido(page, celulas, [])
    if itens:
        return itens, "rótulos escritos em cor"
    itens = legenda_por_cores_celulas(celulas)
    if itens:
        return itens, "sem legenda — cores agrupadas"
    return [], "sem legenda — cores agrupadas"


# ----------------------------------------------------------------------------
# Cor → status
# ----------------------------------------------------------------------------
def _rgb_lab(rgb):
    def canal(c):
        return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = (canal(c) for c in rgb)
    x = (0.4124 * r + 0.3576 * g + 0.1805 * b) / 0.95047
    y = (0.2126 * r + 0.7152 * g + 0.0722 * b) / 1.00000
    z = (0.0193 * r + 0.1192 * g + 0.9505 * b) / 1.08883
    def f(t):
        return t ** (1 / 3) if t > 0.008856 else 7.787 * t + 16 / 116
    fx, fy, fz = f(x), f(y), f(z)
    return (116 * fy - 16, 500 * (fx - fy), 200 * (fy - fz))


def delta_e(c1, c2):
    l1, a1, b1 = _rgb_lab(c1); l2, a2, b2 = _rgb_lab(c2)
    return math.sqrt((l1 - l2) ** 2 + (a1 - a2) ** 2 + (b1 - b2) ** 2)


def _dist_matiz(h1, h2):
    d = abs(h1 - h2)
    return min(d, 360 - d)


# ---------------------------------------------------------------------------
# REGRA FIXA DE TONS (fallback sem legenda vetorial) — definida pelo cliente:
#   qualquer tom de AZUL ou VERMELHO            → Vendida
#   qualquer tom de AMARELO, VERDE, BEGE, CINZA → Reservada
#   branco / sem preenchimento (papel)          → Disponível
# Determinística, sem IA e sem OCR: só HSV da cor amostrada.
# ---------------------------------------------------------------------------
ORIGEM_TOM = "regra de tons (sem legenda vetorial)"

# --- PADRÃO DE STATUS (pedido do cliente): o Excel contém EXATAMENTE estes
#     três valores, qualquer que seja a legenda original do PDF:
#       Disponível — unidade livre
#       Reservada  — reservada OU fora de venda (decorada, permutante,
#                    bloqueada, venda só pelo canal direto…)
#       Vendida    — vendida
ST_DISPONIVEL = "Disponível"
ST_RESERVADA = "Reservada"
ST_VENDIDA = "Vendida"
STATUS_PADRAO = (ST_DISPONIVEL, ST_RESERVADA, ST_VENDIDA)


# ---------------------------------------------------------------------------
# AJUSTES POR EMPREENDIMENTO (previstos no código, sem IA — pedido do cliente)
#   chave = nome comercial, detectado do NOME DO ARQUIVO ou do título do PDF.
#   verde             → status que a família VERDE assume aqui (exceção ao
#                       padrão "verde → Reservada");
#   coluna_permutante → adiciona a coluna "Permutante" (sim/não) no Excel/CSV.
# ---------------------------------------------------------------------------
AJUSTES_EMPREENDIMENTO = {
    "VENICE PARK": {"verde": ST_DISPONIVEL, "coluna_permutante": True},
    "ILLUMINATO": {"verde": ST_VENDIDA},   # "VENDA DIRETA SOLTEC" = venda
    "UNITE": {"verde": ST_VENDIDA},        # UNITÉ — "VENDA DIRETA SOLTEC"
}


def detectar_empreendimento(pdf_path: str, doc=None) -> str | None:
    """Nome comercial do empreendimento — SEM IA: procura a chave exata da
    tabela (palavra inteira) no texto vetorial do PDF e, se não achar (título
    em curvas/imagem), no nome do arquivo. Devolve a chave ou None."""
    candidatos = sorted(AJUSTES_EMPREENDIMENTO, key=len, reverse=True)
    fontes = []
    if doc is not None:
        try:
            fontes.append(" ".join(pg.get_text("text") for pg in doc))
        except Exception:
            pass
    fontes.append(os.path.basename(pdf_path))
    for fonte in fontes:
        n = normaliza(fonte)
        for nome in candidatos:
            if re.search(r"\b" + re.escape(nome) + r"\b", n):
                return nome
    return None


def aplicar_ajuste(cfg: Config, pdf_path: str, doc=None) -> str | None:
    """Aplica à config o ajuste do empreendimento, se houver na tabela."""
    nome = detectar_empreendimento(pdf_path, doc)
    if nome:
        aj = AJUSTES_EMPREENDIMENTO[nome]
        cfg.empreendimento = nome
        cfg.verde_status = aj.get("verde")
        cfg.coluna_permutante = bool(aj.get("coluna_permutante"))
    return nome


def _crit_tom(fam: str, prefixo: str, cfg: "Config | None", sufixo: str = "") -> str:
    """Critério do padrão de tons, com menção ao ajuste do empreendimento."""
    txt = f"{prefixo}: {fam}" + (f" ({sufixo})" if sufixo else "")
    if cfg is not None and cfg.verde_status and fam == "verde":
        txt += f" — ajuste {cfg.empreendimento}: verde → {cfg.verde_status}"
    return txt


def status_por_tom(rgb, cfg: "Config | None" = None):
    """Classifica uma cor pela regra fixa de tons; devolve (status, família)
    já no PADRÃO (Disponível/Reservada/Vendida). Total — qualquer rgb (ou
    None = papel) cai em exatamente uma família. A família VERDE respeita o
    ajuste do empreendimento (cfg.verde_status), quando houver."""
    if rgb is None:
        return ST_DISPONIVEL, "branco (papel)"
    h, s, v = colorsys.rgb_to_hsv(*rgb)
    h *= 360.0          # colorsys devolve matiz em [0,1] — limiares em graus
    if s <= 0.045:                                # neutro real (cinza/branco)
        return (ST_DISPONIVEL, "branco") if v >= 0.92 else (ST_RESERVADA, "cinza")
    if 25 <= h <= 70 and s <= 0.55 and v >= 0.60:  # bege/creme/palha
        return ST_RESERVADA, "bege"
    if s <= 0.05 and v >= 0.93:                    # quase branco (tinte ínfimo)
        return ST_DISPONIVEL, "branco"
    if h < 40 or h >= 330:                         # vermelho (e laranja forte)
        return ST_VENDIDA, "vermelho"
    if h < 75:                                     # amarelo/ouro
        return ST_RESERVADA, "amarelo"
    if h < 175:                                    # verde (e turquesa amarelado)
        if cfg is not None and cfg.verde_status:
            return cfg.verde_status, "verde"       # ajuste do empreendimento
        return ST_RESERVADA, "verde"
    return ST_VENDIDA, "azul"                      # azul, ciano e violeta


# ---------------------------------------------------------------------------
# PADRONIZAÇÃO DAS LEGENDAS (determinística, sem IA/OCR)
#   1) se o TEXTO do rótulo indica estado → decide pelo texto;
#   2) rótulo sem estado claro (nome de canal/imobiliária: "VENDA DIRETA
#      SOLTEC", "SOLTEC", "PERMUTANTE", "COR 2"…) → decide o TOM da ficha
#      pela REGRA FIXA DE TONS acima (padrão que o cliente confirmou para
#      as legendas, mesmo quando o tom varia).
# ---------------------------------------------------------------------------
_RE_A_VENDA = re.compile(r"\b(A|EM|PRA|PARA)\s+VENDA\b")


def canon_status(rotulo: str, rgb=None, cfg: "Config | None" = None):
    """Mapeia qualquer rótulo de legenda para o padrão
    Disponível/Reservada/Vendida. Devolve (status_padronizado, critério)."""
    n = normaliza(rotulo or "")
    toks = set(re.findall(r"[A-Z0-9]+", n))

    # --- negações primeiro ("fora de venda", "não disponível")
    if "FORA" in toks and "VENDA" in toks:
        return ST_RESERVADA, "texto: fora de venda"
    if ("NAO" in toks and "DISPONIVEL" in toks) or "INDISPONIVEL" in toks:
        return ST_RESERVADA, "texto: não disponível"

    # --- família reservada / fora de venda
    if any(t.startswith("RESERV") for t in toks) or "RES" in toks:
        return ST_RESERVADA, "texto: reserva"
    if any(t.startswith(("TEC", "TECNIC")) for t in toks):
        return ST_RESERVADA, "texto: técnica/decorada"
    if any(t.startswith("DECORAD") for t in toks):
        return ST_RESERVADA, "texto: unidade decorada"
    if any(t.startswith("PERMUT") for t in toks):
        if cfg is not None and cfg.coluna_permutante:
            # Venice Park: legenda PERMUTANTE = unidade disponível (permuta)
            return (ST_DISPONIVEL,
                    f"ajuste {cfg.empreendimento}: permutante = disponível")
        return ST_RESERVADA, "texto: reservada/fora de venda"
    if any(t.startswith(("BLOQUEAD", "PROPOSTA", "NEGOCIAC",
                         "LOCAD", "LOCACAO", "SEPARAD")) for t in toks):
        return ST_RESERVADA, "texto: reservada/fora de venda"

    # --- família vendida
    if any(t.startswith(("VENDID", "QUITAD", "EMPREENDID", "ESCRITURAD",
                         "DISTRATAD", "CONTRAT", "ASSINAD", "FINANCIAD"))
           for t in toks):
        return ST_VENDIDA, "texto: vendida"
    if "VENDAS" in toks:
        return ST_VENDIDA, "texto: vendas"
    if "VENDA" in toks and "DIRETA" in toks:
        # "VENDA DIRETA SOLTEC" etc. — canal de venda, indica VENDA (cliente)
        return ST_VENDIDA, "texto: venda direta (canal de venda)"

    # --- família disponível
    if "LIVRE" in toks or "DISPONIVEL" in toks or _RE_A_VENDA.search(n):
        return ST_DISPONIVEL, "texto: livre/à venda"

    # --- rótulo não indica estado → tom da ficha decide
    st, fam = status_por_tom(rgb, cfg)
    return st, _crit_tom(fam, "tom da legenda", cfg)


def casar_cor(rgb, legenda, cfg: Config):
    if rgb is None:
        # papel: casa com item de legenda quase branco (LIVRE)
        for it in legenda:
            if all(v >= 0.92 for v in it.rgb):
                return it, "papel"
        return None, "papel"
    # candidatos: cor principal de cada item + CORES EXTRAS da mesma legenda
    # (hexes adicionais — ex. RESERVADO HOUSE: verde #00B050 + cinza #757171;
    # sem isso, célula cinza casava só pelo tom e ficava "status por tom")
    cands = []
    for it in legenda:
        cands.append((it.rgb, it))
        for ex in it.extras:
            m = re.search(r"#([0-9A-Fa-f]{6})", ex or "")
            if m:
                cands.append((hex_rgb(m.group(0)), it))
    de = [(delta_e(rgb, r2), it, r2) for r2, it in cands]
    de.sort(key=lambda t: t[0])
    if de and de[0][0] <= cfg.limiar_de:
        return de[0][1], f"ΔE {de[0][0]:.0f}"
    h, s, v = colorsys.rgb_to_hsv(*rgb)
    cand = [(it, _dist_matiz(h * 360, colorsys.rgb_to_hsv(*it.rgb)[0] * 360))
            for it in legenda if s >= 0.25 and colorsys.rgb_to_hsv(*it.rgb)[1] >= 0.25]
    cand.sort(key=lambda t: t[1])
    if cand and cand[0][1] <= cfg.limiar_matiz:
        return cand[0][0], f"matiz {cand[0][1]:.0f}°"
    # neutros por luminância
    if s < NEUTRA_S:
        neutros = [(abs(v - colorsys.rgb_to_hsv(*it.rgb)[2]), it)
                   for it in legenda if it.neutra]
        neutros.sort(key=lambda t: t[0])
        if neutros and neutros[0][0] <= 0.18:
            return neutros[0][1], f"luminância {neutros[0][0]:.2f}"
    # último recurso: itens derivados da REGRA DE TONS — casa pela FAMÍLIA do
    # tom (o mesmo status pode ter mais de um hex: vermelho e azul → VENDIDA)
    itens_tom = [it for it in legenda if it.origem.startswith(ORIGEM_TOM)]
    if itens_tom:
        st_tom, fam = status_por_tom(rgb, cfg)
        for it in itens_tom:
            if it.status == st_tom:
                return it, f"tom {fam}"
    return None, "fora da legenda"


# ----------------------------------------------------------------------------
# Saída
# ----------------------------------------------------------------------------
@dataclass
class Unidade:
    pagina: int
    bloco: str | None
    pav: object            # int ou "TÉRREO"
    numero: str
    varanda: bool
    cobertura: bool
    area: float | None
    status: str
    cor_hex: str
    obs: str
    origem_status: str = ""
    permutante: bool = False


def _chave_pav(p):
    if p == "TÉRREO":
        return (0, 0)
    if isinstance(p, int):
        return (1, p)
    return (2, 0)


def _chave_bloco(b):
    """Chave de ordenação ALFABÉTICA/NATURAL de blocos ('A', 'B2', 'BLOCO D1',
    'TORRE 602'…): letras em ordem alfabética e números em ordem numérica
    (B2 antes de B10; TORRE 25 antes de TORRE 602). Sem bloco ('' / None)
    vem primeiro, como o Excel ordena células vazias em ordem crescente."""
    s = (b or "").strip().upper()
    if not s:
        return (0, ())
    partes = []
    for p in re.findall(r"\d+|\D+", s):
        if p.isdigit():
            partes.append((0, int(p), ""))
        else:
            partes.append((1, 0, p.strip()))
    return (1, tuple(partes))


def _chave_unidade(u, tem_bloco: bool):
    """Ordem das linhas da aba Unidades (e do CSV).
    Com blocos: BLOCO (alfabética) → pavimento CRESCENTE (térreo → 1º → …,
    independente da ordem das páginas no PDF, que pode ser pav. 10→1) → número.
    Sem blocos: página → pavimento → número (comportamento original)."""
    num = int(re.sub(r"\D", "", u.numero) or 0)
    if tem_bloco:
        return (_chave_bloco(u.bloco), _chave_pav(u.pav), num, u.numero)
    return (u.pagina, _chave_pav(u.pav), num, u.numero)


def escrever_xlsx(unidades, legenda, outras, metodo_leg, metodo_pav, avisos, caminho,
                  usou_tom=False, coluna_permutante=False, nota_ajuste=None):
    import openpyxl
    from openpyxl.styles import Font, Alignment
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Unidades"
    tem_bloco = any(u.bloco for u in unidades)
    cab = (["Página"] + (["Bloco"] if tem_bloco else []) +
           ["Pavimento", "Unidade", "V", "Cobertura", "Área (m²)", "Status"] +
           (["Permutante"] if coluna_permutante else []) +
           ["Observação"])
    ws.append(cab)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center")
    ordenadas = sorted(unidades, key=lambda u: _chave_unidade(u, tem_bloco))
    for u in ordenadas:
        linha = ([u.pagina] + ([u.bloco] if tem_bloco else []) +
                 [u.pav, u.numero, "V" if u.varanda else "", "Cob." if u.cobertura else "",
                  u.area if u.area is not None else "", u.status] +
                 (["sim" if u.permutante else "não"] if coluna_permutante else []) +
                 [u.obs])
        ws.append(linha)
    larguras = ([8] + ([10] if tem_bloco else []) +
                [11, 11, 5, 10, 11, 24] + ([11] if coluna_permutante else []) + [30])
    for i, w in enumerate(larguras, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cab))}{ws.max_row}"

    # ---- Resumo (colunas fixas do padrão de status)
    ws2 = wb.create_sheet("Resumo")
    ws2.append(["Resumo por pavimento e status"])
    ws2["A1"].font = Font(bold=True, size=12)
    cab2 = ((["Bloco", "Pavimento"] if tem_bloco else ["Pavimento"]) +
            list(STATUS_PADRAO) + ["Total", "Área (m²)"])
    ws2.append([])
    ws2.append(cab2)
    for c in ws2[ws2.max_row]:
        c.font = Font(bold=True)
    grupos = {}
    for u in unidades:
        grupos.setdefault((u.pagina, u.bloco, u.pav), []).append(u)
    if tem_bloco:
        # blocos em ordem alfabética; dentro do bloco, página e pavimento
        chaves = sorted(grupos, key=lambda k: (_chave_bloco(k[1]), k[0], _chave_pav(k[2])))
    else:
        chaves = sorted(grupos, key=lambda k: (k[0], _chave_pav(k[2]), k[1] or ""))
    for (pg, bloco, pav) in chaves:
        us = grupos[(pg, bloco, pav)]
        rot_pav = pav if len({u.pagina for u in unidades}) == 1 else f"{pav} (pág {pg})"
        linha = ([bloco or ""] if tem_bloco else []) + [rot_pav]
        for st in STATUS_PADRAO:
            linha.append(sum(1 for u in us if u.status == st))
        linha.append(len(us))
        linha.append(round(sum(u.area or 0 for u in us), 2))
        ws2.append(linha)
    linha = (["TOTAL", ""] if tem_bloco else [""])
    for st in STATUS_PADRAO:
        linha.append(sum(1 for u in unidades if u.status == st))
    linha.append(len(unidades))
    linha.append(round(sum(u.area or 0 for u in unidades), 2))
    ws2.append(linha)
    ws2["A" + str(ws2.max_row)].font = Font(bold=True)

    # ---- Legenda: tabela de CONVERSÃO (rótulo do PDF → status padrão)
    ws3 = wb.create_sheet("Legenda")
    ws3.append(["Legenda no PDF", "Cor (hex)", "Status no Excel", "Critério da conversão"])
    for c in ws3[1]:
        c.font = Font(bold=True)
    for it in legenda:
        orig = it.rotulo_original or it.status
        ws3.append([orig, hex_rgb_str(it.rgb), it.status, it.criterio_canon])
        for ex in it.extras:
            ws3.append([orig, ex, it.status, ""])
    ws3.append([])
    ws3.append(["Padrão de status:", "Disponível = livre; Reservada = reservada ou "
                "fora de venda; Vendida = vendida"])
    if nota_ajuste:
        ws3.append(["Ajuste do empreendimento:", nota_ajuste])
    if coluna_permutante:
        n_sim = sum(1 for u in unidades if u.permutante)
        ws3.append(["Coluna Permutante:",
                    f"'sim' = unidade com a legenda PERMUTANTE ({n_sim}); "
                    f"'não' = demais unidades ({len(unidades) - n_sim})"])
    ws3.append(["Método da legenda:", metodo_leg])
    if usou_tom:
        ws3.append(["Regra de tons (fallback):",
                    "azul/vermelho → Vendida; amarelo/verde/bege/cinza → Reservada; "
                    "branco/sem preenchimento → Disponível"])
    ws3.append(["Método dos pavimentos:", metodo_pav])
    ws3.append(["Gerado em:", __import__("datetime").datetime.now().strftime("%d/%m/%Y %H:%M")])
    ws3.append(["Método:", "PDF vetorial — extração determinística (sem IA/OCR)"])
    for i, w in enumerate([28, 18, 16, 44], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    # ---- Outras células (sem número)
    if outras:
        ws4 = wb.create_sheet("Outras células")
        ws4.append(["Página", "Pavimento", "Marcador", "Área (m²)", "Status", "Cor (hex)"])
        for c in ws4[1]:
            c.font = Font(bold=True)
        for o in outras:
            ws4.append([o["pagina"], o["pav"], o["marcador"], o["area"], o["status"], o["cor"]])

    wb.save(caminho)


def escrever_csv(unidades, caminho, coluna_permutante=False):
    tem_bloco = any(u.bloco for u in unidades)
    with open(caminho, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Página"] + (["Bloco"] if tem_bloco else []) +
                   ["Pavimento", "Unidade", "V", "Cobertura", "Área (m²)", "Status"] +
                   (["Permutante"] if coluna_permutante else []) +
                   ["Observação"])
        for u in sorted(unidades, key=lambda u: _chave_unidade(u, tem_bloco)):
            w.writerow([u.pagina] + ([u.bloco] if tem_bloco else []) +
                       [u.pav, u.numero, "V" if u.varanda else "",
                        "Cob." if u.cobertura else "",
                        (f"{u.area:.2f}".replace(".", ",") if u.area is not None else ""),
                        u.status] +
                       (["sim" if u.permutante else "não"] if coluna_permutante else []) +
                       [u.obs])


# ----------------------------------------------------------------------------
# Extração principal
# ----------------------------------------------------------------------------
def juntar_legendas(itens, cfg: Config):
    """Aplica status_colors da config e remove duplicatas exatas."""
    vistos, saida = set(), []
    for it in itens:
        nome, rgb = it.status, it.rgb
        if nome in cfg.status_colors:
            rgb = cfg.status_colors[nome]
        chave = (normaliza(nome).replace(" ", ""), hex_rgb_str(rgb))
        if chave in vistos:
            continue
        vistos.add(chave)
        it2 = LegendaItem(status=nome, rgb=rgb, neutra=it.neutra, ordem=len(saida),
                          origem=it.origem, rect=it.rect)
        saida.append(it2)
    return saida


def reclassificar_areas_ponto(toks):
    """Área escrita com PONTO no PDF ("32.56" sob a unidade 418 do Venice,
    vizinhos "33,49"/"53,46" com vírgula): o classificador toma decimal com
    ponto por código de unidade ("12.05") e a área se perde. Dois critérios
    determinísticos (sem IA):
      1) o token está numa LINHA DE ÁREAS — 2+ áreas de vírgula coladas
         (|Δcy|<=4.5, |Δx|<=60) na mesma linha;
      2) o VALOR do token é igual ao de alguma área de vírgula da página E o
         token está empilhado sob um número de unidade (1-15 pt, |Δx|<=16).
    """
    areas_virgula = [t for t in toks if t.tipo == "area" and "," in t.texto]
    valores = set()
    for a in areas_virgula:
        v = a.dados.get("v")
        if v is not None:
            valores.add(round(v, 2))
    for t in toks:
        txt = t.texto.strip()
        if t.tipo != "unidade" or not re.fullmatch(r"\d{1,3}\.\d{2}", txt):
            continue
        viz = [a for a in areas_virgula
               if abs(a.cy - t.cy) <= 4.5 and abs(a.cx - t.cx) <= 60]
        nums = [n for n in toks if n.tipo == "unidade"
                and 1.0 <= t.bbox.y0 - n.bbox.y1 <= 15.0
                and abs(t.cx - n.cx) <= 16.0]
        try:
            v = float(txt)
        except ValueError:
            continue
        if len(viz) >= 2 or (round(v, 2) in valores and nums):
            t.tipo = "area"
            t.dados = {"v": v, "suf": ""}


# ----------------------------------------------------------------------------
# Texto vetorizado que o render CLIPA fora
# ----------------------------------------------------------------------------
def _palavras_de_chars(chars, altura=6.0):
    """Reconstrói palavras a partir dos chars de um span do texttrace
    ((unicode, glifo, origem, bbox)…): quebra em espaço e em gap > 45% da
    altura do glifo. Devolve [(texto, Rect), …]."""
    def _união(rects):
        r = fitz.Rect(rects[0])
        for b in rects[1:]:
            r |= b
        return r

    palavras, atual, texto = [], [], ""
    x1_ant = None
    for ch in chars:
        u = ch[0]
        bbox = fitz.Rect(ch[3])
        c = chr(u)
        if c.isspace() or c == "\ufeff":
            if texto:
                palavras.append((texto, _união(atual)))
                texto, atual, x1_ant = "", [], None
            continue
        if texto and x1_ant is not None and bbox.x0 - x1_ant > 0.45 * max(bbox.height, altura):
            palavras.append((texto, _união(atual)))
            texto, atual, x1_ant = "", [], None
        texto += c
        atual.append(bbox)
        x1_ant = bbox.x1
    if texto:
        palavras.append((texto, _união(atual)))
    return palavras


def _completar_palavras_clipadas(page, words):
    """O MuPDF honra o clip de desenho no texto estruturado: rótulos pintados
    FORA do clip da própria célula (número que transborda a borda esquerda —
    p. ex. '606 Cob' do MOMENT, com '606' todo fora do clip da célula
    vermelha e só 'Cob' dentro) NÃO voltam no get_text('words') — embora os
    glifos estejam vetorizados no arquivo e tenham coordenadas (pdfminer os
    enxerga). Esta passada recupera do texttrace as palavras que ficaram de
    fora, mantendo a origem de cada uma.

    Estritamente aditivo: candidato que intersecta palavra já extraída (≥30%
    dele) ou outro candidato é descartado — o que o MuPDF já enxerga não é
    tocado, e o '601'/'01' do MOMENT (dígito clipado, substring visível)
    continua na lógica de expansão de códigos curtos. Devolve
    (words_estendidas, ids_recuperados, ancora_por_idx) — âncora = bbox da
    parte VISÍVEL do mesmo span, evidência do clip da célula dona."""
    if not words:
        return words, set(), {}
    existentes = [fitz.Rect(w[0], w[1], w[2], w[3]) for w in words]

    def _solapa(r):
        area = max(r.get_area(), 0.01)
        for e in existentes:
            inter = fitz.Rect(r)
            inter.intersect(e)
            if inter.get_area() / area >= 0.30:
                return True
        return False

    novas, ids, ancoras = [], set(), {}
    idx_novo = len(words)
    try:
        spans = page.get_texttrace()
    except Exception:
        return words, set(), {}
    for sp in spans:
        if sp.get("type") not in (0, 1, 2, 3):
            continue
        try:
            pares = _palavras_de_chars(sp.get("chars") or [],
                                       altura=max(sp.get("size", 6.0), 3.0))
        except Exception:
            continue
        if not pares:
            continue
        # âncora: chars do span que o MuPDF MANTIVEU (parte visível do rótulo)
        ancora = None
        for ch in sp.get("chars") or []:
            c = chr(ch[0])
            if c.isspace():
                continue
            bbox = fitz.Rect(ch[3])
            for e in existentes:
                inter = fitz.Rect(bbox)
                inter.intersect(e)
                if inter.get_area() / max(bbox.get_area(), 0.01) >= 0.5:
                    ancora = bbox if ancora is None else (ancora | bbox)
                    break
        for texto, rect in pares:
            if _solapa(rect):
                continue
            # resto do mesmo rótulo clipado: dígito encostado (≤3 pt, mesma
            # linha) em palavra já visível é a fração mantida do número —
            # fica para a expansão de códigos curtos, não duplica unidade
            if texto.strip().isdigit() and any(
                    str(w[4]).strip().isdigit()
                    and w[1] - 2.5 <= rect.y0 and rect.y1 <= w[3] + 2.5
                    and 0 < rect.x0 - w[2] <= 3.0
                    for w in words):
                continue
            novas.append((rect.x0, rect.y0, rect.x1, rect.y1, texto,
                          9999, 0, idx_novo))
            ids.add(idx_novo)
            if ancora is not None:
                ancoras[idx_novo] = ancora
            idx_novo += 1
            existentes.append(rect)
    if not novas:
        return words, set(), {}
    return list(words) + novas, ids, ancoras


def _realocar_celula_clipada(cel_por_num, toks, ancoras, formas_fill):
    """Números recuperados de texto clipado: a contenção posicional aponta
    para a célula VIZINHA (o número transborda a própria). A célula dona é a
    que CONTÉM a parte visível do mesmo span (o clip do desenho cortou o
    número fora dela e manteve o 'Cob'): menor retângulo elegível que contém
    a âncora. Bandas largas pintadas de uma vez (célula do clipado + do
    vizinho numa faixa só) são aceitas: a divisão de tokens entre irmãos do
    mesmo rect (montar_celulas) já reparte por proximidade, áreas pelo dono à
    esquerda."""
    for t in toks:
        if not t.recuperado or t.tipo != "unidade":
            continue
        anc = ancoras.get(t.idx)
        if anc is None:
            continue
        melhor = None
        for rect, _fill, scissor in formas_fill:
            if not _celula_elegivel(rect):
                continue
            if not contem_total(rect, anc, folga=0.5):
                continue
            if scissor is not None and not scissor.contains(
                    fitz.Point((anc.x0 + anc.x1) / 2, (anc.y0 + anc.y1) / 2)):
                continue
            if dist_ret(rect, t.bbox) > 8.0:
                continue
            if melhor is None or rect.get_area() < melhor.get_area():
                melhor = rect
        if melhor is not None:
            cel_por_num[t.idx] = melhor
    return cel_por_num


def preparar_pagina(page, pno, cfg: Config, pal_status, avisos):
    """Passada 1 (independente da legenda): células, confiança, blocos, pav."""
    words, ids_clip, anc_clipe = _completar_palavras_clipadas(
        page, page.get_text("words"))
    formas_fill, formas_all, fills_todos = formas_da_pagina(page)
    toks = classificar(words, cfg)
    for t in toks:
        if t.idx in ids_clip:
            t.recuperado = True
    promover_letra_prefixo(toks)
    reclassificar_areas_ponto(toks)
    promover_gardens_numerados(toks)
    excluir_unidades_loja(toks, avisos, pno)
    cel_por_num = achar_celulas(toks, formas_fill,
                                largura_max=0.55 * page.rect.width)
    cel_por_num = _realocar_celula_clipada(cel_por_num, toks, anc_clipe,
                                           formas_fill)
    celulas = montar_celulas(toks, formas_fill, cel_por_num)
    enriquecer_celulas(celulas, toks, formas_fill, cfg)

    # blocos (letra no código: "A 801")
    letras = [t for t in toks if re.match(r"^[A-Za-z]$", t.texto.strip())]
    for t in [t for t in toks if t.tipo == "unidade"]:
        melhor = None
        for L in letras:
            if (0 < t.x0 - L.x1 <= 14 and abs(L.cy - t.cy) <= 6):
                melhor = L.texto.strip().upper()
                break
        if melhor:
            t.bloco_letra = melhor
    # sufixo de letra ("101 C" — Villa Bianco escreve o bloco DEPOIS do
    # número): vale quando a letra NÃO é varanda (V), está colada à direita
    # do número na mesma linha e a letra já é família de bloco na página
    # (prefixo promovido) ou aparece 2+ vezes solta.
    if letras:
        _conta = collections.Counter(L.texto.strip().upper() for L in letras)
        _familia = {t.bloco_letra for t in toks if t.bloco_letra}
        for t in [t for t in toks
                  if t.tipo == "unidade" and not t.bloco_letra]:
            for L in letras:
                lu = L.texto.strip().upper()
                if lu in ("V", "VV"):
                    continue
                if (0 <= L.x0 - t.x1 <= 8.0 and abs(L.cy - t.cy) <= 6.0
                        and (lu in _familia or _conta[lu] >= 2)):
                    t.bloco_letra = lu
                    break

    titulo_bloco = titulo_da_pagina(page)
    rotulos, _ = detectar_blocos(words, titulo_bloco)
    atribuir_blocos(celulas, rotulos, titulo_bloco, cfg)
    costurar_lajes(celulas, rotulos, avisos, pno)
    metodo_pav = definir_pavimentos(celulas, words, page.rect.height)

    # --- teste de visibilidade: número encoberto por balão/carimbo não existe
    #     visualmente — se NENHUM pixel do render contrasta com a cor da
    #     célula amostrada, o número está por baixo de algo pintado depois
    try:
        pix_vis = page.get_pixmap(dpi=100)
        esc_vis = 100 / 72.0
    except Exception:
        pix_vis = None

    def _numero_visivel(cel):
        if pix_vis is None or cel.cor is None:
            return True
        t = cel.num_tok
        px, py = int(t.cx * esc_vis), int(t.cy * esc_vis)
        for dx in range(-6, 7):
            for dy in range(-6, 7):
                x, y = px + dx, py + dy
                if 0 <= x < pix_vis.width and 0 <= y < pix_vis.height:
                    r, g, b = pix_vis.pixel(x, y)[:3]
                    rgb = (r / 255.0, g / 255.0, b / 255.0)
                    if delta_e(rgb, cel.cor) > 18:
                        return True
        return False

    def _texto_escuro_visivel(cel):
        """Célula fallback (sem rect próprio): o número tem que CONTRASTAR com
        o fundo local — qualquer glifo (preto, cinza, colorido) difere da cor
        modal da região; número encoberto por balão/etiqueta deixa a região
        uniforme (só a cor de quem pintou por cima). O teste antigo exigia
        glifo escuro (max<115) e descartava números CINZA sobre o papel
        (Vitta: unidades livres impressas em cinza) — falso positivo."""
        if pix_vis is None:
            return True
        t = cel.num_tok
        b = t.bbox
        x0, x1 = int(b.x0 * esc_vis) - 1, int(b.x1 * esc_vis) + 1
        y0 = int(b.y0 * esc_vis) - 1
        y1 = int((b.y0 + 0.5 * b.height) * esc_vis) + 1
        pts = [(x, y)
               for x in range(max(0, x0), min(pix_vis.width, x1))
               for y in range(max(0, y0), min(pix_vis.height, y1))]
        if not pts:
            return True
        # cor modal da região = fundo local (papel, célula ou balão)
        cont = collections.Counter(pix_vis.pixel(x, y)[:3] for x, y in pts)
        fundo = tuple(v / 255.0 for v in cont.most_common(1)[0][0])
        for x, y in pts:
            r, g, bl = pix_vis.pixel(x, y)[:3]
            rgb = (r / 255.0, g / 255.0, bl / 255.0)
            if delta_e(rgb, fundo) > 25:
                return True  # glifo com contraste contra o fundo
        return False

    def _em_balao(cel, formas_fill, toks):
        """Número sem célula própria cujo fundo é um retângulo GRANDE (≥3× o
        bbox do número) com texto alfabético (≥4 letras) e SEM área dentro —
        assinatura de balão/etiqueta ("Bloco - D") sobreposta ao mapa."""
        t = cel.num_tok
        p = fitz.Point(t.cx, t.cy)
        area_num = max(t.bbox.get_area(), 0.01)
        for rect, fill, _sc in reversed(formas_fill):
            if rect.contains(p) and rect.get_area() >= 3.0 * area_num:
                dentro = [o for o in toks if rect.contains(fitz.Point(o.cx, o.cy))]
                tem_area = any(o.tipo == "area" for o in dentro)
                if tem_area:
                    return False  # é a própria célula do número (com área)
                alpha = [o for o in dentro
                         if o.tipo == "outro" and len(o.texto) >= 4
                         and any(ch.isalpha() for ch in o.texto)
                         and not o.texto.strip()[0].isdigit()
                         and normaliza(o.texto) not in PALAVRAS_STATUS]
                if alpha:
                    return True
                return False
        return False

    # --- regra de confiança: número precisa de área OU de célula pintada real
    _rects_reais = [c2.rect for c2 in celulas if c2.tem_celula_real]
    confiantes = []
    for cel in celulas:
        t = cel.num_tok
        cor = cel.cor
        tem_area = cel.area is not None
        # número recuperado de texto clipado é vetorizado porém invisível no
        # render POR CONSTRUÇÃO — o teste de visibilidade não se aplica (o
        # descarte segue valendo para texto visível na extração e encoberto
        # por balão/carimbo pintado depois)
        clipado = t.recuperado
        if cel.tem_celula_real and cor is not None:
            if not clipado and not _numero_visivel(cel):
                avisos.append(f"pág {pno}: '{t.dados['numero']}' descartado — número encoberto "
                              "por outro elemento do desenho")
                continue
            rc = [t2 for t2 in toks if contem_total(cel.rect, t2.bbox, folga=0.5)]
            longas = sum(1 for t2 in rc
                         if t2.tipo == "outro" and len(t2.texto) >= 4
                         and any(c.isalpha() for c in t2.texto)
                         and not t2.texto.strip()[0].isdigit()
                         and normaliza(t2.texto) not in PALAVRAS_STATUS
                         and normaliza(t2.texto) not in ROTULOS_NAO_STATUS)
            palavras_cel = {normaliza(t2.texto).strip("( ).,;:") for t2 in rc}
            eh_branco = all(v >= 0.92 for v in cor)
            if "LOTE" in palavras_cel:
                avisos.append(f"pág {pno}: '{t.dados['numero']}' descartado — rótulo de LOTE")
                continue
            if eh_branco and longas >= 2 and not tem_area:
                avisos.append(f"pág {pno}: '{t.dados['numero']}' descartado — caixa de texto, não célula")
                continue
            # QUADRO DE DATAS ('Data de Entrega: … JUNHO 2022'): retângulo
            # branco com vários números de unidade e várias palavras — os
            # meses/'BLOCOS' estão na lista de rótulos-não-status e esvaziavam
            # a regra da caixa de texto acima; aqui a assinatura é direta:
            # 2+ números de unidade E 3+ palavras alfabéticas dentro do MESMO
            # retângulo branco sem área = quadro, não célula.
            n_unid_dentro = sum(1 for t2 in rc
                                if t2.tipo == "unidade" and t2.idx != t.idx)
            n_alfa3 = sum(1 for t2 in rc
                          if t2.tipo == "outro"
                          and sum(ch.isalpha() for ch in t2.texto) >= 3)
            if eh_branco and not tem_area and n_unid_dentro >= 2 and n_alfa3 >= 3:
                avisos.append(f"pág {pno}: '{t.dados['numero']}' descartado — "
                              "quadro de texto com datas (não é célula)")
                continue
            confiantes.append(cel)
        elif tem_area:
            # número com área associada: glifos visíveis ⇒ unidade real.
            # (o teste antigo de "balão/etiqueta" descartava números VISÍVEIS
            # com área — ex.: faixas compartilhadas do Venice com rótulo
            # "junta B"/"1 Quadra" por trás — e apagava unidades reais;
            # números verdadeiramente encobertos já caem no teste acima.)
            if not cel.tem_celula_real and not clipado and not _texto_escuro_visivel(cel):
                avisos.append(f"pág {pno}: '{t.dados['numero']}' descartado — número encoberto "
                              "por outro elemento do desenho (sem célula própria)")
                continue
            if not clipado and not _numero_visivel(cel):
                avisos.append(f"pág {pno}: '{t.dados['numero']}' descartado — número encoberto "
                              "por outro elemento do desenho")
                continue
            confiantes.append(cel)
        else:
            # grade no papel: números alinhados sem célula nem área (Solar
            # Brasilis C pinta só as células vendidas; LIVRE fica sem rect).
            # 2ª chance: número perto de células reais (≤18 pt) e alinhado com
            # a grade em janela larga — números deslocados do centro da célula
            # (Venice 925/619) não podem ser perdidos; rótulos rotacionados
            # ("TORRE 03") ficam longe das células e sem mesma linha/coluna.
            dig = t.dados["dig"]
            mesmos = [c2 for c2 in celulas
                      if len(c2.num_tok.dados["dig"]) == len(dig)]
            alinhados = sum(1 for c2 in mesmos
                            if c2 is not cel and
                            (abs(c2.num_tok.cx - t.cx) <= 2.0 or
                             abs(c2.num_tok.cy - t.cy) <= 2.0))
            reais = _rects_reais
            perto = any(dist_ret(r, t.bbox) <= 18.0 for r in reais)
            # alinhamento de LINHA apenas (|Δcy|≤5): números deslocados do
            # centro da célula continuam na linha da grade; rótulos de rodapé
            # ("RUA 430") podem cair na coluna certa mas não na linha certa
            alinh_largo = sum(1 for c2 in mesmos
                              if c2 is not cel and
                              abs(c2.num_tok.cy - t.cy) <= 5.0)
            if len(mesmos) >= 4 and (alinhados >= 2 or
                                     (perto and alinh_largo >= 2)):
                # número invisível (texto branco/encoberto, p. ex. '203'
                # escondido sob o papel no Venice Park) não é unidade: os
                # glifos precisam contrastar com o fundo local
                if not clipado and not _texto_escuro_visivel(cel):
                    avisos.append(f"pág {pno}: '{t.dados['numero']}' ignorado — "
                                  "número invisível no render (texto encoberto/branco)")
                    continue
                cel.obs = (cel.obs + " célula sem preenchimento").strip()
                confiantes.append(cel)
            else:
                avisos.append(f"pág {pno}: '{t.dados['numero']}' ignorado — sem área e fora de célula "
                              "pintada (provável título/rodapé)")
    celulas = confiantes
    return {"page": page, "pno": pno, "words": words, "toks": toks,
            "formas_fill": formas_fill, "formas_all": formas_all,
            "fills_todos": fills_todos,
            "celulas": celulas, "metodo_pav": metodo_pav}


def finalizar_pagina(prep, legenda, cfg: Config, avisos):
    """Passada 2: status com a legenda GLOBAL do documento."""
    pno, page = prep["pno"], prep["page"]
    toks, celulas = prep["toks"], prep["celulas"]
    formas_fill, formas_all = prep["formas_fill"], prep["formas_all"]

    # células sem número (Cob / GARDEN com área) — aba complementar
    outras = []
    idx_unid = {c.num_tok.idx for c in celulas}
    usados = set()
    for rect, fill, stroke in formas_all:
        if not _celula_elegivel(rect) or fill is None:
            continue
        dentro = [t for t in toks if t.idx not in idx_unid
                  and contem_total(rect, t.bbox, folga=0.5)]
        if not dentro or any(t.tipo == "unidade" for t in dentro):
            continue
        # o rect é o PRÓPRIO rect de uma célula extraída (número que atravessa
        # a borda do rect, ≥70% dentro — caso "610 Cob" do MOMENT)? então
        # Cob/área pertencem à UNIDADE, não a uma fração sem número
        if any(cx2.rect and abs(cx2.rect.x0 - rect.x0) < 2.0
               and abs(cx2.rect.y0 - rect.y0) < 2.0
               and abs(cx2.rect.x1 - rect.x1) < 2.0
               and abs(cx2.rect.y1 - rect.y1) < 2.0 for cx2 in celulas):
            continue
        marc = [t for t in dentro if t.tipo == "marcador"]
        areas = [t for t in dentro if t.tipo == "area"]
        if not marc or not areas:
            continue
        if _textbox(dentro):
            continue
        cor = cor_no_ponto(formas_fill, rect.x0 + rect.width / 2, rect.y0 + rect.height / 2)
        if legenda and all(it.origem.startswith(ORIGEM_TOM) for it in legenda):
            status_outra = status_por_tom(cor, cfg)[0]     # documento só com tons
        else:
            st, _orig = casar_cor(cor, legenda, cfg)
            status_outra = st.status if st else status_por_tom(cor, cfg)[0]
        outras.append({"pagina": pno, "pav": None,
                       "marcador": "/".join(m.dados["marcador"] for m in marc),
                       "area": areas[0].dados["v"], "status": status_outra,
                       "cor": hex_rgb_str(cor) if cor else "#Papel"})
        usados |= {t.idx for t in dentro}
    # frações restantes: par marcador+área encostados (≤22 pt) que nenhuma
    # célula cobriu — célula EMOLDURADA sem preenchimento próprio (ex. garden
    # "3" do Vitta A, delimitado só pelas linhas pretas do quadro GARDENS)
    _marcs = [t for t in toks if t.tipo == "marcador"
              and t.idx not in idx_unid and t.idx not in usados
              and t.dados.get("marcador") in ("GARDEN", "COB")]
    _areas_l = [t for t in toks if t.tipo == "area"
                and t.idx not in idx_unid and t.idx not in usados]
    for m in _marcs:
        par = min((a for a in _areas_l
                   if abs(a.cy - m.cy) <= 14 and abs(a.cx - m.cx) <= 22),
                  key=lambda a: math.hypot(a.cx - m.cx, a.cy - m.cy),
                  default=None)
        if par is None:
            continue
        reg = fitz.Rect(min(m.x0, par.x0) - 2, min(m.y0, par.y0) - 2,
                        max(m.x1, par.x1) + 2, max(m.y1, par.y1) + 2)
        # o par pertence a uma célula NUMERADA já extraída? (número que
        # cruza o reg, ou área igual à de uma célula vizinha — caixas grandes
        # podem gerar rect pequeno, só em volta do número)
        if any((reg & c.num_tok.bbox).get_area()
               > 0.3 * c.num_tok.bbox.get_area() for c in celulas):
            continue
        if any(cel.area is not None
               and abs(cel.area - par.dados["v"]) <= max(0.05, 0.005 * par.dados["v"])
               and cel.rect and dist_ret(cel.rect, m.bbox) <= 40.0
               for cel in celulas):
            continue
        cor = cor_no_ponto(formas_fill, (reg.x0 + reg.x1) / 2,
                           (reg.y0 + reg.y1) / 2)
        if legenda and all(it.origem.startswith(ORIGEM_TOM) for it in legenda):
            status_outra = status_por_tom(cor, cfg)[0]
        else:
            st, _orig = casar_cor(cor, legenda, cfg)
            status_outra = st.status if st else status_por_tom(cor, cfg)[0]
        outras.append({"pagina": pno, "pav": None,
                       "marcador": m.dados.get("marcador", "?"),
                       "area": par.dados["v"], "status": status_outra,
                       "cor": hex_rgb_str(cor) if cor else "#Papel"})
        usados |= {m.idx, par.idx}

    # documento cuja legenda inteira veio da REGRA DE TONS (rótulos não são
    # texto): a regra manda DIRETO — ΔE contra os itens renomeados podia puxar
    # cinza-claro (#BFBFBF) para o branco (LIVRE) ou tom parecido para outra
    # família, já que a cor do item é só representativa
    so_tons = bool(legenda) and all(it.origem.startswith(ORIGEM_TOM) for it in legenda)

    unidades = []
    for cel in celulas:
        t = cel.num_tok
        obs = cel.obs
        st, fam = None, None
        if so_tons:
            status, fam = status_por_tom(cel.cor, cfg)
            origem = f"tom {fam}"
            # documento cuja legenda INTEIRA não é texto vetorial: registra na
            # Observação que o status veio da regra de tons (nada fica como
            # "não identificado" — cada linha diz de onde o status veio)
            extra = f"status por tom — família {fam} (legenda não vetorial)"
            obs = (obs + " " + extra).strip()
        else:
            st, origem = casar_cor(cel.cor, legenda, cfg)
            if st is None:
                # nada na legenda cobre a cor (ou célula sem preenchimento):
                # REGRA FIXA DE TONS — azul/vermelho=VENDIDA, amarelo/verde/bege/
                # cinza=RESERVADA, branco/sem cor=LIVRE
                status, fam = status_por_tom(cel.cor, cfg)
                origem = f"tom {fam}"
                extra = f"status por tom — família {fam}"
                if cel.cor is None:
                    extra += " (sem preenchimento)"
                obs = (obs + " " + extra).strip()
                avisos.append(f"pág {pno}: unidade {t.dados['numero']} cor "
                              f"{cel.cor_hex} fora da legenda — {status} por tom ({fam})")
            else:
                status = st.status
        permutante = False
        if cfg.coluna_permutante:
            rot_item = ""
            if st is not None:
                rot_item = st.rotulo_original or st.status or ""
            if "PERMUT" in normaliza(rot_item) or fam == "verde":
                permutante = True
        u = Unidade(pagina=pno, bloco=cel.bloco, pav=cel.pav,
                    numero=t.dados["numero"], varanda=cel.varanda,
                    cobertura=cel.cobertura, area=cel.area, status=status,
                    cor_hex=cel.cor_hex, obs=obs, origem_status=origem,
                    permutante=permutante)
        if t.expandido:
            u.obs = (u.obs + " código expandido da célula estreita").strip()
        unidades.append(u)
    return unidades, outras


def extrair(pdf_path, cfg: Config):
    doc = fitz.open(pdf_path)
    avisos = []
    nome_dev = aplicar_ajuste(cfg, pdf_path, doc)
    if nome_dev:
        partes = []
        if cfg.verde_status:
            partes.append(f"verde → {cfg.verde_status}")
        if cfg.coluna_permutante:
            partes.append("coluna Permutante (sim/não)")
        avisos.append("ajuste do empreendimento " + nome_dev + ": " + "; ".join(partes))
    pal = palavras_status(cfg)
    preps = []
    for pno, page in enumerate(doc, start=1):
        preps.append(preparar_pagina(page, pno, cfg, pal, avisos))
    # --- legenda por página (páginas podem ter legendas parciais: UNION, Solar B)
    metodos_leg = set()
    for prep in preps:
        page, celulas = prep["page"], prep["celulas"]
        leg, m_leg = detectar_legenda(page, prep["words"], prep["toks"],
                                      prep["formas_all"], celulas, pal,
                                      prep["formas_fill"])
        metodos_leg.add(m_leg)
        prep["metodo_leg"] = m_leg
        prep["legenda_pag"] = juntar_legendas(leg, cfg)
    # --- legenda GLOBAL: só de páginas com legenda de verdade (fichas/rótulos);
    #     fallbacks por página (COR agrupado, fichas sem rótulo) NÃO contaminam
    #     o documento quando existe legenda real em alguma página
    tem_real = any(it.origem.startswith(("legenda do PDF", "palavra-chave", "texto colorido"))
                   for prep in preps for it in prep["legenda_pag"])
    tem_posicional = any(it.origem.startswith("ficha da legenda")
                         for prep in preps for it in prep["legenda_pag"])
    por_nome = collections.defaultdict(list)
    for prep in preps:
        for it in prep["legenda_pag"]:
            if tem_real and it.origem.startswith(("agrupamento", "ficha da legenda")):
                continue
            if it.origem.startswith("agrupamento") and tem_posicional:
                continue  # o posicional já nomeia as cores da legenda
            por_nome[normaliza(it.status)].append(it)
    todas_celulas = [c for prep in preps for c in prep["celulas"]]
    legenda_final = []
    for chave, itens in por_nome.items():
        cores = {}
        for it in itens:
            hx = hex_rgb_str(it.rgb)
            cores.setdefault(hx, []).append(it)
        if len(cores) == 1:
            legenda_final.append(itens[0])
            continue
        def n_casam(hx):
            rgb = hex_rgb(hx)
            return sum(1 for c in todas_celulas if c.cor is not None and
                       (delta_e(c.cor, rgb) <= 18 or
                        (delta_e(c.cor, rgb) > 18 and
                         _dist_matiz(colorsys.rgb_to_hsv(*c.cor)[0] * 360,
                                     colorsys.rgb_to_hsv(*rgb)[0] * 360) <= 12 and
                         colorsys.rgb_to_hsv(*c.cor)[1] >= 0.25)))
        melhor_hx = max(cores, key=lambda hx: (n_casam(hx), -itens[0].ordem))
        avisos.append(f"legenda '{itens[0].status}': cores conflitantes " +
                      ", ".join(cores) + f" — usando {melhor_hx} (mais células)")
        vencedor = cores[melhor_hx][0]
        legenda_final.append(LegendaItem(status=vencedor.status, rgb=hex_rgb(melhor_hx),
                                         neutra=vencedor.neutra, ordem=vencedor.ordem,
                                         origem=vencedor.origem, rect=vencedor.rect))
    legenda_final.sort(key=lambda it: it.ordem)
    # --- fichas/cores anônimas ("COR k"): a legenda EXISTE, mas os rótulos
    #     não são texto (legendas rasterizadas como imagem ou rótulos
    #     convertidos em curvas). Nomeia pela REGRA FIXA DE TONS, fundindo os
    #     que caem no mesmo status (vermelho e azul → Vendida, por exemplo).
    #     (roda ANTES da padronização, para não se auto-fundir)
    cor_anon = [it for it in legenda_final if re.match(r"^COR \d+", it.status)]
    if cor_anon:
        fundidas = []
        for it in cor_anon:
            st_tom, fam = status_por_tom(it.rgb, cfg)
            hx = hex_rgb_str(it.rgb)
            alvo = next((x for x in legenda_final
                         if x is not it and not re.match(r"^COR \d+", x.status) and
                         normaliza(canon_status(x.status, x.rgb, cfg)[0]) ==
                         normaliza(st_tom)), None)
            if alvo is None:
                it.rotulo_original = it.status
                it.status = st_tom
                it.criterio_canon = _crit_tom(fam, "tom da legenda", cfg)
                it.origem = f"{ORIGEM_TOM} — família {fam}"
            else:
                if hx != hex_rgb_str(alvo.rgb) and hx not in alvo.extras:
                    alvo.extras.append(f"{hx} — tom {fam}")
                fundidas.append(it)
        legenda_final = [it for it in legenda_final if it not in fundidas]
    # --- PADRONIZAÇÃO DO STATUS (cliente): toda legenda vira Disponível,
    #     Reservada ou Vendida. O rótulo original fica preservado em
    #     rotulo_original (aba Legenda mostra a conversão).
    for it in legenda_final:
        if not it.rotulo_original:
            it.rotulo_original = it.status
        if not it.criterio_canon:
            st, crit = canon_status(it.status, it.rgb, cfg)
            it.status = st
            it.criterio_canon = crit

    # --- cores de células FORA da legenda (em TODAS as páginas, inclusive as
    #     com legenda real, como células cinza sem entrada): status pela regra
    #     de tons, um item por status — hexes adicionais ficam nos "extras"
    nao_cobertas = collections.Counter()
    for prep in preps:
        for cel in prep["celulas"]:
            if cel.cor is None:
                continue
            st, _ = casar_cor(cel.cor, legenda_final, cfg)
            if st is None:
                nao_cobertas[cel.cor_hex] += 1
    for hx in sorted(nao_cobertas, key=lambda x: -nao_cobertas[x]):
        rgb = hex_rgb(hx)
        st_tom, fam = status_por_tom(rgb, cfg)
        # prefere fundir no item de legenda da MESMA família de tom (ex.: verde
        # → PERMUTANTE, não no LIVRE que só coincidiu no status final)
        alvo = next((x for x in legenda_final
                     if normaliza(x.status) == normaliza(st_tom) and
                     status_por_tom(x.rgb, cfg)[1] == fam), None)
        if alvo is None:
            alvo = next((x for x in legenda_final
                         if normaliza(x.status) == normaliza(st_tom)), None)
        if alvo is not None:
            if hx != hex_rgb_str(alvo.rgb) and hx not in alvo.extras:
                alvo.extras.append(f"{hx} — tom {fam}")
            continue
        legenda_final.append(LegendaItem(
            status=st_tom, rgb=rgb,
            neutra=(colorsys.rgb_to_hsv(*rgb)[1] < NEUTRA_S),
            ordem=900 + len(legenda_final),
            origem=f"{ORIGEM_TOM} — família {fam}", rect=None,
            rotulo_original="",
            criterio_canon=_crit_tom(fam, "tom da célula", cfg, "cor fora da legenda")))
    legenda_final.sort(key=lambda it: it.ordem)
    # --- reconciliação de blocos (família de códigos) — antes da passada 2
    reconciliar_blocos(preps, avisos)

    # --- passada 2
    unidades, outras_total, metodos = [], [], set()
    for prep in preps:
        us, outras = finalizar_pagina(prep, legenda_final, cfg, avisos)
        unidades.extend(us)
        outras_total.extend(outras)
        metodos.add((prep.get("metodo_leg", "?"), prep["metodo_pav"]))
    # transparência: código repetido no MESMO bloco/pavimento/página (o mapa
    # desenha a mesma unidade duas vezes) — nenhuma cópia é descartada
    repetidos = collections.Counter(
        (u.pagina, u.bloco, u.pav, u.numero) for u in unidades)
    for u in unidades:
        if repetidos[(u.pagina, u.bloco, u.pav, u.numero)] > 1:
            u.obs = (u.obs +
                     " código repetido no mapa (2+ células com o mesmo código)"
                     ).strip()
    return unidades, legenda_final, outras_total, metodos, avisos


def main():
    ap = argparse.ArgumentParser(description="Extrator generalizado de mapas de disponibilidade (PDF vetorial).")
    ap.add_argument("pdf")
    ap.add_argument("-o", "--saida")
    ap.add_argument("--csv", action="store_true")
    ap.add_argument("--config")
    ap.add_argument("--limiar-de", type=float, default=45.0)
    ap.add_argument("--limiar-matiz", type=float, default=25.0)
    args = ap.parse_args()

    cfg = carregar_config(args.config)
    cfg.limiar_de = args.limiar_de
    cfg.limiar_matiz = args.limiar_matiz

    unidades, legenda, outras, metodos, avisos = extrair(args.pdf, cfg)
    metodo_leg = "; ".join(sorted({m[0] for m in metodos}))
    metodo_pav = "; ".join(sorted({m[1] for m in metodos}))
    usou_tom = (any(it.origem.startswith(ORIGEM_TOM) for it in legenda) or
                any("por tom" in a for a in avisos))
    if usou_tom:
        metodo_leg += ("; REGRA DE TONS (legenda não vetorial): "
                       "azul/vermelho=Vendida, amarelo/verde/bege/cinza=Reservada, "
                       "branco=Disponível")

    nota_ajuste = None
    if cfg.empreendimento:
        partes = []
        if cfg.verde_status:
            partes.append(f"verde → {cfg.verde_status}")
        if cfg.coluna_permutante:
            n_sim = sum(1 for u in unidades if u.permutante)
            partes.append(f"coluna Permutante: {n_sim} 'sim' / "
                          f"{len(unidades) - n_sim} 'não'")
        nota_ajuste = f"{cfg.empreendimento}: " + "; ".join(partes)
        print(f"Ajuste do empreendimento: {nota_ajuste}")

    base = args.pdf.rsplit("/", 1)[-1].rsplit(".", 1)[0]
    xlsx = args.saida or f"{base}_disponibilidade.xlsx"
    escrever_xlsx(unidades, legenda, outras, metodo_leg, metodo_pav, avisos, xlsx,
                  usou_tom=usou_tom, coluna_permutante=cfg.coluna_permutante,
                  nota_ajuste=nota_ajuste)
    if args.csv:
        escrever_csv(unidades, xlsx.replace(".xlsx", ".csv"),
                     coluna_permutante=cfg.coluna_permutante)

    print("=" * 64)
    print(f"Arquivo: {args.pdf}")
    print(f"Unidades extraídas: {len(unidades)}  |  Células sem número: {len(outras)}")
    pis = sorted({(u.pagina, u.pav) for u in unidades}, key=lambda k: (k[0], _chave_pav(k[1])))
    print(f"Páginas/pavimentos: {len(pis)}")
    print(f"Legenda ({metodo_leg}) — conversão para o padrão:")
    for it in legenda:
        orig = it.rotulo_original or it.status
        conv = f"{orig} → {it.status}" if orig != it.status else it.status
        print(f"  • {conv:52s} {hex_rgb_str(it.rgb)}  [{it.criterio_canon}]")
        for ex in it.extras:
            print(f"      ↳ também {ex}")
    if avisos:
        print(f"Avisos ({len(avisos)}):")
        for a in avisos[:12]:
            print("  •", a)
        if len(avisos) > 12:
            print(f"  • … +{len(avisos) - 12} avisos")
    print(f"XLSX gravado: {xlsx}")
    if args.csv:
        print(f"CSV  gravado: {xlsx.replace('.xlsx', '.csv')}")


if __name__ == "__main__":
    main()
