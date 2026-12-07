#!/usr/bin/env python3
"""Atualiza preços e disponibilidade no modelo XLSX de cada empreendimento."""
import csv
from copy import copy
from dataclasses import dataclass
from io import BytesIO
import re
import unicodedata
from decimal import Decimal
from pathlib import Path

import fitz
from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import column_index_from_string

from processamento import eng, extrair_mapa
from precos_automatico import ler_automatico


def chave(value):
    text = unicodedata.normalize("NFKC", str(value)).strip().upper()
    text = " ".join(text.split())
    garden = re.fullmatch(r"(?:G|GARDE[NM])[- ]*(\d+)|(\d+)[- ]+GARDE[NM]", text)
    if garden:
        return "G" + str(int(garden[1] or garden[2]))
    tipo = re.fullmatch(r"(LOJA|VAGA)[ -]*(\d+)", text)
    if tipo:
        # LOJA 01 e LOJA 1 representam o mesmo cadastro.
        return tipo[1] + " " + str(int(tipo[2]))
    unidade = re.fullmatch(r"(?:APTO|UH|DUPLEX)\s*[- ]?\s*(\d+)", text)
    if unidade:
        return str(int(unidade[1]))
    return str(int(text)) if text.isascii() and text.isdigit() else text


def dinheiro(text):
    return Decimal(text.removeprefix("R$").strip().replace(".", "").replace(",", ".")).quantize(Decimal(".01"))


def ler_precos(path, perfil, csv_revisado=None):
    """Devolve preços com página de origem e avisos para a conferência."""
    if csv_revisado:
        return importar_precos_revisados(path, csv_revisado), ["Preços transcritos de um CSV revisado pelo usuário."]
    if perfil.get("modo_preco") != "automatico":
        return dados_pdf(path, perfil), []
    leitura = ler_automatico(path, perfil.get("paginas"))
    prices = {}
    for unit, bloco, valor, pagina in leitura.registros:
        key = chave(unit)
        if bloco:
            key = chave_bloco(bloco) + "-" + key
        if key in prices:
            raise ValueError(f"Unidade de preço repetida: {key}. Confira a tabela, os blocos ou use o modo manual.")
        prices[key] = dinheiro(valor), pagina
    if not prices:
        avisos = "\n".join(leitura.alertas[:5])
        raise ValueError("Nenhum preço pôde ser associado. Use Marcar colunas ou, se a tabela não tiver texto selecionável, importe um CSV revisado.\n" + avisos)
    return prices, leitura.alertas


def importar_precos_revisados(pdf, path):
    prices = {}
    with fitz.open(pdf) as doc, Path(path).open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream, delimiter=";")
        if not {"unidade", "preco", "pagina"} <= set(reader.fieldnames or []):
            raise ValueError("O CSV precisa das colunas unidade;preco;pagina. A coluna bloco é opcional.")
        for line, row in enumerate(reader, start=2):
            unit = (row.get("unidade") or "").strip()
            raw = (row.get("preco") or "").strip().removeprefix("R$").strip()
            page = (row.get("pagina") or "").strip()
            if (not unit or not re.fullmatch(r"(?:\d{1,3}(?:\.\d{3})+|\d+)(?:,\d{2})?", raw)
                    or not page.isascii() or not page.isdigit() or not 1 <= int(page) <= len(doc)):
                raise ValueError(f"Confira a unidade, preço em reais e página do PDF na linha {line} do CSV.")
            key = chave(unit)
            block = (row.get("bloco") or "").strip()
            if block:
                key = chave_bloco(block) + "-" + key
            if key in prices:
                raise ValueError(f"Unidade repetida na linha {line} do CSV: {key}.")
            prices[key] = dinheiro(raw), int(page)
    if not prices:
        raise ValueError("O CSV de preços revisados está vazio.")
    return prices


def dados_pdf(path, profile):
    unit_pattern = re.compile(profile.get("padrao_unidade", r"\d{3,4}"), re.I)
    price_pattern = re.compile(profile.get("padrao_preco", r"(?:\d{1,3}(?:\.\d{3})+|\d+)(?:,\d{2})?"))
    prices = {}
    with fitz.open(path) as document:
        selected = profile.get("paginas", list(range(1, len(document) + 1)))
        if not selected or len(set(selected)) != len(selected):
            raise ValueError("Selecione páginas distintas no perfil.")
        for number in selected:
            if not 1 <= number <= len(document):
                raise ValueError(f"Página {number} fora do PDF.")
            page = document[number - 1]
            config = profile["pdf"] | profile.get("ajustes_por_pagina", {}).get(str(number), {})
            words = page.get_text("words")
            if not words:
                raise ValueError(f"Página {number} sem texto extraível.")
            top, bottom = config.get("linhas_y", [0, page.rect.height])
            if top >= bottom:
                raise ValueError(f"Faixa vertical inválida na página {number}.")
            tolerance = float(config.get("tolerancia_y", 3))
            if tolerance <= 0:
                raise ValueError("A tolerância vertical deve ser positiva.")

            def tokens(column, pattern):
                left, right = config[column]
                if left >= right:
                    raise ValueError(f"Faixa inválida em {column} na página {number}.")
                candidates = [word for word in words
                              if left <= (word[0] + word[2]) / 2 <= right
                              and top <= (word[1] + word[3]) / 2 <= bottom]
                if not config.get("agrupar_palavras", False):
                    return [(w[4], (w[1]+w[3])/2) for w in candidates if pattern.fullmatch(w[4])]
                lines = []
                for w in sorted(candidates, key=lambda x: (x[1]+x[3])/2):
                    y = (w[1]+w[3])/2
                    if not lines or abs(lines[-1][0]-y) > tolerance:
                        lines.append((y, []))
                    lines[-1][1].append(w)
                result = []
                for y, line in lines:
                    value = " ".join(w[4] for w in sorted(line, key=lambda x: x[0]))
                    if pattern.fullmatch(value):
                        result.append((value, y))
                return result

            units = tokens("unidade_x", unit_pattern)
            amounts = tokens("preco_x", price_pattern)
            if not units or not amounts:
                raise ValueError(f"Página {number} sem pares identificáveis. Revise as faixas ou a seleção de páginas.")
            used = set()
            for unit, y in units:
                candidates = [i for i, (_, py) in enumerate(amounts) if abs(y-py) <= tolerance]
                if len(candidates) != 1 or candidates[0] in used:
                    raise ValueError(f"Página {number}, unidade {unit}: preço ausente ou ambíguo.")
                index = candidates[0]
                used.add(index)
                key = chave(unit)
                if config.get("bloco"):
                    key = chave_bloco(config["bloco"]) + "-" + key
                if key in prices:
                    raise ValueError(f"Unidade repetida no PDF: {unit}. Use um identificador único.")
                prices[key] = dinheiro(amounts[index][0]), number
            if len(used) != len(amounts):
                raise ValueError(f"Página {number}: há valores na faixa de preço sem unidade correspondente.")
    return prices



def chave_bloco(value):
    return re.sub(r"^(?:BLOCO|TORRE)\s+", "", chave(value))


def eh_garden(value):
    return bool(re.search(r"\bGARDE[NM]S?\b", str(value or ""), re.I))


def codigo_garden(unit):
    return bool(re.fullmatch(r"G[- ]?\d+", unit))


def mapa_disponibilidade(pdf):
    (unidades, _, _, _, _), _ = extrair_mapa(pdf)
    if not unidades:
        raise ValueError("O Extrator não encontrou unidades no PDF de disponibilidade. Use um mapa vetorial compatível.")
    return unidades


@dataclass
class Linha:
    origem: int
    destino: int
    unidade: str
    preco_anterior: object
    preco: Decimal | None
    pagina_preco: int | None
    status_anterior: object
    status: str | None
    pagina_status: int | None
    criterio: str
    garden: bool
    pavimento: object = None

    @property
    def pode_limpar(self):
        return self.preco is None and self.preco_anterior not in ("", None)

    def acao_preco(self, limpar=False):
        if self.preco is not None:
            return "Valor do PDF"
        if not self.pode_limpar:
            return "Manter vazio"
        return "Limpar preço (confirmado)" if limpar else "Manter preço anterior"


@dataclass
class Conferencia:
    origem_xlsx: bytes
    config: dict
    linhas: list[Linha]
    precos_extras: list[str]
    status_extras: list[str]


def colunas(config):
    nomes = ("unidade", "preco", "status", "pavimento", "tipo", "bloco")
    cols = {name: column_index_from_string(config["coluna_" + name])
            for name in nomes if config.get("coluna_" + name)}
    if not {"unidade", "preco", "status", "pavimento"} <= cols.keys():
        raise ValueError("Selecione as colunas de unidade, preço, status e pavimento no Excel.")
    if len(set(cols.values())) != len(cols):
        raise ValueError("Cada campo deve apontar para uma coluna diferente.")
    return cols


def localizar(index, aliases, bloco, descricao):
    if bloco:
        # Prioriza a chave do bloco. Aceita código isolado apenas se o PDF
        # de origem realmente o publicou sem bloco.
        qualified = [f"{bloco}-{alias}" for alias in aliases]
        hits = [key for key in qualified if key in index]
        if not hits:
            hits = [key for key in aliases if key in index]
    else:
        hits = [key for key in index
                if key in aliases or any(key.endswith("-" + alias) for alias in aliases)]
    if len(hits) > 1:
        raise ValueError(f"{descricao}: código ambíguo. Confira a coluna Bloco e os identificadores do PDF.")
    return hits[0] if hits else None


def conferir(origem_xlsx, config, precos, disponibilidade):
    workbook = load_workbook(BytesIO(origem_xlsx))
    try:
        sheet = workbook[config["excel"]["aba"]]
        return _conferir_aba(origem_xlsx, sheet, config, precos, disponibilidade)
    finally:
        workbook.close()


def _conferir_aba(origem_xlsx, sheet, config, precos, disponibilidade):
    xl = config["excel"]
    cols = colunas(xl)
    first = int(xl["linha_inicial"])
    last = int(xl.get("linha_final") or sheet.max_row)
    if not 2 <= first <= last <= sheet.max_row or max(cols.values()) > sheet.max_column:
        raise ValueError("Confira as colunas e as linhas de dados da planilha.")
    status = {}
    for unit in disponibilidade:
        code = chave(unit.numero)
        block = chave_bloco(unit.bloco) if unit.bloco else ""
        key = f"{block}-{code}" if block else code
        if key in status:
            raise ValueError(f"Unidade repetida no PDF de disponibilidade: {key}.")
        if unit.status not in eng.STATUS_PADRAO:
            raise ValueError(f"Status não reconhecido para {key}.")
        status[key] = unit

    pattern = re.compile(xl.get("padrao_unidade", config.get("padrao_unidade", r"\d{3,4}")), re.I)
    linhas = []
    seen, used_prices, used_status = set(), set(), set()
    for row in range(first, last + 1):
        raw = sheet.cell(row, cols["unidade"]).value
        if raw is None or not str(raw).strip():
            continue
        code = chave(raw)
        if not pattern.fullmatch(str(raw).strip()) and not codigo_garden(code) and not re.fullmatch(r"(?:LOJA|VAGA) \d+", code):
            raise ValueError(f"Unidade inválida na linha {row}: {raw}. Confira o intervalo e o padrão.")
        bloco_excel = sheet.cell(row, cols["bloco"]).value if "bloco" in cols else None
        bloco = chave_bloco(bloco_excel) if bloco_excel else ""
        display = f"{bloco}-{code}" if bloco else code
        if display in seen:
            raise ValueError(f"Unidade repetida no Excel: {display}. Identifique também o bloco.")
        seen.add(display)
        tipo = sheet.cell(row, cols["tipo"]).value if "tipo" in cols else None
        pavimento = sheet.cell(row, cols["pavimento"]).value
        garden = codigo_garden(code) or eh_garden(tipo) or eh_garden(pavimento)
        aliases = {code}
        if codigo_garden(code):
            aliases.add(chave(re.sub(r"\D", "", code)))
        if code.isdigit():
            garden_key = localizar(status, {"G" + code}, bloco, display)
            if garden or (garden_key and not localizar(status, {code}, bloco, display)):
                aliases.add("G" + code)
        status_key = localizar(status, aliases, bloco, display)
        match = status.get(status_key)
        garden = garden or bool(match and (codigo_garden(chave(match.numero)) or eh_garden(match.obs)))
        price_key = localizar(precos, aliases, bloco, display)
        if (status_key and status_key in used_status) or (price_key and price_key in used_prices):
            raise ValueError(f"Mais de uma linha do Excel corresponde ao mesmo registro do PDF: {display}.")
        if status_key:
            used_status.add(status_key)
        if price_key:
            used_prices.add(price_key)
        price, page = precos.get(price_key, (None, None))
        old_price = sheet.cell(row, cols["preco"])
        old_status = sheet.cell(row, cols["status"])
        if old_price.data_type == "f" or (match and old_status.data_type == "f"):
            raise ValueError(f"A unidade {display} tem uma fórmula na célula de preço ou status a atualizar.")
        if garden and sheet.cell(row, cols["pavimento"]).data_type == "f":
            raise ValueError(f"O pavimento da Garden {display} é calculado por fórmula. Selecione uma coluna de pavimento editável.")
        linhas.append(Linha(row, row, display, old_price.value, price, page, old_status.value,
                            match.status if match else None, match.pagina if match else None,
                            match.origem_status if match else "", garden, pavimento))
    if not used_prices or not used_status:
        raise ValueError("É necessário encontrar unidades do Excel em ambos os PDFs. Confira os arquivos e os códigos.")

    # Mantém a sequência interna de cada grupo. Pavimentos zero e subsolos
    # já no início permanecem à frente das unidades Garden.
    demais = [linha for linha in linhas if not linha.garden]
    pos = 0
    for linha in demais:
        if not pavimento_nao_superior(linha.pavimento):
            break
        pos += 1
    gardens = [linha for linha in linhas if linha.garden]
    ordenadas = demais[:pos] + gardens + demais[pos:]
    for destino, linha in zip((item.origem for item in linhas), ordenadas):
        linha.destino = destino
    validar_movimentos(sheet, ordenadas)
    return Conferencia(origem_xlsx, xl, ordenadas, sorted(precos.keys() - used_prices),
                       sorted(status.keys() - used_status))


def pavimento_nao_superior(value):
    if value is None:
        return False
    text = eng.normaliza(str(value))
    if re.search(r"TERREO|PILOTIS|SUBSOLO", text):
        return True
    return bool(re.fullmatch(r"(?:PAVIMENTO\s+)?(?:0(?:\.0+)?|-\d+)(?:\s+PAVIMENTO)?", text))


def validar_movimentos(sheet, linhas):
    alteradas = {line.origem for line in linhas if line.origem != line.destino}
    if not alteradas:
        return
    if any(any(merge.min_row <= row <= merge.max_row for row in alteradas) for merge in sheet.merged_cells.ranges):
        raise ValueError("Há células mescladas nas linhas que precisam ser reordenadas para posicionar as Gardens.")
    for linha in linhas:
        if linha.origem != linha.destino:
            for cell in sheet[linha.origem]:
                if cell.data_type == "f" and not isinstance(cell.value, str):
                    raise ValueError(f"A fórmula especial de {cell.coordinate} impede a reordenação dessa linha.")


def novo(path, extensao):
    path = Path(path)
    if path.suffix.lower() != extensao:
        raise ValueError(f"Use a extensão {extensao}.")
    if path.exists():
        raise ValueError(f"O arquivo já existe: {path}")
    return path


def auditoria(path, resultado, limpar=()):
    limpar = validar_limpezas(resultado, limpar)
    with novo(path, ".csv").open("x", encoding="utf-8-sig", newline="") as stream:
        writer = csv.writer(stream, delimiter=";")
        writer.writerow(["Unidade", "Linha anterior", "Linha final", "Preço anterior", "Preço do PDF", "Página preço",
                         "Ação preço", "Status anterior", "Status final", "Página disponibilidade", "Critério", "Garden"])
        for r in resultado.linhas:
            writer.writerow([r.unidade, r.origem, r.destino, str(r.preco_anterior if r.preco_anterior is not None else "").replace(".", ","),
                             str(r.preco).replace(".", ",") if r.preco is not None else "", r.pagina_preco,
                             r.acao_preco(r.unidade in limpar), r.status_anterior, r.status or r.status_anterior, r.pagina_status,
                             r.criterio or "Sem registro no mapa: status anterior preservado", "Sim" if r.garden else ""])


def carregar_planilha(path):
    if Path(path).suffix.lower() != ".xlsx":
        raise ValueError("Selecione uma planilha .xlsx.")
    return load_workbook(path)


def reordenar_linhas(sheet, linhas):
    movidas = [r for r in linhas if r.origem != r.destino]
    snapshots = {}
    dimensoes = {}
    for linha in movidas:
        snapshots[linha.origem] = [(
            c.value, c.data_type, copy(c._style), copy(c.hyperlink), copy(c.comment), c.coordinate
        ) for c in sheet[linha.origem]]
        dimensoes[linha.origem] = copy(sheet.row_dimensions.get(linha.origem))
    for linha in movidas:
        for col, (value, tipo, style, link, comment, origem) in enumerate(snapshots[linha.origem], 1):
            cell = sheet.cell(linha.destino, col)
            cell.hyperlink = link
            if tipo == "f":
                value = Translator(value, origin=origem).translate_formula(cell.coordinate)
            cell.value = value
            cell.data_type = tipo
            cell._style = style
            cell.comment = comment
        dim = dimensoes[linha.origem]
        if dim is None:
            sheet.row_dimensions.pop(linha.destino, None)
        else:
            dim.index = linha.destino
            sheet.row_dimensions[linha.destino] = dim


def validar_limpezas(resultado, limpar):
    selecionadas = set(limpar)
    if not selecionadas <= {r.unidade for r in resultado.linhas if r.pode_limpar}:
        raise ValueError("A seleção inclui unidades que não podem ter o preço limpo.")
    return selecionadas


def salvar_copia(resultado, path, limpar=()):
    limpar = validar_limpezas(resultado, limpar)
    output = novo(path, ".xlsx")
    workbook = load_workbook(BytesIO(resultado.origem_xlsx))
    try:
        sheet = workbook[resultado.config["aba"]]
        cols = colunas(resultado.config)
        reordenar_linhas(sheet, resultado.linhas)
        for r in resultado.linhas:
            if r.preco is not None or r.unidade in limpar:
                sheet.cell(r.destino, cols["preco"]).value = r.preco
            if r.status is not None:
                sheet.cell(r.destino, cols["status"]).value = r.status
            if r.garden:
                sheet.cell(r.destino, cols["pavimento"]).value = 0
        with output.open("xb") as stream:
            try:
                workbook.save(stream)
            except Exception:
                stream.close()
                output.unlink()
                raise
    finally:
        workbook.close()
