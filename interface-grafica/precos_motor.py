#!/usr/bin/env python3
"""Atualiza preços de uma planilha a partir de uma tabela em PDF textual."""
import csv
import re
import unicodedata
from decimal import Decimal
from pathlib import Path

import fitz
from openpyxl import load_workbook
from openpyxl.utils.cell import column_index_from_string


def chave(value):
    text = unicodedata.normalize("NFKC", str(value)).strip().upper()
    text = " ".join(text.split())
    return str(int(text)) if text.isascii() and text.isdigit() else text


def dinheiro(text):
    return Decimal(text.removeprefix("R$").strip().replace(".", "").replace(",", ".")).quantize(Decimal(".01"))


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
                if key in prices:
                    raise ValueError(f"Unidade repetida no PDF: {unit}. Use um identificador único.")
                prices[key] = dinheiro(amounts[index][0]), number
            if len(used) != len(amounts):
                raise ValueError(f"Página {number}: há valores na faixa de preço sem unidade correspondente.")
    return prices


def comparar(sheet, profile, prices):
    xl = profile["excel"]
    unit_col = column_index_from_string(xl["coluna_unidade"])
    value_col = column_index_from_string(xl["coluna_preco"])
    first = int(xl["linha_inicial"])
    last = int(xl.get("linha_final") or sheet.max_row)
    if unit_col == value_col or not 2 <= first <= last <= sheet.max_row:
        raise ValueError("Confira as colunas e as linhas de dados da planilha.")
    pattern = re.compile(xl.get("padrao_unidade", profile.get("padrao_unidade", r"\d{3,4}")), re.I)
    seen = set()
    changes = []
    for row in range(first, last+1):
        raw = sheet.cell(row, unit_col).value
        if raw is None or not str(raw).strip():
            continue
        if not pattern.fullmatch(str(raw).strip()):
            raise ValueError(f"Unidade inválida na linha {row}: {raw}. Ajuste o intervalo ou o padrão.")
        unit = chave(raw)
        if unit in seen:
            raise ValueError(f"Unidade repetida na planilha: {unit}. Use um identificador único.")
        seen.add(unit)
        cell = sheet.cell(row, value_col)
        if cell.data_type == "f":
            raise ValueError(f"A célula de preço {cell.coordinate} contém uma fórmula.")
        new, page = prices.get(unit, (None, None))
        changes.append((unit, cell, new, page))
    common = seen & prices.keys()
    if not common:
        raise ValueError("Nenhuma unidade em comum. Confira o empreendimento e as colunas.")
    return changes, common, sorted(prices.keys() - seen)


def novo(path):
    path = Path(path)
    if path.suffix.lower() not in {".xlsx", ".csv"}:
        raise ValueError(f"Extensão inválida: {path}")
    if path.exists():
        raise ValueError(f"O arquivo já existe: {path}")
    return path


def auditoria(path, changes):
    path = novo(path)
    if path.suffix.lower() != ".csv":
        raise ValueError("O relatório deve usar a extensão .csv.")
    with path.open("x", encoding="utf-8-sig", newline="") as stream:
        writer = csv.writer(stream, delimiter=";")
        writer.writerow(["Unidade", "Linha Excel", "Preço anterior", "Preço do PDF", "Página PDF", "Ação"])
        for unit, cell, new, page in changes:
            old = cell.value
            old_text = str(old).replace(".", ",") if isinstance(old, (int, float)) else old
            new_text = str(new).replace(".", ",") if new is not None else None
            action = "Usar preço do PDF" if new is not None else "Limpar preço" if old not in (None, "") else "Manter vazio"
            writer.writerow([unit, cell.row, old_text, new_text, page, action])


def carregar_planilha(path):
    if Path(path).suffix.lower() != ".xlsx":
        raise ValueError("Selecione uma planilha .xlsx.")
    return load_workbook(path)


def salvar_copia(workbook, changes, path):
    output = novo(path)
    if output.suffix.lower() != ".xlsx":
        raise ValueError("A saída deve ser .xlsx.")
    anteriores = [(cell, cell.value) for _, cell, _, _ in changes]
    with output.open("xb") as stream:
        try:
            for _, cell, price, _ in changes:
                cell.value = price
            workbook.save(stream)
        except Exception:
            stream.close()
            output.unlink()
            raise
        finally:
            for cell, valor in anteriores:
                cell.value = valor
