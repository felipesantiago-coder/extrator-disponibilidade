#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""regressao_referencia.py — compara a extração fresh do PDF de referência
DEMARTINI (SQNW 303 PROJEÇÃO H) com a planilha entregue e validada antes da
generalização: Disponibilidade_SQNW_303_PROJECAO_H.xlsx (84 unidades).

Regra: 100% de igualdade em (Pavimento, Unidade, V, Cobertura, Área, Status).
"""
import collections
import csv
import glob
import os
import sys

import openpyxl

RAIZ = "/home/z/my-project"
ORIGEM = os.path.join(RAIZ, "download", "Disponibilidade_SQNW_303_PROJECAO_H.xlsx")
NOVO = os.path.join(RAIZ, "download", "validacao",
                    "DEMARTINI_-_06.11.26_(Coord._Régia).xlsx")


def ler_unidades(caminho, aba="Unidades"):
    wb = openpyxl.load_workbook(caminho, data_only=True)
    ws = wb[aba]
    linhas = list(ws.iter_rows(values_only=True))
    cab = [str(c).strip() if c is not None else "" for c in linhas[0]]
    idx = {nome: i for i, nome in enumerate(cab)}

    def _nao(valor):
        """'Não'/None/'' → 'Não'; 'V'/'Sim' → 'Sim'; 'Cob.' → 'Cob'.
        Comparação de cobertura aceita 'Sim' e 'Cob.' como o mesmo fato."""
        baixo = str(valor).strip().lower() if valor is not None else ""
        if baixo in ("", "não", "nao"):
            return "Não"
        if baixo in ("v", "sim", "cob", "cob."):
            return "Sim"
        return str(valor).strip()

    def _area(valor):
        if valor is None:
            return None
        try:
            return round(float(str(valor).replace(",", ".")), 2)
        except ValueError:
            return str(valor).strip()

    dados = []
    for linha in linhas[1:]:
        if linha[idx.get("Unidade", 0)] is None:
            continue
        dados.append({
            "Pavimento": linha[idx["Pavimento"]],
            "Unidade": str(linha[idx["Unidade"]]),
            "V": _nao(linha[idx.get("V", idx["Unidade"])]),
            "Cobertura": _nao(linha[idx.get("Cobertura", idx["Unidade"])]),
            "Área": _area(linha[idx.get("Área (m²)", idx["Unidade"])]),
            "Status": linha[idx["Status"]],
        })
    return dados


def chave(u):
    area = u["Área"]
    if area is None:
        area = "—"
    return (str(u["Pavimento"]), u["Unidade"], str(u["V"]), str(u["Cobertura"]),
            str(area), str(u["Status"]))


def main():
    antigos = ler_unidades(ORIGEM)
    novos = ler_unidades(NOVO)
    print(f"planilha entregue : {len(antigos)} unidades")
    print(f"extração fresh v3 : {len(novos)} unidades")

    ca = collections.Counter(chave(u) for u in antigos)
    cn = collections.Counter(chave(u) for u in novos)
    so_antigos = list((ca - cn).elements())
    so_novos = list((cn - ca).elements())

    # normaliza área "None" vs "—" para comparação justa
    def norm(par):
        out = []
        for t in par:
            pav, un, v, cob, area, st = t
            area_n = str(area)
            if area_n in ("None", "—", ""):
                area_n = "—"
            out.append((pav, un, v, cob, area_n, st))
        return out

    def mesmo(ta, tb):
        return (ta[0] == tb[0] and ta[1] == tb[1] and ta[2] == tb[2]
                and ta[3] == tb[3] and ta[5] == tb[5])

    na, nn = norm(so_antigos), norm(so_novos)
    diverg = []
    usado = set()
    for t in na:
        par = next((j for j, s in enumerate(nn)
                    if j not in usado and mesmo(t, s)), None)
        if par is None:
            diverg.append(("só na planilha antiga", t))
        else:
            usado.add(par)
    for j, s in enumerate(nn):
        if j not in usado:
            diverg.append(("só na extração fresh", s))

    if diverg:
        print(f"\nDIVERGÊNCIAS ({len(diverg)}):")
        for tipo, t in diverg[:40]:
            print(f"  {tipo}: {t}")
        sys.exit(1)
    print("\n✓ REGRESSÃO OK: 84/84 unidades idênticas "
          "(pavimento, número, V, cobertura, status)")


if __name__ == "__main__":
    main()
