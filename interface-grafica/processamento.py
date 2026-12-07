#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
processamento.py — camada de processamento do Extrator de Disponibilidade
==========================================================================
Faz a ponte entre a interface gráfica (extrator_gui.py) e o motor de extração
(extrator_disponibilidade.py). NÃO depende de GTK: pode ser testada no
terminal e reaproveitada por qualquer outra interface.

API pública:
  processar_pdf(caminho_pdf, pasta_saida=None, gerar_csv=True, nome_saida=None)
      → dict com o resultado de UM arquivo (levanta exceção se falhar)
  processar_lote(caminhos, pasta_saida=None, gerar_csv=True, progresso=None)
      → lista de dicts (nunca levanta exceção; erros vêm no dict de cada item)
"""

from __future__ import annotations

import collections
import os
import re
import sys
import traceback

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

# O motor fica ao lado da interface instalada ou na raiz do clone.
raiz_repo = os.path.dirname(BASE_DIR)
if not os.path.isfile(os.path.join(BASE_DIR, "extrator_disponibilidade.py")):
    if os.path.isfile(os.path.join(raiz_repo, "extrator_disponibilidade.py")):
        sys.path.append(raiz_repo)

import extrator_disponibilidade as eng

STATUS_PADRAO = ("Disponível", "Reservada", "Vendida")


def _nome_base(caminho_pdf: str) -> str:
    return re.sub(r"\.pdf$", "", os.path.basename(caminho_pdf), flags=re.I)


def extrair_mapa(pdf):
    """Usa os mesmos critérios de disponibilidade nas duas telas do aplicativo."""
    cfg = eng.carregar_config(None)
    cfg.limiar_de = 45.0
    cfg.limiar_matiz = 25.0
    return eng.extrair(os.fspath(pdf), cfg), cfg


def processar_pdf(caminho_pdf, pasta_saida=None, gerar_csv=True, nome_saida=None):
    """Extrai UM PDF e grava o .xlsx (e opcionalmente o .csv).

    Levanta exceção em caso de problema — quem chama decide como tratar.
    """
    pdf_abs = os.path.abspath(caminho_pdf)
    if not os.path.isfile(pdf_abs):
        raise FileNotFoundError(f"arquivo não encontrado: {caminho_pdf}")
    base = _nome_base(pdf_abs)
    pasta = os.path.abspath(pasta_saida) if pasta_saida else os.path.dirname(pdf_abs)
    os.makedirs(pasta, exist_ok=True)
    xlsx = os.path.join(pasta, nome_saida or f"Disponibilidade_{base}.xlsx")

    (unidades, legenda, outras, metodos, avisos), cfg = extrair_mapa(pdf_abs)

    metodo_leg = "; ".join(sorted({m[0] for m in metodos}))
    metodo_pav = "; ".join(sorted({m[1] for m in metodos}))
    usou_tom = (any(it.origem.startswith(eng.ORIGEM_TOM) for it in legenda) or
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

    eng.escrever_xlsx(unidades, legenda, outras, metodo_leg, metodo_pav, avisos,
                      xlsx, usou_tom=usou_tom,
                      coluna_permutante=cfg.coluna_permutante,
                      nota_ajuste=nota_ajuste)

    csv_path = None
    if gerar_csv:
        csv_path = (xlsx[:-5] + ".csv") if xlsx.lower().endswith(".xlsx") else (xlsx + ".csv")
        eng.escrever_csv(unidades, csv_path, coluna_permutante=cfg.coluna_permutante)

    contagem = collections.Counter(u.status for u in unidades)
    return {
        "pdf": pdf_abs,
        "ok": True,
        "erro": None,
        "traceback": None,
        "xlsx": xlsx,
        "csv": csv_path,
        "unidades": len(unidades),
        "status": {s: int(contagem.get(s, 0)) for s in STATUS_PADRAO},
        "pavimentos": len({(u.pagina, u.pav) for u in unidades}),
        "outras": len(outras),
        "avisos": list(avisos),
        "legenda": [(it.rotulo_original or it.status, it.status,
                     eng.hex_rgb_str(it.rgb)) for it in legenda],
        "metodo_legenda": metodo_leg,
        "usou_tom": bool(usou_tom),
    }


def processar_lote(caminhos, pasta_saida=None, gerar_csv=True, progresso=None):
    """Processa uma lista de PDFs, um a um, na ordem recebida.

    `progresso` recebe dicionários (no MESMO thread do chamador):
      {"tipo": "inicio",  "total": N}
      {"tipo": "arquivo-inicio", "atual": i, "nome": ...}
      {"tipo": "arquivo", "atual": i, "nome": ..., "msg": ..., "ok": bool,
       "res": dict}
      {"tipo": "fim", "ok": k, "falhas": m}
    Nenhum item interrompe o lote: erros ficam registrados no próprio dict.
    """
    resultados = []
    total = len(caminhos)
    if progresso:
        progresso({"tipo": "inicio", "total": total})
    ok = falhas = 0
    usados = set()
    for i, pdf in enumerate(caminhos, 1):
        nome = os.path.basename(pdf)
        if progresso:
            progresso({"tipo": "arquivo-inicio", "atual": i, "nome": nome})
        nome_saida = None
        if pasta_saida:
            destino = os.path.join(os.path.abspath(pasta_saida),
                                   f"Disponibilidade_{_nome_base(nome)}.xlsx")
            k = 2
            while destino.lower() in usados:
                nome_saida = f"Disponibilidade_{_nome_base(nome)} ({k}).xlsx"
                destino = os.path.join(os.path.abspath(pasta_saida), nome_saida)
                k += 1
        try:
            r = processar_pdf(pdf, pasta_saida, gerar_csv, nome_saida)
            usados.add(r["xlsx"].lower())
            ok += 1
            msg = f"concluído — {r['unidades']} unidades"
        except Exception as e:  # noqa: BLE001 — o lote nunca deve parar
            r = {
                "pdf": os.path.abspath(pdf), "ok": False,
                "erro": f"{type(e).__name__}: {e}",
                "traceback": traceback.format_exc(limit=4),
                "xlsx": None, "csv": None, "unidades": 0,
                "status": {s: 0 for s in STATUS_PADRAO},
                "pavimentos": 0, "outras": 0, "avisos": [], "legenda": [],
                "metodo_legenda": "", "usou_tom": False,
            }
            falhas += 1
            msg = f"erro — {r['erro']}"
        r["nome"] = nome
        resultados.append(r)
        if progresso:
            progresso({"tipo": "arquivo", "atual": i, "nome": nome,
                       "msg": msg, "ok": r["ok"], "res": r})
    if progresso:
        progresso({"tipo": "fim", "ok": ok, "falhas": falhas})
    return resultados


# uso direto pelo terminal: python processamento.py mapa.pdf [mapa2.pdf …]
if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("uso: python processamento.py mapa.pdf [mapa2.pdf …]")
        sys.exit(1)
    res = processar_lote(sys.argv[1:])
    for r in res:
        alvo = r["xlsx"] or r["erro"]
        print(f"{'OK ' if r['ok'] else 'ERRO'}  {r['nome']} → {alvo}")
