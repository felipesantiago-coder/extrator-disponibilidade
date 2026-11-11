#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""rodar_campanha.py — lote completo: extrai todos os PDFs de teste
(upload/testes) + o PDF de referência DEMARTINI com o extrator v3
generalizado, gravando em download/validacao/.
"""
import glob
import os
import subprocess
import sys
import time

RAIZ = "/home/z/my-project"
EXTRATOR = os.path.join(RAIZ, "scripts", "extrator_disponibilidade.py")
SAIDA = os.path.join(RAIZ, "download", "validacao")
ALVOS = sorted(glob.glob(os.path.join(RAIZ, "upload", "testes", "*.pdf"))) + [
    os.path.join(RAIZ, "upload", "DEMARTINI - 06.11.26 (Coord. Régia).pdf"),
]


def main():
    os.makedirs(SAIDA, exist_ok=True)
    falhas = 0
    for caminho in ALVOS:
        base = os.path.splitext(os.path.basename(caminho))[0].strip()
        base = base.replace(" ", "_")
        xlsx = os.path.join(SAIDA, f"{base}.xlsx")
        t0 = time.time()
        proc = subprocess.run(
            [sys.executable, EXTRATOR, caminho, "-o", xlsx, "--csv"],
            capture_output=True, text=True, timeout=900)
        dt = time.time() - t0
        tag = "ok " if proc.returncode == 0 else "ERRO"
        if proc.returncode != 0:
            falhas += 1
        print(f"[{tag}] {dt:6.1f}s  {base}")
        if proc.returncode != 0:
            print(proc.stdout[-3000:])
            print(proc.stderr[-3000:])
        else:
            resumo = [l for l in proc.stdout.splitlines()
                      if l.strip() and not l.startswith((" ", "\t"))]
            for l in resumo[:8]:
                print("      ", l)
    print(f"\nconcluído: {len(ALVOS)} arquivos, {falhas} com erro")


if __name__ == "__main__":
    main()
