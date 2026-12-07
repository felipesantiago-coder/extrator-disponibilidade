#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
atualizador.py — atualização automática do Extrator de Disponibilidade
=======================================================================
Verifica na API do GitHub se há versão mais nova do aplicativo no
repositório remoto e, se houver, baixa o pacote (tarball), substitui os
arquivos instalados e grava o novo commit em `versao.json`. Determinístico:
só rede + arquivos.

Repositório: felipesantiago-coder/extrator-disponibilidade (branch main)

Uso pela interface:
  cfg = ler_config(dir_inst)   # {"token": str, "auto": bool}
  r = verificar_e_atualizar(dir_inst, token=cfg["token"])
  # r = {"checado", "atualizado", "de", "para", "arquivos", "deps",
  #      "erro", "mensagem"}

Uso pelo terminal:
  python atualizador.py                          # verifica e atualiza
  python atualizador.py --somente-verificar      # só consulta
  python atualizador.py --dir DIR --token TOKEN

Arquivos controlados (tarball → pasta de instalação):
  extrator_disponibilidade.py          → extrator_disponibilidade.py
  interface-grafica/extrator_gui.py    → extrator_gui.py
  interface-grafica/processamento.py   → processamento.py
  interface-grafica/atualizador.py     → atualizador.py
  interface-grafica/README.md          → README.md
  interface-grafica/icone/*.png        → icone/*.png
  requirements.txt                     → requirements.txt (vira `pip install`)
"""

from __future__ import annotations

import io
import json
import os
import subprocess
import sys
import tarfile
import urllib.error
import urllib.request
from datetime import datetime, timezone

REPO = "felipesantiago-coder/extrator-disponibilidade"
BRANCH = "main"
API_COMMITS = f"https://api.github.com/repos/{REPO}/commits/{BRANCH}"
API_TARBALL = f"https://api.github.com/repos/{REPO}/tarball/{BRANCH}"
AGENTE = "extrator-disponibilidade-atualizador"

MAPA_ARQUIVOS = {
    "extrator_disponibilidade.py": "extrator_disponibilidade.py",
    "interface-grafica/precos_automatico.py": "precos_automatico.py",
    "interface-grafica/precos_motor.py": "precos_motor.py",
    "interface-grafica/precos_gui.py": "precos_gui.py",
    "interface-grafica/precos_moment.json": "precos_moment.json",
    "interface-grafica/extrator_gui.py": "extrator_gui.py",
    "interface-grafica/processamento.py": "processamento.py",
    "interface-grafica/atualizador.py": "atualizador.py",
    "interface-grafica/README.md": "README.md",
    "requirements.txt": "requirements.txt",
}
PASTA_ICONE_ORIGEM = "interface-grafica/icone/"
PASTA_ICONE_DESTINO = "icone/"

ARQ_VERSAO = "versao.json"
ARQ_CONFIG = "config.json"


# ------------------------------------------------------------- versão --
def ler_versao(dir_inst):
    """Commit gravado na instalação (ou None se desconhecido)."""
    try:
        with open(_caminho(dir_inst, ARQ_VERSAO), encoding="utf-8") as f:
            d = json.load(f)
        return str(d.get("commit") or "") or None
    except Exception:  # noqa: BLE001
        return None


def gravar_versao(dir_inst, commit, origem):
    dados = {"commit": commit, "origem": origem,
             "verificado_em": datetime.now(timezone.utc).isoformat(timespec="seconds")}
    with open(_caminho(dir_inst, ARQ_VERSAO), "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)


# -------------------------------------------------------- configuração --
def ler_config(dir_inst):
    """Preferências do atualizador: token de leitura + atualização automática."""
    cfg = {"token": "", "auto": True}
    try:
        with open(_caminho(dir_inst, ARQ_CONFIG), encoding="utf-8") as f:
            d = json.load(f)
        if isinstance(d.get("token"), str):
            cfg["token"] = d["token"].strip()
        if isinstance(d.get("auto"), bool):
            cfg["auto"] = d["auto"]
    except Exception:  # noqa: BLE001
        pass
    return cfg


def gravar_config(dir_inst, token="", auto=True):
    caminho = _caminho(dir_inst, ARQ_CONFIG)
    fd = os.open(caminho, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        json.dump({"token": (token or "").strip(), "auto": bool(auto)},
                  f, ensure_ascii=False, indent=2)
    try:  # garante a permissão restrita mesmo se o arquivo já existia
        os.chmod(caminho, 0o600)
    except OSError:
        pass


# ---------------------------------------------------------------- rede --
def _caminho(dir_inst, nome):
    return os.path.join(dir_inst, nome)


def _cabecalhos(token=None):
    h = {"User-Agent": AGENTE, "Accept": "application/vnd.github+json"}
    if token:
        h["Authorization"] = f"token {token}"
    return h


def _requisicao(url, token=None, timeout=15):
    req = urllib.request.Request(url, headers=_cabecalhos(token))
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def obter_sha_remoto(token=None, timeout=15):
    """SHA do último commit da branch. Levanta RuntimeError se inacessível."""
    try:
        dados = json.loads(_requisicao(API_COMMITS, token, timeout).decode("utf-8"))
        return str(dados.get("sha")) or None
    except urllib.error.HTTPError as e:
        if e.code == 404:
            raise RuntimeError("repositório remoto inacessível (HTTP 404) — "
                               "se ele for privado, informe o token em Configurações")
        if e.code == 403:
            raise RuntimeError("limite de consultas ao GitHub atingido "
                               "(HTTP 403) — tente mais tarde")
        raise RuntimeError(f"GitHub respondeu HTTP {e.code}")
    except RuntimeError:
        raise
    except Exception as e:  # noqa: BLE001
        raise RuntimeError(f"sem conexão com o GitHub ({type(e).__name__})")


# ------------------------------------------------------------ aplicação --
def aplicar_atualizacao(dir_inst, token=None, timeout=120, progresso=None):
    """Baixa o tarball da branch e substitui os arquivos do aplicativo.

    Grava cada destino com escrita atômica (tmp + os.replace) e nunca sai
    da pasta de instalação. Devolve a lista de arquivos atualizados.
    """
    def aviso(msg):
        if progresso:
            progresso(msg)

    base = os.path.abspath(dir_inst)
    pacote = _requisicao(API_TARBALL, token, timeout)
    aviso("pacote baixado — extraindo arquivos…")
    atualizados = []
    with tarfile.open(fileobj=io.BytesIO(pacote), mode="r:*") as tar:
        membros = tar.getmembers()
        if os.path.isfile(os.path.join(base, "precos_gui.py")):
            remotos = {m.name.split("/", 1)[-1] for m in membros if m.isfile()}
            modulo_precos = {rel for rel in MAPA_ARQUIVOS if "/precos_" in rel}
            if not modulo_precos.issubset(remotos):
                raise RuntimeError("O pacote remoto ainda não inclui a função Atualizar preços.")
        for membro in membros:
            if not membro.isfile():
                continue
            partes = membro.name.split("/", 1)
            if len(partes) != 2:
                continue  # pula a pasta-raiz do tarball
            rel = partes[1]
            destino = MAPA_ARQUIVOS.get(rel)
            if destino is None and rel.startswith(PASTA_ICONE_ORIGEM) \
                    and rel.endswith(".png"):
                destino = PASTA_ICONE_DESTINO + rel[len(PASTA_ICONE_ORIGEM):]
            if destino is None:
                continue
            destino_abs = os.path.abspath(os.path.join(base, destino))
            if os.path.commonpath([destino_abs, base]) != base:
                continue  # segurança: nada fora da pasta de instalação
            os.makedirs(os.path.dirname(destino_abs), exist_ok=True)
            dados = tar.extractfile(membro).read()
            tmp = destino_abs + ".novo"
            with open(tmp, "wb") as f:
                f.write(dados)
            os.replace(tmp, destino_abs)
            atualizados.append(destino)
            aviso(f"atualizado: {destino}")
    return atualizados


def _atualizar_dependencias(dir_inst):
    """`pip install -r requirements.txt` no ambiente do aplicativo (se houver)."""
    req = _caminho(dir_inst, "requirements.txt")
    if not os.path.isfile(req):
        return None
    venv_py = os.path.join(dir_inst, "venv", "bin", "python")
    if os.path.isfile(venv_py):
        cmd = [venv_py, "-m", "pip", "install", "--quiet",
               "--disable-pip-version-check", "-r", req]
    elif sys.prefix != getattr(sys, "base_prefix", sys.prefix):
        cmd = [sys.executable, "-m", "pip", "install", "--quiet",
               "--disable-pip-version-check", "-r", req]
    else:
        cmd = [sys.executable, "-m", "pip", "install", "--quiet", "--user",
               "--disable-pip-version-check", "-r", req]
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=300)
        if r.returncode == 0:
            return "dependências verificadas/atualizadas (pip)"
        return f"pip terminou com código {r.returncode} — arquivos atualizados mesmo assim"
    except Exception as e:  # noqa: BLE001
        return f"pip indisponível ({type(e).__name__}) — arquivos atualizados mesmo assim"


def verificar_e_atualizar(dir_inst, token=None, progresso=None):
    """Fluxo completo: compara commits e, se houver novidade, baixa e aplica."""
    def aviso(msg):
        if progresso:
            progresso(msg)

    local = ler_versao(dir_inst)
    aviso("consultando o GitHub…")
    try:
        remoto = obter_sha_remoto(token)
    except RuntimeError as e:
        return {"checado": False, "atualizado": False, "de": local,
                "para": None, "arquivos": [], "deps": None, "erro": str(e),
                "mensagem": f"Não foi possível verificar atualizações — {e}"}
    if local and local == remoto:
        return {"checado": True, "atualizado": False, "de": local,
                "para": remoto, "arquivos": [], "deps": None, "erro": None,
                "mensagem": "O aplicativo já está na versão mais recente."}
    aviso("nova versão encontrada — baixando…")
    try:
        arquivos = aplicar_atualizacao(dir_inst, token, progresso=progresso)
    except Exception as e:  # noqa: BLE001
        return {"checado": True, "atualizado": False, "de": local,
                "para": remoto, "arquivos": [], "deps": None,
                "erro": f"{type(e).__name__}: {e}",
                "mensagem": f"Falha ao aplicar a atualização: {e}"}
    deps = _atualizar_dependencias(dir_inst)
    gravar_versao(dir_inst, remoto, "atualizacao automatica")
    return {"checado": True, "atualizado": True, "de": local, "para": remoto,
            "arquivos": arquivos, "deps": deps, "erro": None,
            "mensagem": f"Atualizado para a versão {(remoto or '')[:7]} "
                        f"({len(arquivos)} arquivos). Reinicie o aplicativo "
                        f"para ativar."}


# ------------------------------------------------------------ terminal --
if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(
        description="Verifica/aplica atualizações do Extrator de Disponibilidade.")
    ap.add_argument("--dir", default=os.path.dirname(os.path.abspath(__file__)))
    ap.add_argument("--token", default=None)
    ap.add_argument("--somente-verificar", action="store_true")
    a = ap.parse_args()
    if a.somente_verificar:
        try:
            rem = obter_sha_remoto(a.token)
        except RuntimeError as e:
            print("ERRO:", e)
            sys.exit(1)
        loc = ler_versao(a.dir)
        print("commit local :", loc or "(desconhecido)")
        print("commit remoto:", rem)
        print("situação:", "atualizado" if loc == rem else "HÁ ATUALIZAÇÃO")
    else:
        cfg = ler_config(a.dir)
        r = verificar_e_atualizar(a.dir, token=a.token or cfg["token"],
                                  progresso=lambda m: print("·", m))
        print(r["mensagem"])
        if r["arquivos"]:
            print("  arquivos:", ", ".join(r["arquivos"]))
        if r["deps"]:
            print("  deps:", r["deps"])
        sys.exit(0 if not r["erro"] else 1)
