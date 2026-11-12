#!/usr/bin/env bash
# ============================================================================
# executar.sh — lançador do Extrator de Disponibilidade
# ============================================================================
# Escolhe o Python correto, faz diagnóstico e, se necessário, REPARA o
# ambiente antes de abrir a janela. Todos os passos ficam registrados em
# registro.log — se a janela não abrir, rode no terminal:
#   ~/.local/share/extrator-disponibilidade/executar.sh
# e consulte registro.log / erro.log na mesma pasta.
# ============================================================================
DIR="$(cd "$(dirname "$0")" && pwd)"
LOG="$DIR/registro.log"

# registro rotativo (nunca passa de ~1 MB)
[ -f "$LOG" ] && [ "$(stat -c%s "$LOG" 2>/dev/null || echo 0)" -gt 1000000 ] && : > "$LOG"

passo() { echo "[$(date '+%d/%m/%Y %H:%M:%S')] $*" >> "$LOG"; }

passo "=== lançando o aplicativo (pid $$) ==="

# um python "serve" se enxerga a interface (gi), o leitor de PDF e o gerador de Excel
tem_tudo() { "$1" -c "import gi, fitz, openpyxl" 2>>"$LOG"; }

# instala as dependências do motor no python indicado (com requirements.txt
# quando existir — o atualizador o mantém — ou direto pelas bibliotecas)
instalar_deps_py() {
  local py="$1"; shift
  if [ -f "$DIR/requirements.txt" ]; then
    "$py" -m pip install --quiet --disable-pip-version-check -r "$DIR/requirements.txt" "$@"
  else
    "$py" -m pip install --quiet --disable-pip-version-check PyMuPDF openpyxl "$@"
  fi
}

# 1) caminho normal: venv do próprio aplicativo ------------------------------
if [ -x "$DIR/venv/bin/python" ] && tem_tudo "$DIR/venv/bin/python"; then
  passo "modo 1 — venv do aplicativo"
  exec "$DIR/venv/bin/python" "$DIR/extrator_gui.py" "$@"
fi
passo "venv ausente, quebrada ou incompleta — procurando alternativas"

# 2) python do sistema + bibliotecas da venv (injeção via PYTHONPATH) --------
SP="$(ls -d "$DIR"/venv/lib/python3.*/site-packages 2>/dev/null | head -n 1)"
if [ -n "$SP" ] && tem_tudo "$(command -v python3)"; then
  passo "modo 2 — python do sistema + site-packages da venv ($SP)"
  exec env PYTHONPATH="$SP${PYTHONPATH:+:$PYTHONPATH}" \
    "$(command -v python3)" "$DIR/extrator_gui.py" "$@"
fi

# 3) reparo: recria a venv (rolagem do Solus pode ter trocado o Python) ------
passo "modo 3 — recriando a venv (reparo automático)…"
rm -rf "$DIR/venv"
if python3 -m venv --system-site-packages "$DIR/venv" 2>>"$LOG"; then
  if instalar_deps_py "$DIR/venv/bin/python" 2>>"$LOG" \
     && tem_tudo "$DIR/venv/bin/python"; then
    passo "reparo concluído — executando com a venv recriada"
    exec "$DIR/venv/bin/python" "$DIR/extrator_gui.py" "$@"
  fi
fi

# 4) último recurso: python do sistema com pacotes de usuário ----------------
passo "modo 4 — python do sistema com pip --user"
instalar_deps_py "$(command -v python3)" --user 2>>"$LOG" || true
passo "executando com o python do sistema (último recurso)"
exec "$(command -v python3)" "$DIR/extrator_gui.py" "$@"
