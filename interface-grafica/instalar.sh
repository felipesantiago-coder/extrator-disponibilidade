#!/usr/bin/env bash
# ============================================================================
# instalar.sh — Extrator de Disponibilidade (aplicativo de desktop, Linux)
# Instala tudo em ~/.local (sem sudo, sem mexer no sistema) e cria:
#   • o lançador no menu de aplicativos, com ícone próprio
#   • o comando de terminal  extrator-disponibilidade
# Testado no Solus (GNOME); funciona em qualquer Linux com Python 3 + GTK 3.
# ============================================================================
set -e

APP_ID="extrator-disponibilidade"
APP_NOME="Extrator de Disponibilidade"
VERSAO="1.18"
DIR_INST="$HOME/.local/share/$APP_ID"
DIR_APP="$HOME/.local/share/applications"
DIR_ICONES="$HOME/.local/share/icons/hicolor"
DIR_BIN="$HOME/.local/bin"
DIR_ORIG="$(cd "$(dirname "$0")" && pwd)"

msg()  { printf '\n\033[1;34m==>\033[0m %s\n' "$*"; }
ok()   { printf '\033[1;32m ✓\033[0m %s\n' "$*"; }
erro() { printf '\033[1;31m ✗ %s\033[0m\n' "$*"; }

echo "╭──────────────────────────────────────────────────────────╮"
printf  '│  Instalação do %-42s │\n' "$APP_NOME $VERSAO"
echo "╰──────────────────────────────────────────────────────────╯"

# 1) Python 3 ---------------------------------------------------------------
msg "Verificando Python 3…"
command -v python3 >/dev/null 2>&1 || { erro "Python 3 não encontrado."; exit 1; }
ok "Python 3: $(python3 --version 2>&1)"

# 2) PyGObject / GTK 3 (já fazem parte do GNOME, nada para instalar aqui) ----
msg "Verificando GTK 3 (PyGObject)…"
if ! python3 -c "import gi" 2>/dev/null; then
  erro "O módulo PyGObject (gi) não está disponível."
  echo "    No Solus:      sudo eopkg install python3-gobject"
  echo "    Debian/Ubuntu: sudo apt install python3-gi gir1.2-gtk-3.0"
  echo "    Fedora:        sudo dnf install python3-gobject gtk3"
  exit 1
fi
if ! python3 -c "import gi; gi.require_version('Gtk','3.0'); from gi.repository import Gtk" 2>/dev/null; then
  erro "GTK 3 não encontrado para o PyGObject."
  echo "    No Solus: sudo eopkg install libgtk-3   (se não achar: eopkg search gtk3)"
  exit 1
fi
ok "GTK 3 disponível"

# 3) Dependências do motor: PyMuPDF + openpyxl -------------------------------
msg "Preparando o ambiente Python (PyMuPDF + openpyxl)…"
# venv quebrada (ex.: o Solus atualizou o Python do sistema) é recriada do zero
if [ -d "$DIR_INST/venv" ] && ! "$DIR_INST/venv/bin/python" -c "import sys" 2>/dev/null; then
  echo "    (venv antiga quebrada encontrada — será recriada)"
  rm -rf "$DIR_INST/venv"
fi
PYTHON_USADO=""
if python3 -m venv --system-site-packages "$DIR_INST/venv" 2>/dev/null; then
  if "$DIR_INST/venv/bin/pip" install --quiet --disable-pip-version-check PyMuPDF openpyxl; then
    PYTHON_USADO="$DIR_INST/venv/bin/python"
  else
    echo "    (venv criada, mas o pip falhou — tentando pip --user)"
  fi
fi
if [ -z "$PYTHON_USADO" ]; then
  if python3 -m pip install --quiet --user --disable-pip-version-check PyMuPDF openpyxl; then
    PYTHON_USADO="$(command -v python3)"
  else
    erro "Não foi possível instalar PyMuPDF/openpyxl (sem internet?)."
    echo "    No Solus, uma alternativa sem internet:"
    echo "      sudo eopkg install python3-pymupdf python3-openpyxl"
    exit 1
  fi
fi
"$PYTHON_USADO" -c "import fitz, openpyxl" 2>/dev/null || {
  erro "Falha ao importar PyMuPDF/openpyxl no Python escolhido."; exit 1; }
ok "Motor de extração pronto"
if "$PYTHON_USADO" -c "import gi" 2>/dev/null; then
  ok "Interface (PyGObject) visível no ambiente do aplicativo"
else
  echo "    (a venv não enxerga a interface — o lançador executar.sh usará"
  echo "     automaticamente o Python do sistema para abrir a janela)"
fi

# 4) Arquivos do aplicativo ---------------------------------------------------
msg "Copiando arquivos…"
mkdir -p "$DIR_INST" "$DIR_INST/icone"
MOTOR_ORIG="$DIR_ORIG"
if [ ! -f "$MOTOR_ORIG/extrator_disponibilidade.py" ]; then
  MOTOR_ORIG="$DIR_ORIG/.."
fi
cp -f "$MOTOR_ORIG/extrator_disponibilidade.py" "$DIR_INST/"
cp -f "$DIR_ORIG/precos_motor.py" "$DIR_ORIG/precos_gui.py" "$DIR_ORIG/precos_moment.json" "$DIR_ORIG/precos_automatico.py" "$DIR_INST/"
cp -f "$DIR_ORIG/processamento.py"            "$DIR_INST/"
cp -f "$DIR_ORIG/extrator_gui.py"             "$DIR_INST/"
cp -f "$DIR_ORIG/atualizador.py"              "$DIR_INST/"
cp -f "$DIR_ORIG/executar.sh"                 "$DIR_INST/"
chmod +x "$DIR_INST/executar.sh"
cp -f "$DIR_ORIG/versao.json"                 "$DIR_INST/" 2>/dev/null || true
cp -f "$MOTOR_ORIG/requirements.txt"            "$DIR_INST/" 2>/dev/null || true
cp -f "$DIR_ORIG/icone/"*.png                 "$DIR_INST/icone/"
ok "Arquivos em $DIR_INST"

# 5) Ícone do sistema ----------------------------------------------------------
msg "Instalando o ícone do aplicativo…"
mkdir -p "$DIR_ICONES/256x256/apps" "$DIR_ICONES/512x512/apps"
cp -f "$DIR_ORIG/icone/extrator-disponibilidade-256.png" "$DIR_ICONES/256x256/apps/$APP_ID.png"
cp -f "$DIR_ORIG/icone/extrator-disponibilidade-512.png" "$DIR_ICONES/512x512/apps/$APP_ID.png" 2>/dev/null || true
command -v gtk-update-icon-cache >/dev/null 2>&1 && \
  gtk-update-icon-cache -f -t "$DIR_ICONES" 2>/dev/null || true
ok "Ícone registrado no sistema"

# 6) Lançador no menu de aplicativos -------------------------------------------
msg "Criando o lançador (menu de aplicativos)…"
mkdir -p "$DIR_APP"
cat > "$DIR_APP/$APP_ID.desktop" <<EOF
[Desktop Entry]
Type=Application
Version=1.2
Name=Extrator de Disponibilidade
GenericName=Disponibilidade de unidades
Comment=Envie mapas em PDF vetorial e gere as planilhas Excel de disponibilidade
Exec=$DIR_INST/executar.sh
Path=$DIR_INST
Icon=$APP_ID
Terminal=false
Categories=Office;Spreadsheet;Engineering;
Keywords=disponibilidade;unidades;excel;pdf;imobiliario;mapa;
MimeType=application/pdf;
StartupNotify=true
EOF
chmod +x "$DIR_APP/$APP_ID.desktop"
command -v update-desktop-database >/dev/null 2>&1 && \
  update-desktop-database "$DIR_APP" 2>/dev/null || true
ok "Lançador criado: $DIR_APP/$APP_ID.desktop"

# 7) Comando de terminal ---------------------------------------------------------
mkdir -p "$DIR_BIN"
printf '#!/usr/bin/env bash\nexec "%s/executar.sh" "$@"\n' \
  "$DIR_INST" > "$DIR_BIN/$APP_ID"
chmod +x "$DIR_BIN/$APP_ID"
ok "Comando de terminal instalado: $DIR_BIN/$APP_ID"

cat <<FIM

──────────────────────────────────────────────────────────────────
  $APP_NOME $VERSAO instalado com sucesso!

  Como abrir:
    • Pressione a tecla Super (ou clique em Atividades) e digite
      "Extrator" — o aplicativo aparece com o ícone próprio.
    • No terminal:  extrator-disponibilidade  (ou com PDFs direto:
      extrator-disponibilidade mapa.pdf)

  Atualizações: o aplicativo se atualiza sozinho a partir do GitHub
  (ao abrir e a cada 6 horas). Em "Configurações" no app é possível
  ajustar isso e, se o repositório for privado, informar o token.

  Se a janela não abrir: rode no terminal
    ~/.local/share/extrator-disponibilidade/executar.sh
  e consulte registro.log e erro.log na mesma pasta — o lançador
  registra o diagnóstico e repara o ambiente sozinho.

  Para desinstalar:
    bash "$DIR_ORIG/desinstalar.sh"
──────────────────────────────────────────────────────────────────
FIM
