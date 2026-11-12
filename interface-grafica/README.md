# Extrator de Disponibilidade — aplicativo de desktop

Aplicativo com ícone próprio no menu do sistema, feito para transformar
**mapas de disponibilidade em PDF vetorial** (mapas de unidades de
empreendimentos imobiliários) em **planilhas Excel** organizadas — sem IA e
sem OCR, lendo os dados exatos que estão dentro do próprio PDF.

Funciona no **Solus (GNOME)** e em qualquer Linux com Python 3 e GTK 3.

---

## O que o aplicativo faz

- Você **arrasta os PDFs** para a janela (ou usa o botão *Adicionar PDFs*),
  quantos quiser, de empreendimentos diferentes.
- Clica em **Gerar Excel** e acompanha a barra de progresso.
- Cada mapa gera, na pasta escolhida (por padrão, a mesma pasta do PDF):
  - `Disponibilidade_<nome do mapa>.xlsx` — abas **Unidades** (Página, Bloco,
    Pavimento, Unidade, V, Cobertura, Área, Status e Observação), **Resumo**
    (totais por pavimento/bloco e status), **Legenda** (cores encontradas no
    mapa e a conversão para o padrão) e **Outras células** (frações sem
    número, como Cob e Garden);
  - `Disponibilidade_<nome do mapa>.csv` (opcional, padrão brasileiro:
    separador `;`, decimal com vírgula).
- O **Status é sempre um dos três valores padrão**: `Disponível`,
  `Reservada` ou `Vendida` — para todas as unidades, sem exceção.

O motor de extração é o mesmo já validado em 19 mapas reais (DEMARTINI,
VENICE PARK, UNION, QPG, VIVACITÉ, Villa Bianco, Vitta, Solar Brasilis,
PORTAL DO PARQUE, ILLUMINATO, UNITÉ, MOMENT, LET PARQUE, RODRIGO MUNIZ,
ENNIUS MUNIZ…), incluindo as exceções conhecidas: **Venice Park** (verde =
Disponível + coluna *Permutante* com sim/não) e **Illuminato/Unité** (verde =
Vendida — Venda Direta Soltec).

---

## Requisitos

| Item | Para que serve | Já vem no Solus/GNOME? |
|---|---|---|
| Python 3 | executar o programa | Sim |
| PyGObject (`gi`) + GTK 3 | janela, botões, arrastar-e-soltar | Sim |
| PyMuPDF + openpyxl | ler o PDF e gerar o Excel | Não — o instalador cuida disso (precisa de internet uma única vez) |

Se o PyGObject não estiver presente (ex.: Solus sem GNOME completo):

```
sudo eopkg install python3-gobject libgtk-3
```

---

## Instalação (3 passos, sem sudo)

1. Extraia o arquivo `Extrator-Disponibilidade-1.0.zip` em qualquer pasta.
2. Abra um terminal dentro da pasta extraída (no Nautilus: clique com o
   botão direito → *Abrir terminal*; ou no Ptyxis: `cd` até a pasta).
3. Rode:

```
./instalar.sh
```

Pronto. O aplicativo aparece no **menu de aplicativos** (tecla Super →
digite "Extrator") com o ícone próprio, e o comando
`extrator-disponibilidade` fica disponível no terminal.

> No Nautilus também é possível dar dois cliques em `instalar.sh` e escolher
> *Executar*; se a opção não aparecer, use o terminal (passo 3).

Nada é instalado com root: tudo fica em `~/.local/share/extrator-disponibilidade`,
`~/.local/share/applications`, `~/.local/share/icons/hicolor` e `~/.local/bin`.

---

## Como usar

1. Abra o **Extrator de Disponibilidade** no menu de aplicativos.
2. **Arraste os PDFs** para a lista ou clique em *Adicionar PDFs*.
   - Arquivos repetidos são ignorados; a lista pode ser limpa ou ter itens
     removidos antes de gerar.
3. (Opcional) Em **Salvar em → Alterar…**, escolha a pasta de destino.
   Por padrão as planilhas ficam na mesma pasta de cada PDF.
4. (Opcional) Marque ou desmarque **Gerar também CSV**.
5. Clique em **Gerar Excel**. Cada linha mostra a situação: *Processando…*,
   *Concluído — Disponível X · Reservada Y · Vendida Z* (em verde) ou
   *Erro* (em vermelho).
6. Ao terminar, use **Abrir pasta das planilhas** para ver os arquivos.
7. **Dois cliques em qualquer linha** mostram os detalhes: unidades por
   status, legenda encontrada no mapa, avisos e, em caso de erro, o motivo
   técnico completo.

Dica: é possível abrir PDFs direto pelo gerenciador de arquivos com
"Abrir com… Extrator de Disponibilidade", ou pelo terminal:

```
extrator-disponibilidade mapa.pdf outro-mapa.pdf
```

---

## Desinstalação

```
bash desinstalar.sh        # dentro da pasta extraída do zip
```

Remove o programa, o ícone, o lançador e o comando de terminal.

---

## Problemas comuns

**"PyGObject (gi) não está disponível"** — instale com
`sudo eopkg install python3-gobject` (Solus) e rode `./instalar.sh` de novo.

**"GTK 3 não encontrado"** — `sudo eopkg install libgtk-3`.

**Falha ao instalar PyMuPDF/openpyxl** — verifique a internet. Sem internet,
no Solus: `sudo eopkg install python3-pymupdf python3-openpyxl` e rode o
instalador novamente (ele reutiliza o que já existe).

**O ícone não aparece no menu** — encerre a sessão e entre de novo, ou rode
`gtk-update-icon-cache -f ~/.local/share/icons/hicolor`.

**PDF digitalizado (imagem)** — o motor lê PDF **vetorial** (os mapas de
disponibilidade dos escritórios). PDF escaneado é imagem e exige OCR, que o
programa não usa de propósito: é o que garante 100% de precisão.

---

## Estrutura instalada

```
~/.local/share/extrator-disponibilidade/
├── extrator_gui.py               interface gráfica (GTK 3)
├── processamento.py              ponte interface ↔ motor
├── extrator_disponibilidade.py   motor de extração (mesmo do GitHub)
└── icone/extrator-disponibilidade-{256,512}.png
~/.local/share/applications/extrator-disponibilidade.desktop   lançador
~/.local/share/icons/hicolor/{256x256,512x512}/apps/…          ícone
~/.local/bin/extrator-disponibilidade                          comando
```

Motor de extração e código-fonte do projeto:
https://github.com/felipesantiago-coder/extrator-disponibilidade
