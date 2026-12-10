# Extrator de Disponibilidade (PDF vetorial → Excel/CSV)

Extrai, de mapas de disponibilidade em **PDF vetorial**, a lista de unidades por
pavimento/bloco com o status de cada uma — **sem IA e sem OCR**, 100% determinístico
(palavras com coordenadas + retângulos preenchidos na ordem de pintura).
Rótulos **vetorizados que o render clipa fora** — número de unidade pintado fora do
clip da própria célula, invisível no visualizador mas presente no arquivo (p. ex.
"606 Cob" do Moment, com só o "Cob" dentro da célula) — são recuperados do
texttrace do PDF e voltam para a célula dona pela parte visível do mesmo rótulo.

## Uso

```bash
python extrator_disponibilidade.py mapa.pdf
python extrator_disponibilidade.py mapa.pdf -o saida.xlsx --csv
python extrator_disponibilidade.py mapa.pdf --config ajustes.json   # opcional
```

Dependências: `pip install -r requirements.txt` (PyMuPDF + openpyxl).

## Interface gráfica (aplicativo instalável para o desktop)

A pasta [`interface-grafica/`](interface-grafica/) contém um **aplicativo de
desktop com ícone próprio no menu do sistema** (Linux/GNOME, testado no Solus):

- janela intuitiva: **arraste os PDFs** (ou use *Adicionar PDFs*), escolha a
  pasta de destino (opcional), clique em **Gerar Excel** e acompanhe a barra
  de progresso e o resultado arquivo por arquivo;
- **Atualizar empreendimento** recebe os três arquivos de forma **separada e
  organizada** — uma entrada própria para o PDF de disponibilidade, outra para
  o Excel atual e outra para o PDF de preços, cada uma por botão ou
  arrastar-e-soltar, com **Limpar** individual, aviso do que ainda falta e as
  escolhas lembradas entre sessões —, cruza os arquivos, mostra a conferência
  por unidade e grava uma cópia com as Gardens no pavimento 0;
- gera o mesmo `.xlsx` (+ `.csv` opcional, padrão BR) do modo terminal;
- instalação sem `sudo`: `./instalar.sh` cria o lançador, o ícone no menu de
  aplicativos e o comando `extrator-disponibilidade`; `./desinstalar.sh` remove tudo;
- detalhes por item (dois cliques na linha): unidades por status, legenda
  encontrada e avisos.

```
cd interface-grafica
./instalar.sh          # → menu de aplicativos: "Extrator de Disponibilidade"
```

## Saída (.xlsx)

| Aba | Conteúdo |
| --- | --- |
| **Unidades** | Página, Bloco (se houver), Pavimento, Unidade, V, Cobertura, Área (m²), Status, Permutante (só quando aplicável), Observação |
| **Resumo** | matriz pavimento × status + totais e área |
| **Legenda** | tabela de conversão: rótulo original do PDF → status do Excel, cor (hex) e critério |
| **Outras células** | células sem número (COB., GARDEN…) para nada ficar invisível |

O `--csv` grava o mesmo conteúdo da aba Unidades em formato brasileiro (`;`,
decimal com vírgula, UTF-8 BOM).

## Ordenação

A aba **Unidades** (e o CSV) vem ordenada por **Bloco em ordem alfabética/natural**
(`BLOCO A < BLOCO B < BLOCO D1 < BLOCO D2 < TORRE 25 < TORRE 602` — números em
ordem numérica), depois página, pavimento e número da unidade. A aba **Resumo**
segue a mesma ordem de blocos. Empreendimentos sem bloco mantêm a ordem
página → pavimento → número.

## Padrão de status (Excel contém EXATAMENTE estes 3 valores)

- **Disponível** — unidade livre (LIVRE, à venda…)
- **Reservada** — reservada **ou fora de venda** (RESERVA, RESERVADO, UN. DECORADA,
  TÉCNICA, BLOQUEADO…; e, no padrão de tons, amarelo/verde/bege/cinza)
- **Vendida** — vendida (VENDIDO, VENDAS, QUITADO, CONTRATADO…; e, no padrão de
  tons, azul/vermelho). **"VENDA DIRETA …" (canal de venda) é Vendida.**

A aba **Legenda** mostra a conversão feita (rótulo original → status), o critério
e o método de detecção.

## Regra fixa de tons (legenda não vetorial)

Quando a legenda está rasterizada (imagem/curvas) ou não cobre a cor de uma
célula, decide a família do tom por HSV: **azul/vermelho → Vendida;
amarelo/verde/bege/cinza → Reservada; branco/sem preenchimento → Disponível**.
A família fica registrada na Observação e no critério da Legenda.

## Ajustes por empreendimento (tabela no código, sem IA)

`AJUSTES_EMPREENDIMENTO` no `extrator_disponibilidade.py` — o empreendimento é
detectado pelo **nome do arquivo** (ou título vetorial do PDF):

| Empreendimento | Exceção |
| --- | --- |
| **VENICE PARK** | verde (legenda PERMUTANTE) → **Disponível**; Excel/CSV ganham a coluna **Permutante** (`sim` = legenda PERMUTANTE, `não` = demais) |
| **ILLUMINATO** | verde ("VENDA DIRETA SOLTEC") → **Vendida** |
| **UNITÉ** | verde ("VENDA DIRETA SOLTEC") → **Vendida** |

Para um novo empreendimento com regra própria, basta adicionar uma linha na tabela.

## Estrutura

| Arquivo | Papel |
| --- | --- |
| `extrator_disponibilidade.py` | extrator principal (v3 generalizado) |
| `interface-grafica/` | aplicativo instalável de desktop (GUI GTK 3 + instalador + ícone) |
| `verificar.py` | QA determinístico por PDF: pixel (150 dpi) × status atribuído, completude vetorial e chips excluídos |
| `regressao_referencia.py` | compara a extração fresh do PDF de referência com a planilha entregue |
| `rodar_campanha.py` | roda o extrator em lote sobre uma pasta de PDFs |

## Limitação

Vale apenas para **PDF vetorial** (texto e desenho como objetos). PDF digitalizado
(imagem) exige OCR e não garante 100% de precisão — fora do escopo.

## Validação

- Referência DEMARTINI (SQNW 303 PROJEÇÃO H): 84/84 unidades idênticas à planilha
  entregue (`regressao_referencia.py`) — Disponível 24 · Vendida 56 · Reservada 4.
- Campanha `rodar_campanha.py`: 19 mapas reais extraídos sem erro (entre eles
  VENICE PARK com coluna Permutante, ILLUMINATO e UNITÉ com verde → Vendida).
