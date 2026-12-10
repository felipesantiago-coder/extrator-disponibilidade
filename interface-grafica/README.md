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
- **Rótulos vetorizados que o desenho esconde** também viram unidade
  (v1.19): quando o PDF pinta o número da unidade FORA do clip da própria
  célula — invisível no visualizador, embora vetorizado no arquivo, como no
  Moment (só o "Cob" aparece dentro da célula vermelha do 606) — o texto é
  recuperado do fluxo de conteúdo e associado à célula certa pela parte
  visível do mesmo rótulo ("Cob" + área). A recuperação é determinística,
  sem imagem e sem IA, e só acrescenta texto que a leitura normal não traz.

### Atualizar empreendimento

1. Abra **Atualizar empreendimento**. Os três arquivos do mesmo
   empreendimento são enviados de forma **separada e organizada** — cada um
   tem uma entrada própria: **PDF de disponibilidade**, **Excel atual** e
   **PDF de preços**. Preencha cada entrada pelo botão ou **arrastando o
   arquivo para o espaço dela** (a entrada recusa o tipo errado com um aviso).
   **Limpar** troca um arquivo sem perder os outros, a linha “Falta enviar”
   mostra o que ainda não foi escolhido e as escolhas ficam **lembradas entre
   sessões** (restauradas na próxima abertura quando os arquivos ainda
   existirem; o registro fica em `precos_arquivos.json`, só no seu computador).
2. Confira a aba e as colunas de unidade, preço, status e pavimento. Use
   **Opções para outros formatos** para indicar a tipologia e o bloco no Excel.
3. Em **Leitura dos preços**, mantenha **Detectar cabeçalhos automaticamente**
   ou selecione **Marcar colunas no PDF** quando houver mais de uma opção de
   preço ou um layout que precise de ajuste. O **Perfil Moment** carrega o
   mapeamento manual testado para o PDF de dezembro de 2026.
4. Clique em **Comparar unidades**. Revise os preços com a página de
   origem, os status e a ordem das linhas. **Salvar conferência CSV** registra
   a revisão. **Salvar Excel atualizado** cria uma cópia do modelo original.

A leitura automática procura colunas como **VTN**, **Valor Total do Negócio**
e **Valor ou Preço de Venda**, distingue lojas e vagas identificadas e usa
o bloco quando ele aparece na tabela. Pode ler páginas de continuação que
mantêm o layout da anterior. Quando encontra mais de um total plausível,
solicita o mapeamento manual. Um cabeçalho detectado não comprova que todas
as linhas da página foram lidas.

Se uma unidade não for localizada no **PDF de preços**, o preço anterior
fica na planilha. A coluna **Limpar preço**, disponível na conferência,
permite confirmar a remoção unidade por unidade depois de verificar a
ausência no PDF. Se a unidade não constar no **mapa de disponibilidade**,
o status anterior é preservado e a ausência é indicada na conferência.

Em PDFs escaneados ou com os dados desenhados, use **Importar CSV de
preços revisados** e mantenha o PDF selecionado para indicar as páginas de
origem. Transcreva e revise as linhas neste formato, com ponto e vírgula
como separador e vírgula para os centavos:

```csv
unidade;preco;pagina;bloco
101;1200000,00;1;A
```

A coluna `bloco` é opcional. O programa confere valores, páginas e duplicatas,
mas cabe à revisão humana confirmar a transcrição. O recurso funciona
offline, sem IA e sem OCR.

Gardens identificadas pela tipologia, pelo código ou pelo mapa recebem
pavimento numérico **0** e aparecem antes do primeiro andar. Se uma linha
que precisaria mudar de lugar tiver células mescladas ou fórmulas especiais,
a exportação é interrompida. Fórmulas relativas nas linhas móveis são
ajustadas. Modelos com referências externas ou extensões do Excel merecem
conferência após a exportação.

Use **Salvar perfil** para reaproveitar mapeamentos. No modo manual, o JSON
aceita `ajustes_por_pagina` e `bloco` no mapeamento do PDF para qualificar
códigos repetidos. Também aceita códigos compostos, como `A-101`. Os campos
de coordenadas usam vírgula entre limites e ponto nos decimais.

Para atualizar de uma instalação anterior, abra o pacote e execute
`bash interface-grafica/instalar.sh`. Para abrir diretamente, use
`extrator-disponibilidade --atualizar`.

### De onde vem cada status (nenhuma unidade fica "não identificada")

A origem do status é auditável linha a linha na planilha:

1. **Legenda do próprio PDF** — a forma normal: a cor da célula casa com uma
   ficha da legenda cujo rótulo é texto do PDF ("LIVRE", "RESERVADO QB",
   "VENDIDO HOUSE"…). É a imensa maioria das unidades.
2. **Ajuste de empreendimento** — exceções registradas (Venice Park: verde =
   Disponível + coluna *Permutante*; Illuminato/Unité: verde = Vendida).
3. **Regra fixa de tons** — usada só quando o PDF não expõe a legenda como
   texto (legenda rasterizada como imagem, ou rótulos convertidos em curvas),
   ou quando uma cor de célula não tem entrada na legenda: azul/vermelho →
   `Vendida`; amarelo/verde/bege/cinza → `Reservada`; branco/sem
   preenchimento → `Disponível`. Regra determinística, sem IA e sem OCR.
   **Nesses casos a linha da unidade traz a nota na coluna Observação**
   ("status por tom — família …") e o método fica declarado na aba Legenda e
   no painel de detalhes do aplicativo — nada é decidido de forma silenciosa.
4. **Célula sem preenchimento** (papel branco) → `Disponível`; a Observação
   registra "célula sem preenchimento" quando isso acontece.

### Bloco único por página — anotação da torre vizinha não captura unidades (v1.11)

A página do **Bloco A do Vitta** traz, na margem esquerda, um rótulo
vertical **"BLOCO B"** — referência desenhada à torre vizinha, do mesmo jeito
que o "VIA M3" vertical no meio do mapa. Como ele fica colado à fileira do
pav. 1, o rótulo vizinho vencia o título por proximidade e as **11 unidades
101–111 entravam como BLOCO B**. O caso espelhado existia no Bloco B: um
"BLOCO A" solto sob a fileira do pav. 1 rotulava as 101–111 de lá como
BLOCO A.

Correção — regra geométrica geral, sem caso de arquivo embutido:

- se a **linha de título do topo** da página nomeia exatamente um bloco e
  **todo** rótulo fora dela aponta para um único outro bloco, sem declarar
  pavimento, a página descreve um bloco só: **todas as unidades recebem o
  bloco do título** (Vitta A → 148 un., todas BLOCO A; Vitta B → 143 un.,
  todas BLOCO B);
- mapas legítimos de vários blocos continuam intocados: o Portal do Parque
  II traz **A e B na própria linha de título** (dois rótulos de topo); UNION
  e Venice têm vários rótulos de seção (muitas vezes com pavimento
  declarado, "BLOCO B - 3º PAV"); o QPG não tem rótulo de bloco na linha
  mais alta — nenhuma dessas páginas cai na regra;
- regressão linha a linha contra a v1.10: os outros **17 mapas saem
  byte-idênticos**; nos dois Vitta muda só a coluna Bloco das 11 unidades
  do pav. 1 (área, status e observação intactos).

### Tira de torres e costura de lajes — Venice Park (v1.14)

Três famílias de erro de proximidade no Venice Park, todas corrigidas com
regras geométricas gerais:

- **Rótulo TORRE vertical só alcança a própria banda x (±40 pt)**: nas
  páginas sem o código da torre ("TORRE" solto) e mesmo com ele, o rótulo
  da tira capturava por proximidade a seção direita do Bloco B — as
  unidades 13-15 de cada pavimento entravam como TORRE C1. A numeração
  correta da torre C1 é 01-09 em todos os andares (9 unidades/pavimento);
- **Costura de lajes**: o envelope de cada prédio passa a ser o maior
  aglomerado de células cujo sufixo pertence ao NÚCLEO da laje (a maior
  cadeia contígua de sufixos pintados). Células na costura entre prédios
  vizinhos (a fração "X05" entre TORRE D1/D2, a ponta direita do Bloco E
  16-18, a fração "X10" da ponta esquerda do Bloco B) mudam para o lado
  cuja laje tem o sufixo como buraco — preenche-laje (nota 2) vence
  estender-lhe (nota ≤ 1). A identidade da torre rotulada só como
  "TORRE" continua inferida pela família de códigos (regra da v1.x);
- régua: lajes completas — A 01-22 (pav. ímpares 13-22), B 01-19,
  E 01-22, D1 01-10, D2 11-19, C1 01-09, C3 20-28.

- **fecho da costura (v1.13)**: o núcleo da laje passa a tolerar buracos de
  até 3 células (a seção 16-18 roubada não parte mais a laje 01-22 do Bloco
  E em duas cadeias — os trios 616-618/816-818/1016-1018 migram para o
  Bloco E); e quando um prédio tem células pintadas com o MESMO sufixo na
  página (a laje nunca repete unidade), a cópia mais distante do centro do
  corpo sai do envelope e migra para o vizinho cuja laje tem o sufixo como
  buraco — caso do "1010" duplicado do pav. 10 (a fração da ponta esquerda
  do Bloco B capturada como BLOCO A). Régua final extraída: A 01-22 (pav.
  ímpares 13-22), B 01-19, E 01-22, D1 01-10, D2 11-19, C1 01-09,
  C3 20-28 — 841 unidades, 0 divergências pixel×status.

- **página de térreo com "JUNTA" no lugar de "TORRE" (v1.14)**: a página do
  1º andar do Venice rotula as seções da faixa lateral como "JUNTA C2"/
  "JUNTA C3" (e uma "JUNTA" sem código no topo, onde as demais páginas têm
  "TORRE C1"). O motor agora aceita a palavra-chave vertical JUNTA como
  TORRE: os 120-128 passam a TORRE C3 pelo rótulo e os 101-109, pegos pelo
  rótulo nu "TORRE", são reconciliados pela família de códigos (o empate
  9×9 entre TORRE C1 e TORRE D1 se resolve pela distância ao layout,
  margem 2×) — o térreo da faixa deixou de virar "BLOCO C" e as 38
  unidades do 1º andar seguem no Excel como nas demais páginas;
- **ordem crescente de andares**: a aba "Unidades" (e o CSV) ordena por
  bloco → pavimento crescente (térreo → 1º → …) → número, sem depender da
  ordem das páginas no PDF (no Venice as páginas vão do pav. 10 ao 1, o
  que deixava os andares decrescentes). A coluna "Página" continua
  registando a página real de origem.

### Lojas fora, garagens dentro — quadros GARDENS e LOJAS (v1.10)

O térreo do **Bloco A do Vitta** reúne, na mesma página, quadros de tipos
de unidade diferentes numerados de forma parecida: **LOJAS 01–06** (com
zero à esquerda) e **GARDENS 1–5** (sem zero). Até a v1.9 o extrator
invertia o papel deles: as lojas entravam na aba Unidades (como "BLOCO B,
sem pavimento") e as garagens ficavam de fora — só apareciam, sem número,
na aba complementar *Outras células*.

Correção — regras geométricas gerais, sem caso de arquivo embutido:

- **Unidades sob um título LOJA(S)** são excluídas da planilha (o
  disponibilidade de unidades não deve conter lojas); o aplicativo registra
  o aviso "N unidade(s) do tipo LOJA excluída(s)". Um rótulo "Loja" SEM
  números abaixo dele (Rodrigo Muniz, loja real desenhada com rótulo
  próprio) continua intacto;
- **Células do quadro GARDENS com numeração própria** (dígito solto de 1-2
  dígitos + área + rótulo GARDEM) viram unidades **G1, G2, G3…** na aba
  Unidades — o prefixo G resolve a ambiguidade com lojas "01" e com os
  apartamentos "101"; frações GARDEN sem número (Solar Brasilis) seguem
  para *Outras células* como antes;
- o bloco da garagem é herdado da **coluna de células acima** (no Vitta A,
  a coluna 2xx do BLOCO A — o rótulo "BLOCO B", mais perto à esquerda,
  enganaria); as garagens também ficam de fora da análise de "corridas"
  de células, que sem isso perdia o corte que devolve as torres ao rótulo
  certo;
- números "G<n>" não participam da expansão de códigos curtos de
  pavimento ("G1" nunca vira "1G1").

Resultado no Bloco A do Vitta: **6 lojas fora, 5 garagens dentro**
(G1 Disponível 105,67 m²; G2 Vendida 75,73; G3 Disponível 80,57; G4
Vendida 75,73; G5 Reservada 77,58), total 148 unidades
(78 Disponíveis, 17 Reservadas, 53 Vendidas). Nos outros 18 mapas, a
saída ficou **idêntica byte a byte** à v1.9 (comparação unidade a unidade
de todas as colunas).

---

### Metragem íntegra — posse forte e leitura de faixa (v1.9)

Segunda auditoria completa da metragem nos 19 mapas (diferença célula a
célula contra o render do PDF) encontrou e corrigiu **33 valores** que
ainda escapavam à v1.8, todos regras geométricas gerais:

- **Fase A — posse forte de área empilhada**: em células "grade no papel"
  (sem retângulo próprio) a captura por raio era "o primeiro que pega" —
  o número de cima arrancava a área impressa logo abaixo do número de
  baixo, cascata linha a linha (VENICE TORRE: 1020 herdava a área do
  1028, o 1028 a do 1027…). Agora todo número reclama ANTES a sua área
  "hug" (2-12 pt empilhada, mesma coluna); colisão resolve pela
  convenção do mapa (a área pertence ao número ACIMA dela);
- **Leitura de faixa compartilhada**: no padrão "NUM (área) NUM (área)"
  a área fica 2-3 pt mais perto do número SEGUINTE, e ia para ele
  (Villa Bianco C101 ficava sem área e o C102 com duas). Áreas em faixa
  com 2+ números agora pertencem ao número à sua ESQUERDA;
- **Dígito fantasma**: quando o "2" de "2 QTOS" encosta na área, a
  extração funde as palavras ("54,26m²2") e o token deixava de ser área
  (Bloco B Vitta 1211). O lixo é removido com âncora de área obrigatória
  (m/²/)), sem truncar decimais.

Resultado: **Vitta B 1211 = 54,26; Villa Bianco C101 = 147,20; VENICE
PARK 31 células** (colunas TORRE C1/C3/D2 — 1020-1028, 906-909, 802-808,
822-827, 502/503, 401/402, 427/428, 208/209, 102/103) com o valor
correto do PDF, **0 status alterado**, 0 unidade a mais ou a menos e os
outros 17 mapas byte a byte iguais. As células que continuam sem área
(12 no VENICE, 30 na VIVACITÉ, mapas sem metragem impressa como LET
PARQUE e Solar Brasilis) foram conferidas uma a uma: **não existe o
texto da área no PDF** — nada é inventado.

---

### Integridade das áreas (metragem) — v1.8

Auditoria automatizada da **metragem** nos 19 mapas encontrou e corrigiu
um defeito real: em layouts com faixas desenhadas de uma vez (uma faixa
cobre 2+ colunas) ou com células "grade no papel" (sem retângulo próprio),
o token da área podia ser **engolido pela célula vizinha** — a unidade
ficava com a área vazia (caso relatado: DEMARTINI 208/308, que o PDF
mostra como 86,35) ou, pior, com a área do vizinho.

Correção — **arbitragem de posse da área**, determinística, sem IA:

- Um token de área só muda de dono para preencher célula **sem área
  nenhuma**, e só quando o dono atual tem ligação espacial fraca com ele
  (longe em x, ou flutuando acima do número, ou o dono já tem outro token
  empilhado próprio);
- o candidato tem de estar **empilhado com o token** (mesma coluna,
  2-30 pt) ou contido no **rect privado** da célula (faixas largas
  compartilhadas não contam);
- cada mudança tem de **melhorar estritamente** a ligação (colado >
  empilhado > mesma linha) — cadeias de posse em xadrez (token do 804 com
  o 803, do 803 com o 802…) se resolvem em passadas sucessivas;
- **área escrita com PONTO** ("32.56" em vez de "32,56", Venice Park) deixa
  de virar código de unidade fantasma: ela é reconhecida como área por
  contexto de linha ou por valor igual ao de uma área com vírgula da página;
- unidades antes descartadas por "sem área" (célula sem preenchimento em
  grade no papel) **voltam à planilha** quando recuperam a área.

Resultado da auditoria nos 19 mapas: **141 células recuperaram a área**
(DEMARTINI 208/308 = 86,35; PORTAL DO PARQUE II 903/906; MOMENT
108/203/308/408; UNION 107/132/232/332; Villa Bianco 102/302/304/402/602;
VENICE PARK 118 células), **31 valores trocados entre vizinhos corrigidos**,
**0 status alterado**, 3 códigos fantasma eliminados (derivados de áreas
com ponto) e 2 unidades reais recuperadas (VENICE 206-C1 e 305-C1). Células
que ficam sem área agora são **genuinamente sem área no PDF** (conferido
pixel a pixel no render).

---

### Integridade das unidades, blocos e pavimentos (v1.7)

Auditoria automatizada dos 19 mapas de teste confirmou: **nenhuma unidade
duplicada, nenhuma unidade faltando, nenhum bloco ou pavimento atribuído
errado**. Correções incluídas nesta versão, todas regras geométricas
gerais (sem caso de arquivo embutido):

- Rótulos falsos descartados: "LAJE TÉCNICA - BLOCO D", títulos
  "… - BLOCO A LOTE 1" e legendas de data não roubam mais células do mapa
  vizinho (UNION);
- Costura entre mapas lado a lado: o título que declara o pavimento
  ("BLOCO D - 1º PAVIMENTO" × "BLOCO B - MEZANINO") decide células de
  códigos iguais na borda entre dois mapas;
- Prédio-pirâmide com rótulo de torre na borda (QPG): o "TORRE 03" vertical
  só vale para as linhas ao lado dele; o resto da página fica com o
  "BLOCO 1" centrado sob o mapa;
- Letra de bloco como SUFIXO do código ("101 C", Villa Bianco) além do
  prefixo ("A 801"); unidades de TÉRREO recebem pavimento "TÉRREO" lido do
  cabeçalho da seção;
- Frações sem número (Coberturas e Gardens — ex.: "Cob 210,37m²" do MOMENT,
  gardens 1-5 do Vitta) vão para a aba "Outras células"; frações que
  duplicavam unidades já numeradas (V/varanda, Cob de célula numerada) não
  são mais repetidas.

Validação: campanha com 19 mapas reais (2.762 unidades) conferida por duas
verificações independentes — cor do pixel renderizado × status atribuído e
completude vetorial (nenhuma célula com número pode ficar de fora) — com
**0 divergências** e **0 unidades com status fora do padrão**.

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

1. Extraia o arquivo `Extrator-Disponibilidade-<versão>.zip` (ex.:
   `Extrator-Disponibilidade-1.14.zip`) em qualquer pasta.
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

## Atualização automática (sem intervenção)

O aplicativo se mantém atualizado sozinho:

- **Ao abrir e a cada 6 horas** ele consulta o repositório GitHub
  (`felipesantiago-coder/extrator-disponibilidade`) e compara o commit
  instalado (`versao.json`) com o mais recente da branch `main`.
- Havendo novidade, ele **baixa e instala a nova versão automaticamente**
  — programa, motor de extração, ícones e dependências Python — e mostra
  uma faixa com o botão **Reiniciar agora** para ativar.
- Se o repositório for **privado**, informe o token de leitura em
  **Configurações → Token do GitHub** (botão na janela principal). O token
  fica salvo somente no seu computador (`config.json`, com permissão
  restrita `0600`) e é usado apenas para leitura — nunca para escrever.
- Não quer atualização automática? Desmarque a opção em **Configurações**.
  A verificação manual continua disponível no botão **Verificar agora** ou
  pelo terminal:

```
python ~/.local/share/extrator-disponibilidade/atualizador.py --somente-verificar
python ~/.local/share/extrator-disponibilidade/atualizador.py            # atualiza
```

Sem internet, a verificação simplesmente é ignorada (o app funciona
normalmente) e será tentada de novo na próxima abertura.

---

## Desinstalação

```
bash desinstalar.sh        # dentro da pasta extraída do zip
```

Remove o programa, o ícone, o lançador e o comando de terminal.

---

## Problemas comuns

**A janela não abre (o mouse fica "carregando" e nada acontece)** — o
lançador agora registra tudo e se repara sozinho. Rode no terminal:

```
~/.local/share/extrator-disponibilidade/executar.sh
```

Ele escolhe automaticamente o Python que funciona (venv do app, Python do
sistema com as bibliotecas da venv, ou recria a venv — útil quando o Solus
atualiza o Python) e registra cada passo em `registro.log`. Se mesmo assim
a janela não abrir, o motivo técnico estará em `erro.log` (mesma pasta) —
monte os dois arquivos ao pedir ajuda.

Reinstalar por cima (`./instalar.sh` do zip novo) também repara: o
instalador detecta venv quebrada e recria o ambiente.

**"PyGObject (gi) não está disponível"** — instale com
`sudo eopkg install python3-gobject` (Solus) e rode `./instalar.sh` de novo.

**"GTK 3 não disponível para PyGObject"** — na versão 1.2 e anteriores,
em sistemas com GTK 3 **e** GTK 4 instalados ao mesmo tempo (Solus e GNOME
tuais), o aplicativo carregava o Gdk 4.0 por engano e o GTK 3 deixava de
inicializar — o `libgtk-3` podia até já estar instalado (o `eopkg`
respondia "nada para instalar"). Corrigido na 1.3: as versões do Gdk e do
Pango passaram a ser fixadas antes do import. Para sair da 1.2 sem
janela, rode na pasta do aplicativo:

```
python3 atualizador.py
```

O atualizador funciona pelo terminal, sem interface gráfica, e baixa a
versão nova direto do GitHub. Alternativa: extrair o zip mais recente
(1.14) por cima da pasta (ou substituir só o `extrator_gui.py` pelo do
repositório).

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
├── executar.sh                   lançador: diagnóstico + autorreparo do ambiente
├── extrator_gui.py               interface gráfica (GTK 3)
├── processamento.py              ponte interface ↔ motor
├── extrator_disponibilidade.py   motor de extração (mesmo do GitHub)
├── atualizador.py                atualização automática via GitHub
├── versao.json                   commit instalado
├── config.json                   preferências (token, auto) — criado pelo app
├── registro.log / erro.log       diagnóstico — criados pelo lançador/app
└── icone/extrator-disponibilidade-{256,512}.png
~/.local/share/applications/extrator-disponibilidade.desktop   lançador
~/.local/share/icons/hicolor/{256x256,512x512}/apps/…          ícone
~/.local/bin/extrator-disponibilidade                          comando
```

Motor de extração e código-fonte do projeto:
https://github.com/felipesantiago-coder/extrator-disponibilidade
