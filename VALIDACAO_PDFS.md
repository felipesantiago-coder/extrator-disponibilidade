# Validação da leitura de tabelas de preços

Foram examinados 17 PDFs da pasta de preços compartilhada. A leitura por
cabeçalho produziu 1.243 registros em 15 documentos. São registros somados
por arquivo, inclusive nas duas versões do Vitta. A contagem e amostras
foram conferidas por documento. Os 33 registros do Moment coincidem, em
unidade, preço e página, com a leitura manual por coordenadas.

| Documento | Registros retornados |
| --- | ---: |
| Identidade | 91 |
| Lét Parque | 10 |
| Moment Noroeste | 33 |
| Portal do Parque II | 102 |
| Ennius Muniz | Revisão por CSV |
| Demartini | 39 |
| Illuminato | 28 |
| Istambul | 73 |
| Solar Brasilis | 133 |
| Union 511 | 23 |
| Via Trianon | 7 |
| Venice Park Sul, blocos B e E | Revisão por CSV |
| Le Quartier Boulevard | 19 |
| Venice Park Sul, bloco C1 | 47 |
| Vento Serrano | 71 |
| Vitta, edição completa | 317 |
| Vitta, tabela 2 | 250 |

No Ennius, o rodapé é selecionável, mas a grade e os valores da tabela são
desenhados. No Venice B/E, as páginas não expõem texto selecionável.
A leitura automática encaminha esses casos à transcrição revisada por CSV.
No Le Quartier, as quatro páginas sinalizadas são páginas de notas ou um
quadro sem linhas de imóveis, conforme comparação visual.

Testes adicionais cobriram cabeçalhos deslocados entre páginas, uma
continuação sem cabeçalho, duas colunas possíveis de preço, o fluxo completo
dos três arquivos, ordenação das Gardens e preservação de preço antigo até
confirmação explícita de sua limpeza. O programa não usa IA nem OCR.
