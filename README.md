# ordenacom

Leitura das folhas de redação do processo seletivo da PUC Goiás.

O programa percorre os PDFs de uma pasta, extrai a inscrição de cada candidato
(`CAN-123456-PUCGO`) e produz uma **segunda listagem** informando, por PDF, quem
escreveu a redação (`COM REDACAO`) e quem entregou a folha em branco ou faltou
(`EM BRANCO`).

Ao final, compara a lista lida com a planilha de inscritos de `ensalados/` (a
ordem oficial das folhas) e responde se a **quantidade** de inscrições e a
**ordem** dos PDFs conferem com a planilha, posição por posição.

As folhas são digitalizações: cada página é uma imagem, sem camada de texto. Por
isso a inscrição é lida com OCR (tesseract, via `pytesseract`) e a situação da
redação é medida diretamente nos pixels da folha (PyMuPDF + Pillow), descontando
o formulário impresso.

O mesmo resultado pode ser visto numa **janela gráfica** (`interface.py`), que
mostra a conferência na tela e, quando a ordem não confere, gera uma **cópia do
PDF com as páginas na ordem da planilha** — só a ordem muda: as páginas são
copiadas como estão, sem alterar o conteúdo nem a qualidade das folhas.

## Sumário

- [Requisitos](#requisitos)
- [Instalação](#instalação)
- [Como executar](#como-executar)
- [Interface gráfica](#interface-gráfica)
- [Saída](#saída)
- [Conferência com a planilha](#conferência-com-a-planilha)
- [Como o programa funciona](#como-o-programa-funciona)
- [Avisos no stderr](#avisos-no-stderr)
- [Ajuste fino dos limites](#ajuste-fino-dos-limites)
- [Uso como biblioteca](#uso-como-biblioteca)
- [Limitações conhecidas](#limitações-conhecidas)
- [Validação com as folhas atuais](#validação-com-as-folhas-atuais)
- [Estrutura do projeto](#estrutura-do-projeto)

## Requisitos

| Item | Versão usada nos testes | Observação |
| --- | --- | --- |
| Python | 3.15.2 | usa anotações modernas de tipo; precisa de 3.10 ou mais recente |
| tesseract | 5.5.4 (binário) | precisa do modelo de idioma `eng`; no Linux costuma ficar em `/usr/bin/tesseract`, no Windows em `C:\Program Files\Tesseract-OCR\tesseract.exe` |
| pymupdf | 1.28.2 | renderiza as páginas e abre os PDFs |
| pillow | 13.0.0 | processamento das imagens |
| pytesseract | 0.3.13 | chamada do tesseract |
| customtkinter | 6.0.0 | só para a interface gráfica (`interface.py`); usa o `tkinter` da biblioteca padrão |

O programa não usa NumPy nem qualquer biblioteca de visão computacional: a
análise das folhas é feita só com Pillow e `bytes`, para manter as dependências
no mínimo. A planilha da conferência é lida com `zipfile` + `xml.etree` da
biblioteca padrão, então `.xlsx`/`.xlsm` não acrescentam nenhuma dependência.
O `main.py` (linha de comando) roda sem `customtkinter` e sem `tkinter`; quem
usa só a janela gráfica precisa dos dois.

## Instalação

```bash
# 1. binário do tesseract (com o modelo "eng")
sudo dnf install tesseract        # Fedora
sudo apt install tesseract-ocr    # Debian/Ubuntu

# 1b. tkinter, necessário só para a interface gráfica
sudo dnf install python3-tkinter  # Fedora
sudo apt install python3-tk       # Debian/Ubuntu

# 2. ambiente virtual do projeto
cd ordenacom
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```

O `main.py` usa as bibliotecas do `.venv`; chamar `python3 main.py` com o Python
do sistema (sem as dependências) falha no `import pymupdf`. Use sempre
`.venv/bin/python main.py` ou ative o ambiente com `source .venv/bin/activate`.
No Windows o mesmo caminho é `.venv\Scripts\python.exe main.py` (ou
`.venv\Scripts\activate`).

### Windows

O instalador do tesseract ([UB-Mannheim](https://github.com/UB-Mannheim/tesseract))
**não** acrescenta a pasta ao `PATH`, então o `pytesseract` não acha o binário
sozinho. O programa procura o executável nesta ordem:

1. a variável de ambiente `TESSERACT_CMD` (funciona em qualquer sistema);
2. o `PATH` (`shutil.which`);
3. `%ProgramFiles%\Tesseract-OCR\tesseract.exe` e
   `%ProgramFiles(x86)%\Tesseract-OCR\tesseract.exe` (montados a partir das
   variáveis de ambiente da própria instalação);
4. caminhos fixos: `C:\Program Files\Tesseract-OCR\tesseract.exe`,
   `C:\Program Files (x86)\...`, `/usr/bin/tesseract`, `/usr/local/bin/tesseract`
   e `/opt/homebrew/bin/tesseract`.

Se o tesseract ficar em outro lugar, basta apontar a variável:

```powershell
$env:TESSERACT_CMD = "D:\OCR\tesseract.exe"
.venv\Scripts\python.exe main.py
```

Sem o binário, o CLI encerra com código `1` e a janela gráfica mostra um aviso
antes de começar a leitura.

## Como executar

```bash
# lê todos os PDFs da pasta "redacao" (padrão, ao lado do script)
.venv/bin/python main.py

# lê os PDFs de outra pasta
.venv/bin/python main.py /caminho/das/folhas

# além do relatório na tela, salva a lista de inscrições em .txt
.venv/bin/python main.py --saida lista.txt

# salva a situação de cada candidato em .csv
.venv/bin/python main.py --saida-situacao situacao.csv

# confere a ordem com a planilha da pasta "ensalados" e salva o resultado em .csv
.venv/bin/python main.py --saida-conferencia conferencia.csv

# usa outra planilha (por padrão, a da pasta "ensalados")
.venv/bin/python main.py --planilha /caminho/planilha.xlsx

# grava as planilhas de resultado (Excel, uma por PDF) em outra pasta
.venv/bin/python main.py --resultado /caminho/dos/resultados

# janela gráfica: conferência na tela e geração do PDF reordenado
.venv/bin/python interface.py
```

Opções disponíveis (`main.py --help`):

| Opção | Descrição |
| --- | --- |
| `pasta` (posicional) | pasta com os PDFs (ou um arquivo PDF); padrão: `redacao/` ao lado do script |
| `--planilha ARQUIVO` | planilha `.xlsx`/`.xlsm` com a ordem correta; padrão: a planilha de `ensalados/` |
| `--saida ARQUIVO` | grava a lista de inscrições, na ordem de aparição, um código por linha |
| `--saida-situacao ARQUIVO` | grava um CSV com `arquivo,inscricao,pagina,situacao` (uma linha por candidato) |
| `--saida-conferencia ARQUIVO` | grava um CSV com a conferência, posição por posição (planilha, PDF, ordem, redação) |
| `--resultado PASTA` | pasta das planilhas de resultado em Excel, uma por PDF; padrão: `resultado/` ao lado do script |

Os arquivos de saída têm as pastas intermediárias criadas automaticamente.
As planilhas de resultado são gravadas sempre, mesmo sem `--resultado` (veja
[Planilhas de resultado](#planilhas-de-resultado-excel)).

### Interface gráfica

```bash
.venv/bin/python interface.py
```

A janela abre com o campo dos PDFs vazio e com a planilha de `ensalados/` já
preenchida quando há só uma. A análise usa **apenas os arquivos escolhidos**: a
pasta de entrada não é varrida, e só os PDFs listados geram resultado.

- **PDF** abre o seletor e aceita **um ou mais PDFs** de uma vez (Ctrl+clique ou
  Shift+clique); os arquivos escolhidos aparecem no campo separados por `;` — só
  eles são lidos. Também dá para digitar ou colar os caminhos, um por linha ou
  separados por `;`. Uma pasta no campo é recusada com aviso: quem não estiver
  listado fica fora da análise (para processar uma pasta inteira, use o CLI).
- **Arquivo** escolhe a planilha de inscritos `.xlsx`/`.xlsm`; com o campo vazio
  a análise roda sem conferência de quantidade e ordem.
- **Analisar PDFs** roda a mesma conferência do CLI em segundo plano — a janela
  continua respondendo, com barra de progresso e o andamento no rodapé. O
  resultado aparece em quatro cartões (planilha, PDF, quantidade e ordem), na
  tabela posição a posição e nas abas *Redações em branco* e *Avisos*; as
  posições fora de ordem e as folhas em branco ficam destacadas.
- A análise grava, para **cada PDF analisado**, uma planilha de resultado em Excel
  na pasta `resultado/` (o mesmo arquivo gerado pelo CLI, descrito em
  [Planilhas de resultado](#planilhas-de-resultado-excel)); o rodapé mostra
  quantas foram geradas e **Abrir resultados** abre a pasta no gerenciador de
  arquivos. Os PDFs que não foram escolhidos não são lidos nem geram arquivo.
- Na janela a planilha escolhida vale para os PDFs escolhidos (não há
  emparelhamento por nome, como no CLI); com mais de uma planilha no campo, vale a
  regra da seção [Como os arquivos são emparelhados](#como-os-arquivos-são-emparelhados).
- Com mais de um PDF na entrada, o seletor **PDF a reordenar** troca o arquivo
  exibido no resultado e na tabela.
- **Gerar PDF reordenado** grava uma cópia do PDF com as páginas na ordem da
  planilha, com o sufixo ` - reordenado` no nome. A pasta de destino é escolhida
  no momento de gerar (o campo ao lado aceita um caminho digitado) e um arquivo
  existente só é substituído depois de confirmado. Só a ordem muda: cada página
  é copiada com `insert_pdf`, sem rasterizar nem recomprimir imagens, e os
  metadados do arquivo original são mantidos. Antes de terminar, o programa
  compara o desenho de cada página gerada com o da página original; se alguma
  não bater, o arquivo gerado é apagado e o erro é mostrado.
- Folhas sem inscrição reconhecida ou com inscrição fora da planilha não são
  descartadas: vão para o fim do PDF reordenado, na ordem original, e aparecem
  no diálogo final.
- Sem planilha a análise continua: a tabela passa a listar as folhas na ordem do
  PDF e a conferência de quantidade/ordem fica marcada como não feita. O botão
  de reordenar só fica habilitado depois de uma análise com planilha e fica
  desabilitado quando o PDF já está na ordem correta — nesse caso nada é gerado.
  Depois de gerar, **Abrir pasta** abre o destino no gerenciador de arquivos.
- O menu no canto superior direito alterna entre o tema do sistema, claro e
  escuro.

### Códigos de saída

| Código | Significado |
| --- | --- |
| `0` | lote processado (mesmo que algum PDF tenha falhado, o erro é reportado e o lote continua) |
| `1` | tesseract não encontrado, pasta inexistente ou nenhum PDF na pasta |

## Saída

Tudo vai para a saída padrão (stdout); os avisos vão para o stderr. Formato
atual, com o PDF e a planilha que estão no repositório:

```text

COLEGIO TANCREDO NEVES - SALA 101 - SOCIAL.pdf

CAN-459084-PUCGO
CAN-459079-PUCGO
CAN-458787-PUCGO
...

Total: 15 inscricao(oes) em 1 arquivo(s).

Situacao das redacoes:

COLEGIO TANCREDO NEVES - SALA 101 - SOCIAL.pdf
COM REDACAO: 11 candidato(s)
EM BRANCO: 4 candidato(s)
  CAN-459129-PUCGO (pagina 4)
  CAN-465594-PUCGO (pagina 8)
  CAN-458711-PUCGO (pagina 10)
  CAN-464764-PUCGO (pagina 11)

Resumo: 11 candidato(s) com redacao, 4 em branco.

Conferencia com a planilha:

COLEGIO TANCREDO NEVES - SALA 101 - SOCIAL.pdf  x  SALA 101 - SOCIAL.xlsx
   #  PLANILHA          PDF               REDACAO
   1  CAN-459084-PUCGO  CAN-459084-PUCGO  COM REDACAO
   2  CAN-459079-PUCGO  CAN-459079-PUCGO  COM REDACAO
   3  CAN-458787-PUCGO  CAN-458787-PUCGO  COM REDACAO
   4  CAN-459129-PUCGO  CAN-459129-PUCGO  EM BRANCO
...
  15  CAN-459124-PUCGO  CAN-459124-PUCGO  COM REDACAO

Quantidade: 15 na planilha, 15 no PDF - OK
Ordem: igual a da planilha - OK
EM BRANCO: 4 candidato(s) - CAN-459129-PUCGO, CAN-465594-PUCGO, CAN-458711-PUCGO, CAN-464764-PUCGO

Conferencia: 1 arquivo(s) conferido(s), 1 com quantidade e ordem corretas, 0 com divergencia(s).
```

A primeira listagem é a de inscrições, na ordem em que aparecem (páginas do PDF
em ordem crescente e, dentro da página, de cima para baixo), sem repetições.
A segunda traz, por PDF, os totais e a inscrição + página de cada folha em
branco, que é a informação que normalmente exige conferência manual. A terceira
(lista de conferência) está descrita em [Conferência com a
planilha](#conferência-com-a-planilha).

O `--saida-situacao` gera a segunda listagem em formato de planilha:

```csv
arquivo,inscricao,pagina,situacao
COLEGIO TANCREDO NEVES - SALA 101 - SOCIAL.pdf,CAN-459084-PUCGO,1,COM REDACAO
COLEGIO TANCREDO NEVES - SALA 101 - SOCIAL.pdf,CAN-459129-PUCGO,4,EM BRANCO
```

E o `--saida-conferencia` gera a conferência com uma linha por posição:

```csv
arquivo,planilha,posicao,inscricao_planilha,inscricao_pdf,ordem,redacao
COLEGIO TANCREDO NEVES - SALA 101 - SOCIAL.pdf,SALA 101 - SOCIAL.xlsx,1,CAN-459084-PUCGO,CAN-459084-PUCGO,OK,COM REDACAO
COLEGIO TANCREDO NEVES - SALA 101 - SOCIAL.pdf,SALA 101 - SOCIAL.xlsx,4,CAN-459129-PUCGO,CAN-459129-PUCGO,OK,EM BRANCO
```

### Planilhas de resultado (Excel)

Além dos arquivos acima, **cada PDF lido** gera um `.xlsx` na pasta `resultado/`
(ou na pasta indicada com `--resultado`), com o mesmo nome do PDF de entrada; um
resultado anterior de mesmo nome é substituído. O arquivo tem três abas:

| Aba | Conteúdo |
| --- | --- |
| `Resumo` | arquivo, planilha usada, inscrições no PDF e na planilha, veredito de **quantidade** e **ordem** e os totais de `COM REDACAO` / `EM BRANCO` |
| `Conferência` | uma linha por posição: nº, inscrição na planilha, inscrição no PDF, página, situação da redação e veredito da ordem (`OK`, `FORA DE ORDEM`, `FALTANDO NO PDF`, `SOBRANDO NO PDF`) |
| `Redações em branco` | nº, inscrição e página de cada folha em branco |

Sem planilha de inscritos a segunda aba passa a se chamar `Folhas` e lista as
páginas do PDF na ordem do arquivo; no `Resumo`, quantidade e ordem aparecem
como `nao conferido`.

O arquivo é escrito com `zipfile` + `xml.sax.saxutils` da biblioteca padrão (o
mesmo caminho usado para *ler* a planilha), sem `openpyxl` nem `pandas`: o
cabeçalho fica em negrito, a primeira linha é congelada e as colunas já saem com
largura definida. Os nomes das abas seguem as regras do Excel (até 31
caracteres, sem os caracteres `[ ] : * ? / \`) e nomes repetidos são
desempatados com ` (2)`, ` (3)`…

## Conferência com a planilha

A pasta `ensalados/` guarda a planilha de inscritos da turma: é ela que define a
**ordem correta** das folhas. O programa lê os PDFs e a planilha de forma
independente e compara as duas listas posição por posição (1ª linha da planilha
com a 1ª página, e assim por diante).

### De onde vem a inscrição na planilha

- A coluna é encontrada pelo **cabeçalho** `Número de Inscrição` (comparado sem
  acentos e sem espaços, em qualquer aba do arquivo). Na planilha exportada pelo
  sistema de inscrição essa coluna é a **E**; as abas com os dados ficam ocultas
  e não têm nome fixo, por isso o cabeçalho é localizado pelo conteúdo.
- Sem esse cabeçalho, a coluna **E** da aba com mais conteúdo é usada (com aviso
  no stderr).
- O valor pode vir completo (`CAN-459084-PUCGO`) ou só com o número (`459084`);
  o programa normaliza para o formato `CAN-XXXXXX-PUCGO` antes de comparar.
- Somente `.xlsx`/`.xlsm` são aceitos (o `.xls` antigo, binário, não é lido).

### Como os arquivos são emparelhados

O uso normal é **um PDF e uma planilha por lote**, sempre relacionados — nesse
caso o par é direto. Se houver mais de um arquivo em qualquer lado, o nome da
planilha precisa estar contido no nome do PDF (por exemplo `SALA 101 -
SOCIAL.xlsx` com `COLEGIO ... - SALA 101 - SOCIAL.pdf`); PDF sem planilha
correspondente é processado normalmente, mas sem conferência de ordem.

Na janela (`interface.py`) a regra é mais direta: **a planilha escolhida vale
para os PDFs escolhidos**, sem comparar nomes. O emparelhamento por nome só entra
em ação quando o campo das planilhas lista mais de uma.

### Como ler o relatório

```text
COLEGIO TANCREDO NEVES - SALA 101 - SOCIAL.pdf  x  SALA 101 - SOCIAL.xlsx
   #  PLANILHA          PDF               REDACAO
   1  CAN-459079-PUCGO  CAN-459084-PUCGO  COM REDACAO  [FORA DE ORDEM]
   2  CAN-459084-PUCGO  CAN-459079-PUCGO  COM REDACAO  [FORA DE ORDEM]
...
  15  -                 CAN-459124-PUCGO  COM REDACAO  [SOBRANDO NO PDF]

Quantidade: 14 na planilha, 15 no PDF - DIVERGENTE
  sobrando no PDF: CAN-459124-PUCGO
Ordem: divergente nas posicoes 1, 2 - DIVERGENTE
  posicao 1: planilha CAN-459079-PUCGO, PDF CAN-459084-PUCGO
  posicao 2: planilha CAN-459084-PUCGO, PDF CAN-459079-PUCGO
```

- **As duas colunas de inscrição** são a lista da planilha (ordem correta) e a
  lista lida do PDF, na mesma posição. `-` significa que aquele lado não tem
  inscrição naquela posição.
- **`REDACAO`** repete, candidato por candidato, o resultado da Etapa 2
  (`COM REDACAO` / `EM BRANCO`).
- **`[FORA DE ORDEM]`** marca a posição em que os dois arquivos discordam;
  `[FALTANDO NO PDF]` e `[SOBRANDO NO PDF]` marcam as posições que só existem de
  um lado.
- **`Quantidade`** compara o número de inscrições dos dois arquivos (precisa ser
  igual) e lista quem está faltando/sobrando.
- **`Ordem`** diz se a sequência é idêntica à da planilha; quando não é, lista as
  posições divergentes com os dois valores. Se só a quantidade diferir, avisa
  que as posições comuns estão na ordem da planilha.
- **`EM BRANCO`** repete os candidatos sem redação, para a folha de conferência
  ficar completa em um só bloco.
- A última linha resume o lote: quantos arquivos foram conferidos e quantos
  ficaram com quantidade e ordem corretas.

A conferência nunca descarta nem reordena a lista de inscrições lida do PDF: ela
só compara. Se a planilha estiver ausente, ilegível ou sem inscrições, o
relatório das etapas 1 e 2 continua sendo produzido normalmente e o programa
avisa no stderr que a conferência foi ignorada.

## Como o programa funciona

O processamento tem três etapas independentes. A segunda nunca altera o
resultado da primeira (a lista de inscrições continua sendo exatamente a mesma
de antes de existir a análise de redação) e a terceira apenas compara o que as
duas produziram com a planilha, sem alterar nenhuma delas.

### Etapa 1 — Identificação da inscrição (OCR)

1. A inscrição fica no cabeçalho, logo abaixo do logotipo (formato
   `CAN-123456-PUCGO`). O programa renderiza **apenas os 30% superiores** da
   página (`FRACAO_CABECALHO = 0.30`) em tons de cinza: renderiza menos, o OCR
   fica mais rápido e o texto manuscrito do corpo não atrapalha.
2. O zoom é calculado a partir da resolução da imagem embutida no PDF
   (`_zoom_da_pagina`), limitado a `ZOOM_MINIMO = 2.5` e `ZOOM_MAXIMO = 4.0`,
   para não perder detalhe dos caracteres.
3. Cada recorte é lido em até quatro combinações: imagem original e imagem
   binarizada (mediana 3×3 + Otsu + dobra de resolução), com `--psm 4` e
   `--psm 6` do tesseract.
4. O texto do OCR é **compactado** (só `A-Z` e `0-9`, sem espaços, hífens ou
   acentos) e o padrão é procurado nesse texto compactado, então hífens que o
   OCR insere ou omite não quebram a leitura. As confusões típicas de imprensa
   são corrigidas por uma tabela explícita (`O`/`Q`→`0`, `I`/`L`/`|`→`1`,
   `Z`→`2`, `A`→`4`, `S`→`5`, `G`→`6`, `T`→`7`, `B`→`8`).
5. Cada leitura recebe a confiança do tesseract e uma marca de "duvidosa"
   (quando alguma letra precisou ser convertida em dígito). O primeiro passe
   totalmente confiável encerra a busca; se todos forem duvidosos, os passes
   votam entre si (`_consolidar`): vence a lista de inscrições mais votada e, no
   empate, a de maior confiança — uma página nunca devolve duas versões da mesma
   inscrição.
6. Se nada for encontrado no cabeçalho, a página inteira é tentada (e o
   operador é avisado, porque nesse caso a inscrição está fora do lugar
   esperado).
7. Inscrições repetidas em folhas consecutivas (folha extra) contam uma única
   vez, mantendo a primeira ocorrência (`_inscricoes_unicas`).

### Etapa 2 — Situação da redação (tinta na folha)

A folha é um formulário impresso: cabeçalho, caixas de "PROPOSTA", a linha do
título e 30 linhas pautadas numeradas. O que interessa é a tinta **do
candidato**, então o formulário precisa ser descontado.

1. A página é renderizada inteira em tons de cinza com `ZOOM_ANALISE = 2.0`
   (zoom fixo: os recortes abaixo são frações da página e a medida final é uma
   proporção de pixels, portanto não depende da resolução).
2. Autocontraste normaliza a luminosidade da digitalização e o método de Otsu
   (`_limiar_otsu`) separa tinta (preto) de papel (branco).
3. Duas regiões são medidas, por fração da página:

   | Região | Vertical | Horizontal |
   | --- | --- | --- |
   | Título | `0.312`–`0.338` | `0.30`–`0.95` (depois do rótulo "TÍTULO DA REDAÇÃO") |
   | Corpo | `0.345`–`0.945` | `0.13`–`0.95` |

4. Dentro de cada região, as **linhas pautadas são detectadas e descartadas**
   (`_densidade_tinta`): uma sequência horizontal de pixels de tinta maior que
   `max(20 px, 15% da largura)` só acontece nas linhas impressas do formulário,
   porque letra manuscrita forma sequências curtas. As linhas da pauta e as
   vizinhas (espessura da linha e ruído do scanner) saem da conta, restando
   apenas a escrita do candidato.
5. A folha é `COM REDACAO` quando a densidade de tinta de qualquer uma das
   regiões passa de `LIMIAR_TINTA = 0.01` (1% dos pixels). Como sobra a
   transparência do verso nas folhas em branco, o valor nunca é zero: nas folhas
   em branco a medida fica em torno de 0,25% e nas escritas passa de 5%.
6. As leituras por página são cruzadas com as inscrições lidas
   (`classificar_redacoes`): o candidato é `COM REDACAO` se **pelo menos uma**
   das folhas em que ele aparece estiver preenchida — uma folha extra em branco
   não apaga a redação. Folha com tinta mas sem inscrição identificada gera
   aviso, porque o candidato pode ficar de fora da lista.

### Etapa 3 — Conferência com a planilha

1. A planilha é aberta como um pacote OOXML (`zipfile`); as abas e o caminho de
   cada parte vêm do `xl/workbook.xml` e dos relacionamentos dele, então abas
   ocultas e nomes de partes fora do padrão (`sheet2.xml`) não atrapalham.
2. As células são lidas nos três formatos do Excel: texto embutido
   (`t="inlineStr"`, usado pelo exportador do sistema de inscrição), texto
   compartilhado (`sharedStrings.xml`) e número.
3. A coluna da inscrição é identificada pelo cabeçalho compactado
   `NUMERODEINSCRICAO` (`Número de Inscrição`, sem acento nem espaço); os valores
   são normalizados para `CAN-XXXXXX-PUCGO` e a lista sai na ordem das linhas,
   que é a ordem correta das folhas.
4. A comparação é posição a posição (`Conferencia.posicoes`) e gera dois
   vereditos independentes: `quantidade_ok` (mesma quantidade nos dois arquivos)
   e `ordem_ok` (nenhuma posição com inscrição diferente). `faltando` e
   `sobrando` listam quem aparece só na planilha e só no PDF.
5. O relatório junta as duas listas e a situação da redação de cada candidato
   (Etapa 2); o CSV de `--saida-conferencia` repete o mesmo conteúdo, com uma
   linha por posição.

## Avisos no stderr

Os avisos não interrompem o lote: o programa continua e imprime `aviso: ...` no
stderr para que o operador confira a folha indicada.

| Aviso | Significado | O que fazer |
| --- | --- | --- |
| `CAN-... lida com confianca 62%` | OCR leu a inscrição com confiança abaixo de `CONFIANCA_MINIMA = 70` | conferir a inscrição na folha |
| `leituras diferentes (...)` | os passes de OCR discordaram entre si | conferir qual inscrição está na folha |
| `inscricao localizada fora do cabecalho` | a inscrição não está nos 30% superiores | conferir a folha (página fora do padrão) |
| `pouca tinta na folha (x%)` | densidade perto de `LIMIAR_TINTA` (entre 0,5% e 2%) | conferir se a redação está em branco ou se é uma redação muito curta |
| `redacao sem inscricao identificada` | a folha tem texto, mas nenhuma inscrição foi lida | conferir a folha; o candidato pode estar fora da lista |
| `planilha ilegivel (...)` | o arquivo não abriu como `.xlsx`/`.xlsm` | conferir se é a planilha certa (o `.xls` antigo não é aceito) |
| `N linha(s) sem inscricao reconhecida` | células da coluna não estão no formato `CAN-...` nem em 6 dígitos | conferir essas linhas na planilha |
| `coluna "Numero de Inscricao" nao encontrada` | o cabeçalho foi renomeado ou removido | conferir a planilha; a coluna E é usada como alternativa |
| `nenhuma inscricao na coluna ...` | a planilha não tem inscrições na coluna esperada | conferir se é a planilha certa |
| `pasta das planilhas nao encontrada` / `nenhuma planilha .xlsx/.xlsm em ...` | não há planilha na pasta `ensalados/` | as etapas 1 e 2 seguem normalmente, sem conferência de ordem |
| `nenhuma planilha corresponde ao nome deste arquivo` | lote com vários arquivos e nomes que não se correspondem | renomear os arquivos ou indicar a planilha com `--planilha` |
| `erro: nao foi possivel ler ...` | PDF corrompido ou protegido | o arquivo é pulado, o restante do lote continua |

## Ajuste fino dos limites

As constantes ficam no topo do `main.py`, cada uma com o comentário do critério
usado:

| Constante | Valor | Quando mexer |
| --- | --- | --- |
| `FRACAO_CABECALHO` | `0.30` | se a inscrição estiver mais baixa (ou mais alta) na folha |
| `ZOOM_MINIMO` / `ZOOM_MAXIMO` | `2.5` / `4.0` | digitalizações com resolução muito diferente da atual (200 dpi) |
| `CONFIANCA_MINIMA` | `70.0` | se aparecerem muitos avisos de baixa confiança em leituras corretas |
| `FRACAO_TITULO`, `COLUNA_TITULO`, `FRACAO_CORPO`, `COLUNA_CORPO` | ver código | se o layout da folha mudar (outro modelo de prova/cabeçalho) |
| `FRACAO_CORRIDA_PAUTA`, `CORRIDA_MINIMA_PIXELS` | `0.15`, `20` | se as pautas deixarem de ser detectadas (ou se trechos de escrita forem confundidos com pauta) |
| `LIMIAR_TINTA` | `0.01` | se folhas em branco passarem a ser marcadas como escritas (ou o contrário) |
| `MARGEM_TINTA_DUVIDOSA` | `2.0` | largura da faixa de valores que gera aviso de "pouca tinta" |
| `CABECALHO_INSCRICAO` / `COLUNA_PADRAO_PLANILHA` | `NUMERODEINSCRICAO` / `E` | se a planilha mudar o nome do cabeçalho ou a coluna da inscrição |

Para conferir a separação entre folhas em branco e escritas antes de mudar o
limiar, dá para imprimir a densidade medida de cada página:

```bash
.venv/bin/python - <<'EOF'
from pathlib import Path
import main

for pdf in sorted(Path("redacao").glob("*.pdf")):
    print("==", pdf.name)
    for s in main.analisar_folhas(pdf, avisar=False):
        marca = "COM" if s.com_redacao else "---"
        print(f"  pag {s.pagina:2d} titulo={s.titulo*100:6.2f}% corpo={s.corpo*100:6.2f}% [{marca}]")
EOF
```

## Uso como biblioteca

O `main.py` é um módulo comum, sem efeito colateral no import (`main()` só roda
em `if __name__ == "__main__"`):

```python
import main

# um dos PDFs de exemplo do projeto
pdf = "redacao/COLEGIO TANCREDO NEVES - SALA 101 - SOCIAL.pdf"
planilha = "ensalados/SALA 101 - SOCIAL.xlsx"

# lista de inscrições de um PDF (mesma saída da primeira listagem)
inscricoes = main.extrair_inscricoes(pdf)

# leituras detalhadas (inscrição, página, confiança, se é duvidosa)
leituras = main.extrair_leituras(pdf)

# densidade de tinta por página (título e corpo)
for situacao in main.analisar_folhas(pdf):
    print(situacao.pagina, situacao.titulo, situacao.corpo, situacao.com_redacao)

# tudo de uma vez: inscrições + situação de cada candidato
documento = main.analisar_documento(pdf)
print(documento.inscricoes)
print([r.inscricao for r in documento.em_branco])

# ordem oficial das inscrições, na ordem das linhas da planilha
ordem = main.ler_inscricoes_planilha(planilha)

# conferência de quantidade e ordem (lê o PDF e a planilha)
conferencia = main.conferir_documento(pdf, planilha)
print(conferencia.quantidade_ok, conferencia.ordem_ok, conferencia.ok)
print(conferencia.fora_de_ordem, conferencia.faltando, conferencia.sobrando)

# posição a posição: (posicao, inscricao da planilha, inscricao do PDF)
for posicao, esperada, lida in conferencia.posicoes:
    print(posicao, esperada, lida, conferencia.documento.redacao_de(esperada))

# PDFs de uma pasta (ou de um arquivo só), na ordem do nome
caminhos = main.localizar_pdfs("redacao")

# ordem das páginas que põe as inscrições na sequência da planilha; as leituras
# já feitas evitam repetir o OCR
paginas, sem_inscricao, fora_da_planilha = main.ordem_das_paginas(
    pdf, ordem, documento.leituras
)

# cópia do PDF com as páginas nessa ordem (o original não é tocado); a cópia é
# conferida página a página antes da função retornar
reordenacao = main.gerar_pdf_reordenado(
    pdf, "saida/folhas na ordem.pdf", ordem, documento.leituras
)
print(reordenacao.movidas, reordenacao.ja_estava_em_ordem)

# planilha de resultado em Excel (aba Resumo, conferência e redações em branco);
# sem o terceiro argumento a conferência é omitida e a aba vira "Folhas"
destino = main.salvar_resultado(pdf, documento, conferencia)
print(destino)  # resultado/<nome do PDF>.xlsx
```

As funções que emitem avisos (`extrair_inscricoes`, `analisar_folhas`,
`analisar_documento`, `ler_inscricoes_planilha` e `conferir_documento`) aceitam
`avisar=False` para suprimir a saída no stderr, o que é útil em scripts e testes.

## Limitações conhecidas

- O layout é assumido como o da folha de redação da PUC Goiás (cabeçalho com a
  inscrição nos 30% superiores, linha de título e 30 linhas pautadas). Folhas de
  outro modelo exigem recalibrar os recortes da Etapa 2.
- A situação é medida por página: se o candidato escrever nas margens, fora das
  regiões medidas, a folha pode ser classificada como `EM BRANCO`. A faixa
  `MARGEM_TINTA_DUVIDOSA` existe justamente para avisar nesses casos.
- As caixas de "PROPOSTA" assinaladas ficam fora dos recortes, então não contam
  como redação escrita.
- Marcas fortes do outro lado da folha (transparência) entram na conta como
  tinta, mas nos lotes atuais elas ficam bem abaixo do limiar (~0,25%).
- Um PDF é aberto duas vezes (uma para o OCR, outra para a análise de tinta);
  é simples e o custo é baixo (ver abaixo).
- A conferência compara **apenas a sequência de inscrições** (quantidade e
  ordem); os outros dados da planilha (nome, CPF, sala, oferta) não são usados.
- A planilha precisa ter a inscrição em uma coluna com o cabeçalho `Número de
  Inscrição` (ou na coluna E). Arquivos `.xls` antigos não são lidos.
- A lista do PDF é deduplicada (folha extra do mesmo candidato conta uma vez),
  então a conferência compara uma inscrição por candidato dos dois lados.
- Na cópia reordenada, as folhas extras de um mesmo candidato ficam juntas, na
  ordem original, e as páginas sem inscrição reconhecida (ou com inscrição fora
  da planilha) vão para o fim do arquivo, sem serem descartadas. A conferência
  da cópia compara as páginas renderizadas a 40 dpi: pega troca, perda ou dano de
  página, mas não diferenças abaixo dessa resolução.

## Validação com as folhas atuais

Medição feita com o par `redacao/COLEGIO TANCREDO NEVES - SALA 101 - SOCIAL.pdf`
(15 páginas) + `ensalados/SALA 101 - SOCIAL.xlsx` (15 linhas):

| Item | Resultado |
| --- | --- |
| Páginas / candidatos | 15 / 15 |
| `COM REDACAO` | 11 |
| `EM BRANCO` | 4 (páginas 4, 8, 10 e 11) |
| Quantidade (planilha x PDF) | 15 x 15 — OK |
| Ordem (planilha x PDF) | igual à da planilha — OK |
| CSV de conferência | 15 linhas, todas com `ordem = OK` |

- Faixa medida: folhas em branco entre **0,23%** e **0,27%** de tinta; folhas
  escritas entre **5,1%** e **13,0%**. O limiar de 1% fica no meio da faixa.
- Nenhum aviso foi disparado nesse arquivo.
- A listagem de inscrições é idêntica à gerada antes da Etapa 3 existir
  (comparação por `diff`), ou seja, a conferência não interfere nas etapas 1 e 2.
- Numa execução anterior, com os dois PDFs da turma (27 páginas), a faixa medida
  foi de 0,23%–0,29% (em branco) e 5,1%–14,0% (escritas), com o mesmo limiar.
- Tempo de execução: cerca de 5,4 s (CPU, sem GPU) para as 15 páginas, incluindo
  OCR, a renderização adicional da análise e a leitura da planilha.

## Estrutura do projeto

```text
ordenacom/
├── main.py            # OCR, análise das folhas, conferência, reordenação e CLI
├── interface.py       # interface gráfica (CustomTkinter) sobre o main.py
├── requirements.txt   # pymupdf, pillow, pytesseract, customtkinter (e packaging)
├── README.md
├── .gitignore         # ignora .venv/, os PDFs/planilhas das turmas, resultado/ e artefatos do Python
├── .venv/             # ambiente virtual (não versionado)
├── redacao/           # PDFs de entrada (padrão; conteúdo não versionado)
├── ensalados/         # planilhas de inscritos, entrada da conferência (não versionado)
└── resultado/         # criada na inicialização; uma planilha por PDF analisado
```

Os PDFs e as planilhas das turmas ficam fora do controle de versão (`.gitignore`
cobre `redacao/*`, `ensalados/*` e `resultado/*`), então dados pessoais dos
candidatos não entram no repositório. Qualquer pasta pode ser usada como entrada
passando o caminho como argumento posicional; a pasta das planilhas é
`ensalados/` por padrão e pode ser trocada com `--planilha`; a pasta dos
resultados é `resultado/` por padrão e pode ser trocada com `--resultado`.

Na inicialização, tanto o `main.py` quanto a janela (`interface.py`) conferem as
três pastas de trabalho — `redacao/`, `ensalados/` e `resultado/` — e **criam as
que faltarem**, ao lado do script. Numa instalação nova basta colocar os PDFs e a
planilha dentro delas (ou apontar outros caminhos no CLI/na janela). Se alguma
pasta não puder ser criada (por exemplo, sem permissão de escrita), sai um aviso
no stderr e o programa continua.
