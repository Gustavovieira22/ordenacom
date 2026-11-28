# ordenacom

Leitura das folhas de redação do processo seletivo da PUC Goiás.

O programa percorre os PDFs de uma pasta, extrai a inscrição de cada candidato
(`CAN-123456-PUCGO`) e produz uma **segunda listagem** informando, por PDF, quem
escreveu a redação (`COM REDACAO`) e quem entregou a folha em branco ou faltou
(`EM BRANCO`).

As folhas são digitalizações: cada página é uma imagem, sem camada de texto. Por
isso a inscrição é lida com OCR (tesseract, via `pytesseract`) e a situação da
redação é medida diretamente nos pixels da folha (PyMuPDF + Pillow), descontando
o formulário impresso.

## Sumário

- [Requisitos](#requisitos)
- [Instalação](#instalação)
- [Como executar](#como-executar)
- [Saída](#saída)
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
| tesseract | 5.5.4 (binário, `/usr/bin/tesseract`) | precisa do modelo de idioma `eng` |
| pymupdf | 1.28.2 | renderiza as páginas e abre os PDFs |
| pillow | 13.0.0 | processamento das imagens |
| pytesseract | 0.3.13 | chamada do tesseract |

O programa não usa NumPy nem qualquer biblioteca de visão computacional: a
análise das folhas é feita só com Pillow e `bytes`, para manter as dependências
no mínimo.

## Instalação

```bash
# 1. binário do tesseract (com o modelo "eng")
sudo dnf install tesseract        # Fedora
sudo apt install tesseract-ocr    # Debian/Ubuntu

# 2. ambiente virtual do projeto
cd ordenacom
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```

O `main.py` usa as bibliotecas do `.venv`; chamar `python3 main.py` com o Python
do sistema (sem as dependências) falha no `import pymupdf`. Use sempre
`.venv/bin/python main.py` ou ative o ambiente com `source .venv/bin/activate`.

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
```

Opções disponíveis (`main.py --help`):

| Opção | Descrição |
| --- | --- |
| `pasta` (posicional) | pasta com os PDFs; padrão: `redacao/` ao lado do script |
| `--saida ARQUIVO` | grava a lista de inscrições, na ordem de aparição, um código por linha |
| `--saida-situacao ARQUIVO` | grava um CSV com `arquivo,inscricao,pagina,situacao` (uma linha por candidato) |

Os arquivos de saída têm as pastas intermediárias criadas automaticamente.

### Códigos de saída

| Código | Significado |
| --- | --- |
| `0` | lote processado (mesmo que algum PDF tenha falhado, o erro é reportado e o lote continua) |
| `1` | tesseract não encontrado, pasta inexistente ou nenhum PDF na pasta |

## Saída

Tudo vai para a saída padrão (stdout); os avisos vão para o stderr. Formato
atual, com dois PDFs de exemplo:

```text

COLEGIO TANCREDO NEVES - SALA 101 - GERAL.pdf

CAN-459346-PUCGO
CAN-459163-PUCGO
CAN-459292-PUCGO
...

COLEGIO TANCREDO NEVES - SALA 101 - SOCIAL.pdf

CAN-459084-PUCGO
...

Total: 27 inscricao(oes) em 2 arquivo(s).

Situacao das redacoes:

COLEGIO TANCREDO NEVES - SALA 101 - GERAL.pdf
COM REDACAO: 5 candidato(s)
EM BRANCO: 7 candidato(s)
  CAN-459346-PUCGO (pagina 1)
  CAN-459292-PUCGO (pagina 3)
  ...

COLEGIO TANCREDO NEVES - SALA 101 - SOCIAL.pdf
COM REDACAO: 11 candidato(s)
EM BRANCO: 4 candidato(s)
  CAN-459129-PUCGO (pagina 4)
  ...

Resumo: 16 candidato(s) com redacao, 11 em branco.
```

A primeira listagem é a de inscrições, na ordem em que aparecem (páginas do PDF
em ordem crescente e, dentro da página, de cima para baixo), sem repetições.
A segunda traz, por PDF, os totais e a inscrição + página de cada folha em
branco, que é a informação que normalmente exige conferência manual.

O `--saida-situacao` gera o mesmo conteúdo em formato de planilha:

```csv
arquivo,inscricao,pagina,situacao
COLEGIO TANCREDO NEVES - SALA 101 - GERAL.pdf,CAN-459346-PUCGO,1,EM BRANCO
COLEGIO TANCREDO NEVES - SALA 101 - GERAL.pdf,CAN-459163-PUCGO,2,COM REDACAO
```

## Como o programa funciona

O processamento tem duas etapas independentes. A segunda nunca altera o
resultado da primeira: a lista de inscrições continua sendo exatamente a mesma
de antes de existir a análise de redação.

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
pdf = "redacao/COLEGIO TANCREDO NEVES - SALA 101 - GERAL.pdf"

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
```

As funções que emitem avisos (`extrair_inscricoes`, `analisar_folhas` e
`analisar_documento`) aceitam `avisar=False` para suprimir a saída no stderr, o
que é útil em scripts e testes.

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

## Validação com as folhas atuais

Medição feita com os dois PDFs de `redacao/` (27 páginas, 27 candidatos):

| PDF | Páginas | Candidatos | COM REDACAO | EM BRANCO |
| --- | --- | --- | --- | --- |
| `COLEGIO TANCREDO NEVES - SALA 101 - GERAL.pdf` | 12 | 12 | 5 | 7 |
| `COLEGIO TANCREDO NEVES - SALA 101 - SOCIAL.pdf` | 15 | 15 | 11 | 4 |

- Faixa medida: folhas em branco entre **0,23%** e **0,29%** de tinta; folhas
  escritas entre **5,1%** e **14,0%**. O limiar de 1% fica no meio da faixa.
- Nenhum aviso foi disparado nesses dois arquivos.
- A listagem de inscrições é idêntica à gerada antes da análise de redação
  existir (comparação por `diff`), ou seja, a Etapa 2 não interfere na Etapa 1.
- Tempo de execução do lote completo: cerca de 9,4 s (CPU, sem GPU) para 27
  páginas, incluindo OCR e a renderização adicional da análise.

## Estrutura do projeto

```text
ordenacom/
├── main.py            # programa completo: OCR, análise das folhas e CLI
├── requirements.txt   # pymupdf, pillow, pytesseract (e packaging)
├── README.md
├── .gitignore         # ignora .venv/, os PDFs das turmas e artefatos do Python
├── .venv/             # ambiente virtual (não versionado)
├── redacao/           # PDFs de entrada (padrão; conteúdo não versionado)
└── ensalados/         # outra pasta de folhas (conteúdo não versionado)
```

Os PDFs das turmas ficam fora do controle de versão (`.gitignore` cobre
`redacao/*` e `ensalados/*`), então dados pessoais dos candidatos não entram no
repositório. Qualquer pasta pode ser usada como entrada passando o caminho como
argumento posicional.
