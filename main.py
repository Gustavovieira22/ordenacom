"""Extrai as inscricoes dos candidatos das folhas de redacao em PDF.

As folhas sao digitalizacoes (cada pagina e uma imagem, sem camada de texto),
por isso o conteudo e lido com OCR (pytesseract/tesseract). A inscricao fica no
cabecalho da folha, logo abaixo do logotipo, no formato ``CAN-123456-PUCGO``.

Para nao depender de um unico chute do OCR, cada cabecalho e lido em duas
versoes (original e binarizada) e a inscricao escolhida e sempre a de maior
confianca; leituras duvidosas geram aviso no stderr para conferencia manual.

As inscricoes sao devolvidas na ordem em que aparecem: paginas do PDF em ordem
crescente e, dentro da pagina, de cima para baixo.

Alem da lista de inscricoes, o programa produz uma segunda listagem com a
situacao da redacao de cada candidato: "COM REDACAO" quando a folha tem texto
manuscrito e "EM BRANCO" quando o aluno nao escreveu nada (faltou ou entregou a
folha em branco). Para isso a tinta e medida nas areas de escrita da folha (a
linha do titulo e as linhas pautadas do corpo), descontando o formulario
impresso; a identificacao das inscricoes nao muda.

Por fim, quando existe uma planilha com a lista oficial de inscritos na pasta
"ensalados", o programa compara essa lista com a lida do PDF: a quantidade de
inscricoes e a ordem das folhas devem ser exatamente as da planilha. O
relatorio final mostra as duas listas lado a lado, a situacao da redacao de
cada candidato e o veredito de quantidade e ordem.

O resultado de cada PDF tambem e' gravado em uma planilha .xlsx na pasta
"resultado" (mesmo nome do PDF de entrada), com abas para o resumo, para a
conferencia posicao a posicao e para as redacoes em branco.

O binario do tesseract e' procurado no PATH e, no Windows, tambem nos caminhos
usuarios da instalacao (ex.: "C:\\Program Files\\Tesseract-OCR\\tesseract.exe");
a variavel de ambiente TESSERACT_CMD tem prioridade e aceita o caminho completo
do executavel nas duas plataformas.

Com a planilha em maos tambem e' possivel gravar uma copia do PDF com as paginas
na ordem correta ("gerar_pdf_reordenado"): as paginas sao copiadas como estao,
sem rasterizar nem recomprimir as imagens, apenas na ordem da planilha.

Uso:
    python main.py                  # le os PDFs da pasta "redacao"
    python main.py outra_pasta      # le os PDFs da pasta informada
    python main.py --saida lista.txt
    python main.py --saida-situacao situacao.csv
    python main.py --saida-conferencia conferencia.csv
    python main.py --planilha ensalados/planilha.xlsx
    python main.py --resultado resultado
    python interface.py             # interface grafica (CustomTkinter)
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import os
import re
import shutil
import sys
import unicodedata
import zipfile
from collections.abc import Iterable, Iterator
from io import BytesIO
from pathlib import Path
from typing import NamedTuple
from xml.etree import ElementTree
from xml.sax.saxutils import escape as _escapar_xml

import pymupdf
import pytesseract
from PIL import Image, ImageFilter, ImageOps

PASTA_PADRAO = Path(__file__).resolve().parent / "redacao"

# Idioma do OCR: os dados procurados (CAN, 6 digitos e PUCGO) sao alfanumericos
# e o modelo "eng" e o que vem por padrao na instalacao do tesseract.
IDIOMA_OCR = "eng"

# Localizacao do binario do tesseract. No Linux/macOS o instalador deixa o
# executavel no PATH; no Windows isso nao acontece, entao a instalacao padrao e'
# procurada nos caminhos conhecidos. A variavel de ambiente TESSERACT_CMD tem
# prioridade e serve para instalacoes fora desses caminhos, nas duas plataformas.
VARIAVEL_TESSERACT = "TESSERACT_CMD"
CAMINHOS_TESSERACT = (
    (("ProgramFiles",), ("Tesseract-OCR", "tesseract.exe")),
    (("ProgramFiles(x86)",), ("Tesseract-OCR", "tesseract.exe")),
    (("LOCALAPPDATA", "Programs"), ("Tesseract-OCR", "tesseract.exe")),
    (("LOCALAPPDATA",), ("Tesseract-OCR", "tesseract.exe")),
)
CAMINHOS_TESSERACT_FIXOS = (
    Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe"),
    Path(r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"),
    Path("/usr/bin/tesseract"),
    Path("/usr/local/bin/tesseract"),
    Path("/opt/homebrew/bin/tesseract"),
)
MENSAGEM_TESSERACT = (
    "Tesseract nao encontrado. Instale o binario do tesseract (Windows: "
    "https://github.com/UB-Mannheim/tesseract, com o modelo 'eng'; Linux: "
    "sudo apt install tesseract-ocr) ou informe o caminho do executavel na "
    f"variavel de ambiente {VARIAVEL_TESSERACT} (ex.: "
    r"C:\Program Files\Tesseract-OCR\tesseract.exe)."
)

# A inscricao fica na parte superior da folha. Recortar apenas o cabecalho
# acelera o OCR e evita o ruido do texto manuscrito do corpo da redacao.
FRACAO_CABECALHO = 0.30

# A digitalizacao tem 200 dpi; renderizar abaixo disso perde detalhe dos
# caracteres. O zoom e calculado a partir da imagem embutida na pagina.
ZOOM_MINIMO = 2.5
ZOOM_MAXIMO = 4.0

# 4 = uma coluna de texto com tamanhos variados (cabecalho e miolo da folha);
# 6 = bloco de texto uniforme, usado como alternativa.
CONFIGS_OCR = (4, 6)

# Confianca minima para aceitar um passe de OCR sem tentar os demais. Abaixo
# disso a leitura ainda e aproveitada, mas passa por votacao entre os passes e
# gera aviso para o operador conferir a folha.
CONFIANCA_MINIMA = 70.0

# Confusoes tipicas do OCR entre digitos e letras de imprensa.
EQUIVALENCIAS = str.maketrans({
    "O": "0", "Q": "0",
    "I": "1", "L": "1", "|": "1",
    "Z": "2",
    "A": "4",
    "S": "5",
    "G": "6",
    "T": "7",
    "B": "8",
})
CARACTERES_DIGITO = "0-9OQILZASGBT"

# O texto e compactado (sem espacos, pontuacao e acentos) antes da busca, assim
# o padrao nao depende de hifens/espacos que o OCR insere ou omite.
PADRAO_INSCRICAO = re.compile(
    rf"[CG][A4GM][NM](?P<numero>[{CARACTERES_DIGITO}]{{6}})P[UV]C[G6][OQ0D]"
)

# Analise da folha escrita: medida da tinta do candidato. A folha e um
# formulario impresso (cabecalho, linha do titulo e 30 linhas pautadas), entao a
# tinta e contada apenas nas areas de escrita, descontando o que e impresso.
# Renderizar tudo no mesmo zoom fixo mantem os recortes abaixo previsiveis; o
# resultado e uma fracao de pixels, portanto nao depende da resolucao.
ZOOM_ANALISE = 2.0

# Recortes (fracoes da pagina) das areas de escrita. O cabecalho e as caixas de
# "PROPOSTA" ficam de fora; no titulo, o recorte horizontal comeca depois do
# rotulo impresso "TITULO DA REDACAO".
FRACAO_TITULO = (0.312, 0.338)
COLUNA_TITULO = (0.30, 0.95)
FRACAO_CORPO = (0.345, 0.945)
COLUNA_CORPO = (0.13, 0.95)

# As linhas pautadas sao as unicas sequencias longas de pixels escuros da
# folha: uma sequencia maior que 15% da largura (minimo de 20 pixels) e tratada
# como pauta e descartada da contagem, para que o formulario impresso nao seja
# confundido com texto manuscrito.
FRACAO_CORRIDA_PAUTA = 0.15
CORRIDA_MINIMA_PIXELS = 20

# Fracao de tinta a partir da qual a folha e considerada preenchida. Nas folhas
# em branco sobra a transparencia do verso e o ruido da digitalizacao, que ficam
# em torno de 0.25%; as folhas escritas passam de 5%, entao o limite fica no
# meio do caminho.
LIMIAR_TINTA = 0.01

# Leituras dentro dessa margem em torno do limite geram aviso, pois podem ser
# tanto uma redacao muito curta quanto uma folha em branco com sujeira no scan.
MARGEM_TINTA_DUVIDOSA = 2.0

# Valores da mascara binaria da analise: tinta (escura) e papel (claro).
TINTA, PAPEL = b"\x00", b"\xff"

# Rotulos usados na segunda listagem (situacao de cada candidato).
SITUACAO_COM_REDACAO = "COM REDACAO"
SITUACAO_EM_BRANCO = "EM BRANCO"

# Conferencia com a planilha de inscritos. A planilha fica em "ensalados" (uma
# por PDF, sempre relacionadas) e serve apenas para conferir quantidade e ordem;
# a leitura dos PDFs nao depende dela. Aceita os formatos .xlsx/.xlsm (pacote
# OOXML), lidos com zipfile + ElementTree da biblioteca padrao.
PASTA_PLANILHA_PADRAO = Path(__file__).resolve().parent / "ensalados"
EXTENSOES_PLANILHA = (".xlsx", ".xlsm")

# Cabecalho da coluna com a inscricao do candidato, ja compactado e sem acento
# ("Numero de Inscricao"). Quando ele nao e encontrado, a coluna E e usada.
CABECALHO_INSCRICAO = "NUMERODEINSCRICAO"
COLUNA_PADRAO_PLANILHA = "E"

# Rotulos do veredito da conferencia de ordem, posicao por posicao.
ORDEM_OK = "OK"
ORDEM_FORA_DE_ORDEM = "FORA DE ORDEM"
ORDEM_FALTANDO = "FALTANDO NO PDF"
ORDEM_SOBRANDO = "SOBRANDO NO PDF"

# Copia com as paginas na ordem da planilha. Cada pagina e' copiada como esta'
# (sem rasterizar nem recomprimir as imagens); a copia e' entao conferida
# comparando o desenho de cada pagina com o original nessa resolucao baixa, que
# ja' distingue paginas diferentes e mantem a conferencia rapida.
DPI_CONFERENCIA = 40
SUFIXO_REORDENADO = " - reordenado"

# Planilha de resultado: uma por PDF, gravada na pasta "resultado" com o mesmo
# nome do arquivo de entrada. O .xlsx e' escrito com zipfile + XML da biblioteca
# padrao, no mesmo espirito da leitura da planilha de inscritos (nenhuma
# dependencia nova). As abas sao: resumo, conferencia posicao a posicao (ou as
# folhas, quando nao ha planilha de inscritos) e redacoes em branco.
PASTA_RESULTADO_PADRAO = Path(__file__).resolve().parent / "resultado"
EXTENSAO_RESULTADO = ".xlsx"
ABA_RESUMO = "Resumo"
ABA_CONFERENCIA = "Conferência"
ABA_FOLHAS = "Folhas"
ABA_BRANCOS = "Redações em branco"
LIMITE_NOME_ABA = 31

# Caracteres que o Excel nao aceita no nome de uma aba.
CARACTERES_INVALIDOS_ABA = re.compile(r"[\[\]:*?/\\'\"]")

# Namespaces do pacote OOXML usado na escrita da planilha de resultado.
# (Os nomes com chaves, usados na leitura, ficam junto do leitor de planilhas.)
_URI_PLANILHA = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_URI_RELACOES = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
)
_NS_PACOTE = "http://schemas.openxmlformats.org/package/2006/relationships"
_NS_CONTEUDO = "http://schemas.openxmlformats.org/package/2006/content-types"
_NS_TIPO_PLANILHA = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
)
_NS_TIPO_ABA = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
)
_NS_TIPO_ESTILOS = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"
)


class Leitura(NamedTuple):
    """Uma inscricao encontrada em uma pagina do PDF."""

    inscricao: str
    pagina: int
    confianca: float | None
    duvidosa: bool


class Palavra(NamedTuple):
    """Palavra devolvida pelo tesseract, ja compactada."""

    texto: str
    inicio: int
    confianca: float


class TextoOCR(NamedTuple):
    """Resultado de uma chamada de OCR sobre uma imagem."""

    compacto: str
    palavras: list[Palavra]

    def confianca(self, inicio: int, fim: int) -> float | None:
        """Menor confianca entre as palavras que cobrem o trecho [inicio, fim)."""
        valores = [
            palavra.confianca
            for palavra in self.palavras
            if palavra.confianca >= 0
            and len(palavra.texto) >= 3
            and palavra.inicio < fim
            and palavra.inicio + len(palavra.texto) > inicio
        ]
        return min(valores) if valores else None


class SituacaoPagina(NamedTuple):
    """Quanto de tinta (texto manuscrito) a folha de uma pagina tem."""

    pagina: int
    titulo: float
    corpo: float

    @property
    def com_redacao(self) -> bool:
        """A folha foi preenchida em pelo menos uma das areas de escrita."""
        return max(self.titulo, self.corpo) >= LIMIAR_TINTA

    @property
    def duvidosa(self) -> bool:
        """Tinta perto do limite: pode ser redacao curta ou sujeira no scan."""
        densidade = max(self.titulo, self.corpo)
        return (
            LIMIAR_TINTA / MARGEM_TINTA_DUVIDOSA
            <= densidade
            <= LIMIAR_TINTA * MARGEM_TINTA_DUVIDOSA
        )


class Redacao(NamedTuple):
    """Situacao da redacao de um candidato dentro de um PDF."""

    inscricao: str
    pagina: int
    com_redacao: bool


class Documento(NamedTuple):
    """Resultado da leitura de um PDF: inscricoes e situacao das redacoes.

    ``leituras`` guarda a leitura de cada pagina (com as repeticoes de folha
    extra) e permite gerar a copia reordenada sem repetir o OCR.
    """

    inscricoes: list[str]
    redacoes: list[Redacao]
    leituras: tuple[Leitura, ...] = ()

    @property
    def com_redacao(self) -> list[Redacao]:
        return [redacao for redacao in self.redacoes if redacao.com_redacao]

    @property
    def em_branco(self) -> list[Redacao]:
        return [redacao for redacao in self.redacoes if not redacao.com_redacao]

    def redacao_de(self, inscricao: str) -> Redacao | None:
        """Situacao da redacao de um candidato, se ele aparece no PDF."""
        return next(
            (redacao for redacao in self.redacoes if redacao.inscricao == inscricao),
            None,
        )


class Conferencia(NamedTuple):
    """Conferencia das inscricoes do PDF contra a planilha oficial.

    A planilha define a quantidade e a ordem corretas; o PDF e comparado linha a
    linha (posicao 1 da planilha com a 1a pagina, e assim por diante).
    """

    planilha: Path
    pdf: Path
    inscricoes: list[str]
    documento: Documento

    @property
    def posicoes(self) -> list[tuple[int, str | None, str | None]]:
        """(posicao, inscricao da planilha, inscricao do PDF), uma por posicao.

        Quando um dos dois lados tem menos inscricoes, a posicao excedente vem
        com ``None`` no lado que faltou.
        """
        total = max(len(self.inscricoes), len(self.documento.inscricoes))
        return [
            (
                posicao,
                self.inscricoes[posicao - 1] if posicao <= len(self.inscricoes) else None,
                self.documento.inscricoes[posicao - 1]
                if posicao <= len(self.documento.inscricoes)
                else None,
            )
            for posicao in range(1, total + 1)
        ]

    @property
    def quantidade_ok(self) -> bool:
        """A planilha e o PDF tem a mesma quantidade de inscricoes."""
        return len(self.inscricoes) == len(self.documento.inscricoes)

    @property
    def fora_de_ordem(self) -> list[tuple[int, str, str]]:
        """Posicoes em que os dois arquivos trazem inscricoes diferentes."""
        return [
            (posicao, esperada, lida)
            for posicao, esperada, lida in self.posicoes
            if esperada is not None and lida is not None and esperada != lida
        ]

    @property
    def faltando(self) -> list[str]:
        """Inscricoes da planilha que nao apareceram no PDF."""
        lidas = set(self.documento.inscricoes)
        return [inscricao for inscricao in self.inscricoes if inscricao not in lidas]

    @property
    def sobrando(self) -> list[str]:
        """Inscricoes lidas no PDF que nao estao na planilha."""
        esperadas = set(self.inscricoes)
        return [
            inscricao
            for inscricao in self.documento.inscricoes
            if inscricao not in esperadas
        ]

    @property
    def ordem_ok(self) -> bool:
        """As inscricoes do PDF seguem a ordem da planilha."""
        return not self.fora_de_ordem

    @property
    def ok(self) -> bool:
        """Quantidade e ordem conferem."""
        return self.quantidade_ok and self.ordem_ok


class Reordenacao(NamedTuple):
    """Copia do PDF com as paginas na ordem da planilha.

    ``paginas`` guarda a pagina de origem (1-based) de cada posicao final. As
    outras duas listas apontam as paginas que nao puderam ser posicionadas -
    sem inscricao reconhecida ou com inscricao que nao esta na planilha - e que
    por isso foram para o fim do arquivo, na ordem original.
    """

    origem: Path
    destino: Path
    paginas: list[int]
    sem_inscricao: list[int]
    fora_da_planilha: list[int]

    @property
    def total_paginas(self) -> int:
        """Quantas paginas o arquivo tem (e quantas foram copiadas)."""
        return len(self.paginas)

    @property
    def movidas(self) -> int:
        """Quantas paginas mudaram de posicao na copia."""
        return sum(
            1
            for posicao, pagina in enumerate(self.paginas, start=1)
            if pagina != posicao
        )

    @property
    def ja_estava_em_ordem(self) -> bool:
        """A copia ficou igual ao original (nenhuma pagina mudou de lugar)."""
        return self.movidas == 0


def _compactar(texto: str) -> str:
    """Remove espacos, pontuacao e acentos, mantendo apenas A-Z e 0-9."""
    return re.sub(r"[^0-9A-Z]", "", texto.upper())


def _sem_acento(texto: str) -> str:
    """Troca as letras acentuadas pelas equivalentes sem acento."""
    decomposto = unicodedata.normalize("NFKD", texto)
    return "".join(letra for letra in decomposto if not unicodedata.combining(letra))


def _zoom_da_pagina(pagina: pymupdf.Page) -> float:
    """Zoom que reproduz a resolucao nativa da digitalizacao embutida."""
    largura_nativa = max(
        (imagem[2] for imagem in pagina.get_images(full=True)),
        default=0,
    )
    if not largura_nativa or pagina.rect.width <= 0:
        return ZOOM_MINIMO
    return min(ZOOM_MAXIMO, max(ZOOM_MINIMO, largura_nativa / pagina.rect.width))


def _renderizar(pagina: pymupdf.Page, zoom: float, fracao_pagina: float = 1.0) -> Image.Image:
    """Renderiza a pagina (ou apenas a fracao superior) em tons de cinza."""
    area = pymupdf.Rect(0, 0, pagina.rect.width, pagina.rect.height * fracao_pagina)
    pixmap = pagina.get_pixmap(
        matrix=pymupdf.Matrix(zoom, zoom),
        clip=area,
        colorspace=pymupdf.csGRAY,
        alpha=False,
    )
    return ImageOps.autocontrast(Image.open(BytesIO(pixmap.tobytes("png"))))


def _limiar_otsu(imagem: Image.Image) -> int:
    """Limiar que separa a tinta (escura) do papel (claro) pelo metodo de Otsu."""
    histograma = imagem.histogram()
    total = sum(histograma)
    soma_total = sum(indice * quantidade for indice, quantidade in enumerate(histograma))

    peso_fundo = 0.0
    soma_fundo = 0.0
    melhor_variancia, limite = -1.0, 127
    for indice, quantidade in enumerate(histograma):
        peso_fundo += quantidade
        if peso_fundo == 0:
            continue
        peso_frente = total - peso_fundo
        if peso_frente == 0:
            break
        soma_fundo += indice * quantidade
        media_fundo = soma_fundo / peso_fundo
        media_frente = (soma_total - soma_fundo) / peso_frente
        variancia = peso_fundo * peso_frente * (media_fundo - media_frente) ** 2
        if variancia > melhor_variancia:
            melhor_variancia, limite = variancia, indice

    return limite


def _binarizar(imagem: Image.Image) -> Image.Image:
    """Reduz ruido, separa a tinta do papel (Otsu) e dobra a resolucao.

    Serve para digitalizacoes claras, com ruido ou com pouco contraste, nas
    quais a leitura direta erra algum digito.
    """
    suavizada = imagem.filter(ImageFilter.MedianFilter(3))
    limite = _limiar_otsu(suavizada)
    preto_e_branco = suavizada.point(lambda pixel: 255 if pixel > limite else 0)
    return preto_e_branco.resize(
        (preto_e_branco.width * 2, preto_e_branco.height * 2),
        Image.LANCZOS,
    )


def _variantes(imagem: Image.Image) -> Iterator[Image.Image]:
    """Pre-processamentos testados em ordem de custo: do mais barato ao mais caro."""
    yield imagem
    yield _binarizar(imagem)


def _ocr(imagem: Image.Image, psm: int) -> TextoOCR:
    """Le a imagem e devolve o texto compactado com a confianca de cada palavra."""
    try:
        dados = pytesseract.image_to_data(
            imagem,
            lang=IDIOMA_OCR,
            config=f"--psm {psm}",
            output_type=pytesseract.Output.DICT,
        )
    except pytesseract.TesseractError:
        return TextoOCR("", [])

    partes: list[str] = []
    palavras: list[Palavra] = []
    posicao = 0
    for texto, confianca in zip(dados["text"], dados["conf"]):
        limpo = _compactar(texto)
        if not limpo:
            continue
        palavras.append(Palavra(limpo, posicao, float(confianca)))
        partes.append(limpo)
        posicao += len(limpo)
    return TextoOCR("".join(partes), palavras)


def _localizar_inscricoes(compacto: str) -> list[tuple[str, bool, int, int]]:
    """Devolve (inscricao, leitura_duvidosa, inicio, fim) na ordem de aparicao."""
    encontradas: list[tuple[str, bool, int, int]] = []
    for achado in PADRAO_INSCRICAO.finditer(compacto):
        bruto = achado.group("numero")
        numero = bruto.translate(EQUIVALENCIAS)
        # Se alguma letra precisou virar digito, a leitura merece conferencia.
        encontradas.append(
            (f"CAN-{numero}-PUCGO", bruto != numero, achado.start(), achado.end())
        )
    return encontradas


def _buscar_inscricoes(texto: str) -> list[tuple[str, bool]]:
    """Atalho para testar o padrao sobre um texto qualquer."""
    return [
        (inscricao, duvidosa)
        for inscricao, duvidosa, _, _ in _localizar_inscricoes(_compactar(texto))
    ]


def _confiavel(leitura: Leitura) -> bool:
    """Leitura sem substituicoes e com confianca acima do limite."""
    return (
        not leitura.duvidosa
        and leitura.confianca is not None
        and leitura.confianca >= CONFIANCA_MINIMA
    )


def _nota(passo: list[Leitura]) -> tuple[bool, float]:
    """Qualidade de um passe: vale a pior leitura que ele produziu."""
    return min(
        (not item.duvidosa, -1.0 if item.confianca is None else item.confianca)
        for item in passo
    )


def _divergencia(passos: list[list[Leitura]]) -> set[str]:
    """Inscricoes em disputa, quando os passes nao leram exatamente o mesmo."""
    assinaturas = {frozenset(item.inscricao for item in passo) for passo in passos}
    if len(assinaturas) <= 1:
        return set()
    return {inscricao for assinatura in assinaturas for inscricao in assinatura}


def _avisar_divergencia(passos: list[list[Leitura]], nome_arquivo: str, numero_pagina: int) -> None:
    """Informa que os passes de OCR nao concordaram sobre a inscricao."""
    em_disputa = _divergencia(passos)
    if em_disputa:
        print(
            f"aviso: {nome_arquivo}, pagina {numero_pagina}: leituras diferentes "
            f"({', '.join(sorted(em_disputa))}); confira a folha.",
            file=sys.stderr,
        )


def _consolidar(passos: list[list[Leitura]], nome_arquivo: str, numero_pagina: int) -> list[Leitura]:
    """Escolhe uma unica leitura quando nenhum passe foi confiavel por inteiro.

    Cada passe vota na lista de inscricoes que leu; vence a mais votada e, no
    empate, a de maior confianca. Assim uma pagina nunca devolve duas versoes
    da mesma inscricao.
    """
    if len(passos) == 1:
        return passos[0]

    grupos: dict[tuple[str, ...], list[list[Leitura]]] = {}
    for passo in passos:
        grupos.setdefault(tuple(item.inscricao for item in passo), []).append(passo)

    escolhido = max(
        grupos.values(),
        key=lambda grupo: (len(grupo), max(_nota(passo) for passo in grupo)),
    )
    _avisar_divergencia(passos, nome_arquivo, numero_pagina)
    return max(escolhido, key=_nota)


def _avisar_fora_do_cabecalho(fracao: float, nome_arquivo: str, numero_pagina: int) -> None:
    """Alerta quando a inscricao so foi encontrada fora do recorte do cabecalho."""
    if fracao <= FRACAO_CABECALHO:
        return
    print(
        f"aviso: {nome_arquivo}, pagina {numero_pagina}: inscricao "
        "localizada fora do cabecalho; confira a folha.",
        file=sys.stderr,
    )


def _extrair_da_pagina(pagina: pymupdf.Page, numero_pagina: int, nome_arquivo: str) -> list[Leitura]:
    """Procura a inscricao no cabecalho e, se necessario, na pagina inteira."""
    zoom = _zoom_da_pagina(pagina)

    for fracao in (FRACAO_CABECALHO, 1.0):
        base = _renderizar(pagina, zoom, fracao)
        passos: list[list[Leitura]] = []

        for imagem in _variantes(base):
            for psm in CONFIGS_OCR:
                leitura = _ocr(imagem, psm)
                achados = _localizar_inscricoes(leitura.compacto)
                if not achados:
                    continue
                passo = [
                    Leitura(
                        inscricao=inscricao,
                        pagina=numero_pagina,
                        confianca=leitura.confianca(inicio, fim),
                        duvidosa=duvidosa,
                    )
                    for inscricao, duvidosa, inicio, fim in achados
                ]
                # Um passe confiavel encerra a busca: nao ha motivo para gastar
                # tempo com os demais pre-processamentos e configs do tesseract.
                if all(_confiavel(item) for item in passo):
                    _avisar_fora_do_cabecalho(fracao, nome_arquivo, numero_pagina)
                    _avisar_divergencia(passos + [passo], nome_arquivo, numero_pagina)
                    return passo
                passos.append(passo)

        if passos:
            _avisar_fora_do_cabecalho(fracao, nome_arquivo, numero_pagina)
            return _consolidar(passos, nome_arquivo, numero_pagina)

    return []


def extrair_leituras(caminho_pdf: str | Path) -> list[Leitura]:
    """Le todas as paginas do PDF e devolve as inscricoes na ordem de aparicao."""
    # A configuracao fica aqui, e nao apenas em ``main``, para que a interface
    # grafica e o uso como biblioteca tambem achem o tesseract do Windows.
    configurar_tesseract()
    caminho = Path(caminho_pdf)
    leituras: list[Leitura] = []
    with pymupdf.open(caminho) as documento:
        for indice, pagina in enumerate(documento, start=1):
            leituras.extend(_extrair_da_pagina(pagina, indice, caminho.name))
    return leituras


def _inscricoes_unicas(
    leituras: Iterable[Leitura],
    nome_arquivo: str,
    avisar: bool = True,
) -> list[str]:
    """Inscricoes na ordem em que aparecem, sem repeticoes e com avisos.

    Como a inscricao de um candidato pode se repetir em folhas consecutivas
    (por exemplo, folha extra), mantemos apenas a primeira ocorrencia para nao
    duplicar o candidato na lista.
    """
    inscricoes: list[str] = []
    vistas: set[str] = set()

    for leitura in leituras:
        if leitura.inscricao in vistas:
            continue
        vistas.add(leitura.inscricao)
        inscricoes.append(leitura.inscricao)

        baixa_confianca = (
            leitura.confianca is not None and leitura.confianca < CONFIANCA_MINIMA
        )
        if avisar and (leitura.duvidosa or baixa_confianca):
            confianca = "?" if leitura.confianca is None else f"{leitura.confianca:.0f}%"
            print(
                f"aviso: {nome_arquivo}, pagina {leitura.pagina}: "
                f"{leitura.inscricao} lida com confianca {confianca}; confira a folha.",
                file=sys.stderr,
            )

    return inscricoes


def extrair_inscricoes(caminho_pdf: str | Path, avisar: bool = True) -> list[str]:
    """Inscricoes do PDF, na ordem em que aparecem e sem repeticoes."""
    caminho = Path(caminho_pdf)
    return _inscricoes_unicas(extrair_leituras(caminho), caminho.name, avisar)


def _mascara_tinta(imagem: Image.Image) -> Image.Image:
    """Imagem binaria: pixels de tinta em preto (0) e papel em branco (255)."""
    limite = _limiar_otsu(imagem)
    return imagem.point(lambda pixel: 0 if pixel <= limite else 255)


def _recorte(
    imagem: Image.Image,
    vertical: tuple[float, float],
    horizontal: tuple[float, float],
) -> Image.Image:
    """Recorta a fracao da imagem delimitada pelos pares (inicio, fim)."""
    largura, altura = imagem.size
    return imagem.crop(
        (
            int(horizontal[0] * largura),
            int(vertical[0] * altura),
            int(horizontal[1] * largura),
            int(vertical[1] * altura),
        )
    )


def _densidade_tinta(regiao: Image.Image) -> float:
    """Fracao de pixels de tinta na regiao, descontando as linhas pautadas.

    As pautas sao detectadas linha a linha: uma sequencia horizontal de pixels
    de tinta maior que a fracao configurada so acontece nas linhas impressas do
    formulario, porque a letra manuscrita forma sequencias curtas. As linhas da
    pauta (e as vizinhas, por causa da espessura e do ruido da digitalizacao)
    saem da conta, restando apenas o que o candidato escreveu.
    """
    largura, altura = regiao.size
    if not largura or not altura:
        return 0.0

    dados = regiao.tobytes()
    corrida_minima = max(CORRIDA_MINIMA_PIXELS, int(largura * FRACAO_CORRIDA_PAUTA))

    pauta = bytearray(altura)
    for y in range(altura):
        linha = dados[y * largura : (y + 1) * largura]
        # O papel aparece como 255: a maior sequencia entre os pixels de papel
        # e a corrida de tinta; pautas atravessam a regiao inteira de uma vez.
        if max(map(len, linha.split(PAPEL)), default=0) >= corrida_minima:
            pauta[y] = 1

    tinta = 0
    linhas = 0
    for y in range(altura):
        if pauta[y] or (y > 0 and pauta[y - 1]) or (y + 1 < altura and pauta[y + 1]):
            continue
        tinta += dados[y * largura : (y + 1) * largura].count(TINTA)
        linhas += 1

    return tinta / (largura * linhas) if linhas else 0.0


def analisar_folha(pagina: pymupdf.Page, numero_pagina: int) -> SituacaoPagina:
    """Mede a tinta do titulo e do corpo da redacao de uma folha."""
    pixmap = pagina.get_pixmap(
        matrix=pymupdf.Matrix(ZOOM_ANALISE, ZOOM_ANALISE),
        colorspace=pymupdf.csGRAY,
        alpha=False,
    )
    imagem = ImageOps.autocontrast(Image.open(BytesIO(pixmap.tobytes("png"))))
    mascara = _mascara_tinta(imagem)

    titulo = _densidade_tinta(_recorte(mascara, FRACAO_TITULO, COLUNA_TITULO))
    corpo = _densidade_tinta(_recorte(mascara, FRACAO_CORPO, COLUNA_CORPO))
    return SituacaoPagina(numero_pagina, titulo, corpo)


def analisar_folhas(caminho_pdf: str | Path, avisar: bool = True) -> list[SituacaoPagina]:
    """Mede a tinta de todas as paginas do PDF, na ordem das paginas."""
    caminho = Path(caminho_pdf)
    situacoes: list[SituacaoPagina] = []

    with pymupdf.open(caminho) as documento:
        for numero, pagina in enumerate(documento, start=1):
            situacao = analisar_folha(pagina, numero)
            if avisar and situacao.duvidosa:
                densidade = max(situacao.titulo, situacao.corpo) * 100
                print(
                    f"aviso: {caminho.name}, pagina {numero}: pouca tinta na folha "
                    f"({densidade:.1f}%); confira se a redacao esta em branco.",
                    file=sys.stderr,
                )
            situacoes.append(situacao)

    return situacoes


def classificar_redacoes(
    leituras: Iterable[Leitura],
    situacoes: Iterable[SituacaoPagina],
    nome_arquivo: str = "",
) -> list[Redacao]:
    """Cruza as inscricoes lidas com a tinta medida em cada folha.

    O candidato conta como "COM REDACAO" se pelo menos uma das folhas em que a
    inscricao aparece estiver preenchida: uma folha extra em branco nao apaga a
    redacao. Paginas com tinta mas sem inscricao identificada geram aviso, pois
    nesse caso o candidato pode ficar de fora da lista.
    """
    situacoes = list(situacoes)
    por_pagina = {situacao.pagina: situacao for situacao in situacoes}
    redacoes: list[Redacao] = []
    posicao: dict[str, int] = {}

    for leitura in leituras:
        situacao = por_pagina.get(leitura.pagina)
        preenchida = situacao is not None and situacao.com_redacao

        if leitura.inscricao in posicao:
            indice = posicao[leitura.inscricao]
            if preenchida and not redacoes[indice].com_redacao:
                redacoes[indice] = redacoes[indice]._replace(com_redacao=True)
            continue

        posicao[leitura.inscricao] = len(redacoes)
        redacoes.append(Redacao(leitura.inscricao, leitura.pagina, preenchida))

    if nome_arquivo:
        paginas_com_inscricao = {leitura.pagina for leitura in leituras}
        for situacao in situacoes:
            if situacao.com_redacao and situacao.pagina not in paginas_com_inscricao:
                print(
                    f"aviso: {nome_arquivo}, pagina {situacao.pagina}: redacao sem "
                    "inscricao identificada; confira a folha.",
                    file=sys.stderr,
                )

    return redacoes


def analisar_documento(caminho_pdf: str | Path, avisar: bool = True) -> Documento:
    """Le o PDF e devolve as inscricoes e a situacao da redacao de cada folha."""
    caminho = Path(caminho_pdf)
    leituras = extrair_leituras(caminho)
    situacoes = analisar_folhas(caminho, avisar)
    return Documento(
        inscricoes=_inscricoes_unicas(leituras, caminho.name, avisar),
        redacoes=classificar_redacoes(leituras, situacoes, caminho.name),
        leituras=tuple(leituras),
    )


_NS_PLANILHA = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_NS_RELACOES = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_REFERENCIA_CELULA = re.compile(r"(?P<coluna>[A-Z]+)(?P<linha>\d+)")


def _coluna_indice(rotulo: str) -> int:
    """Indice zero-based da coluna do Excel (A=0, B=1, ..., AA=26)."""
    indice = 0
    for letra in rotulo:
        indice = indice * 26 + (ord(letra) - ord("A") + 1)
    return indice - 1


def _partes_das_abas(pacote: zipfile.ZipFile) -> list[tuple[str, str]]:
    """(nome, parte XML) de cada aba, na ordem em que aparecem no arquivo.

    A planilha exportada pelo sistema de inscricao guarda os dados na segunda
    aba, entao a ordem e os caminhos vem do workbook (e nao do nome dos
    arquivos internos do pacote).
    """
    try:
        relacoes = ElementTree.fromstring(pacote.read("xl/_rels/workbook.xml.rels"))
        livro = ElementTree.fromstring(pacote.read("xl/workbook.xml"))
    except KeyError:
        return []

    caminhos: dict[str, str] = {}
    for relacao in relacoes:
        alvo = (relacao.get("Target") or "").lstrip("/")
        if alvo and not alvo.startswith("xl/"):
            alvo = f"xl/{alvo}"
        caminhos[relacao.get("Id") or ""] = alvo

    disponiveis = set(pacote.namelist())
    abas: list[tuple[str, str]] = []
    for aba in livro.iter(f"{_NS_PLANILHA}sheet"):
        parte = caminhos.get(aba.get(f"{_NS_RELACOES}id") or "")
        if parte and parte in disponiveis:
            abas.append((aba.get("name") or "", parte))
    return abas


def _textos_compartilhados(pacote: zipfile.ZipFile) -> list[str]:
    """Textos da tabela compartilhada (planilhas salvas pelo Excel usam)."""
    try:
        raiz = ElementTree.fromstring(pacote.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    return [
        "".join(no.text or "" for no in item.iter(f"{_NS_PLANILHA}t"))
        for item in raiz.iter(f"{_NS_PLANILHA}si")
    ]


def _valor_da_celula(celula: ElementTree.Element, compartilhados: list[str]) -> str:
    """Texto da celula: embutido, compartilhado, booleano ou numero."""
    tipo = celula.get("t")
    if tipo == "inlineStr":
        return "".join(no.text or "" for no in celula.iter(f"{_NS_PLANILHA}t"))

    valor = celula.find(f"{_NS_PLANILHA}v")
    texto = valor.text if valor is not None and valor.text else ""
    if tipo == "s":
        try:
            return compartilhados[int(texto)]
        except (ValueError, IndexError):
            return ""
    if tipo == "b":
        return "VERDADEIRO" if texto == "1" else "FALSO"
    try:
        numero = float(texto)
    except ValueError:
        return texto
    # Celulas numericas inteiras (inscricao sem o prefixo) vem como "459084".
    return str(int(numero)) if numero.is_integer() else texto


def _linhas_da_aba(xml_aba: bytes, compartilhados: list[str]) -> list[dict[int, str]]:
    """Celulas de cada linha da aba, indexadas pelo indice da coluna."""
    linhas: list[dict[int, str]] = []
    for linha in ElementTree.fromstring(xml_aba).iter(f"{_NS_PLANILHA}row"):
        celulas: dict[int, str] = {}
        for celula in linha.iter(f"{_NS_PLANILHA}c"):
            referencia = _REFERENCIA_CELULA.match(celula.get("r") or "")
            if referencia is None:
                continue
            coluna = _coluna_indice(referencia.group("coluna"))
            celulas[coluna] = _valor_da_celula(celula, compartilhados)
        linhas.append(celulas)
    return linhas


def _inscricao_da_celula(valor: str) -> str | None:
    """Converte o valor de uma celula da planilha em CAN-XXXXXX-PUCGO."""
    compacto = _compactar(valor)
    achado = PADRAO_INSCRICAO.search(compacto)
    if achado:
        return f"CAN-{achado.group('numero').translate(EQUIVALENCIAS)}-PUCGO"
    # Algumas exportacoes trazem apenas o numero, sem o prefixo.
    if len(compacto) == 6 and compacto.isdigit():
        return f"CAN-{compacto}-PUCGO"
    return None


def _localizar_cabecalho(linhas: list[dict[int, str]]) -> tuple[int, int] | None:
    """(coluna, primeira linha de dados) do cabecalho "Numero de Inscricao"."""
    for indice, linha in enumerate(linhas):
        for coluna, valor in linha.items():
            if _compactar(_sem_acento(valor)) == CABECALHO_INSCRICAO:
                return coluna, indice + 1
    return None


def _inscricoes_das_linhas(
    linhas: Iterable[dict[int, str]],
    coluna: int,
) -> tuple[list[str], int]:
    """Inscricoes na ordem das linhas e quantas celulas nao foram reconhecidas."""
    inscricoes: list[str] = []
    ignoradas = 0
    for linha in linhas:
        bruto = (linha.get(coluna) or "").strip()
        if not bruto:
            continue
        inscricao = _inscricao_da_celula(bruto)
        if inscricao is None:
            ignoradas += 1
            continue
        inscricoes.append(inscricao)
    return inscricoes, ignoradas


def ler_inscricoes_planilha(
    caminho_planilha: str | Path,
    avisar: bool = True,
) -> list[str]:
    """Inscricoes da planilha, na ordem das linhas (a ordem correta das folhas).

    A coluna e encontrada pelo cabecalho "Numero de Inscricao" em qualquer aba;
    sem esse cabecalho, a coluna E da aba com mais conteudo e usada. Planilha
    ilegivel ou sem inscricoes devolve lista vazia (com aviso no stderr).
    """
    caminho = Path(caminho_planilha)
    try:
        with zipfile.ZipFile(caminho) as pacote:
            compartilhados = _textos_compartilhados(pacote)
            abas = [
                (nome, _linhas_da_aba(pacote.read(parte), compartilhados))
                for nome, parte in _partes_das_abas(pacote)
            ]
    except (OSError, KeyError, zipfile.BadZipFile, ElementTree.ParseError) as erro:
        if avisar:
            print(
                f"aviso: {caminho.name}: planilha ilegivel ({erro}); "
                "conferencia de ordem ignorada.",
                file=sys.stderr,
            )
        return []

    for nome_aba, linhas in abas:
        cabecalho = _localizar_cabecalho(linhas)
        if cabecalho is None:
            continue
        coluna, inicio = cabecalho
        inscricoes, ignoradas = _inscricoes_das_linhas(linhas[inicio:], coluna)
        if avisar and ignoradas:
            print(
                f"aviso: {caminho.name} (aba \"{nome_aba}\"): {ignoradas} linha(s) "
                "sem inscricao reconhecida; confira a planilha.",
                file=sys.stderr,
            )
        if avisar and not inscricoes:
            print(
                f"aviso: {caminho.name} (aba \"{nome_aba}\"): nenhuma inscricao na "
                "coluna do cabecalho; conferencia de ordem ignorada.",
                file=sys.stderr,
            )
        return inscricoes

    if not abas:
        if avisar:
            print(
                f"aviso: {caminho.name}: nenhuma aba legivel; "
                "conferencia de ordem ignorada.",
                file=sys.stderr,
            )
        return []

    if avisar:
        print(
            f"aviso: {caminho.name}: coluna \"Numero de Inscricao\" nao encontrada; "
            f"usando a coluna {COLUNA_PADRAO_PLANILHA}.",
            file=sys.stderr,
        )
    _, linhas = max(abas, key=lambda aba: sum(1 for linha in aba[1] if linha))
    inscricoes, _ = _inscricoes_das_linhas(
        linhas, _coluna_indice(COLUNA_PADRAO_PLANILHA)
    )
    if avisar and not inscricoes:
        print(
            f"aviso: {caminho.name}: nenhuma inscricao na coluna "
            f"{COLUNA_PADRAO_PLANILHA}; conferencia de ordem ignorada.",
            file=sys.stderr,
        )
    return inscricoes


def _palavras(nome: str) -> list[str]:
    """Palavras do nome do arquivo, em maiusculas (usado no emparelhamento)."""
    return re.findall(r"[A-Z0-9]+", _sem_acento(nome).upper())


def localizar_pdfs(caminho: str | Path) -> list[Path]:
    """PDFs de entrada: o proprio arquivo, quando e' um PDF, ou os da pasta."""
    alvo = Path(caminho)
    if alvo.is_file():
        return [alvo] if alvo.suffix.lower() == ".pdf" else []
    if not alvo.is_dir():
        return []
    return sorted(
        (arquivo for arquivo in alvo.glob("*.pdf") if arquivo.is_file()),
        key=lambda arquivo: arquivo.name.lower(),
    )


def localizar_planilhas(caminho: str | Path | None = None) -> list[Path]:
    """Planilhas candidatas: a indicada ou as .xlsx/.xlsm da pasta padrao."""
    if caminho is not None:
        planilha = Path(caminho)
        if planilha.is_file():
            return [planilha]
        print(f"erro: planilha nao encontrada: {planilha}", file=sys.stderr)
        return []

    if not PASTA_PLANILHA_PADRAO.is_dir():
        print(
            f"aviso: pasta das planilhas nao encontrada ({PASTA_PLANILHA_PADRAO}); "
            "conferencia de ordem ignorada.",
            file=sys.stderr,
        )
        return []

    planilhas = sorted(
        (
            arquivo
            for extensao in EXTENSOES_PLANILHA
            for arquivo in PASTA_PLANILHA_PADRAO.glob(f"*{extensao}")
            if arquivo.is_file()
        ),
        key=lambda arquivo: arquivo.name.lower(),
    )
    if not planilhas:
        print(
            f"aviso: nenhuma planilha .xlsx/.xlsm em {PASTA_PLANILHA_PADRAO}; "
            "conferencia de ordem ignorada.",
            file=sys.stderr,
        )
    return planilhas


def _escolher_planilha(pdf: Path, planilhas: list[Path], total_pdfs: int) -> Path | None:
    """Planilha correspondente ao PDF, pelo nome dos arquivos.

    O uso normal e' um PDF e uma planilha por lote, sempre relacionados, e nesse
    caso o par e' direto. Com mais de um arquivo, o nome da planilha precisa
    estar contido no nome do PDF (por exemplo, "SALA 101 - SOCIAL.xlsx" com
    "COLEGIO ... - SALA 101 - SOCIAL.pdf").
    """
    if not planilhas:
        return None

    palavras_pdf = set(_palavras(pdf.stem))
    candidatas = [
        planilha
        for planilha in planilhas
        if set(_palavras(planilha.stem)) <= palavras_pdf
    ]
    if candidatas:
        return max(candidatas, key=lambda planilha: len(_palavras(planilha.stem)))
    if len(planilhas) == 1 and total_pdfs == 1:
        return planilhas[0]

    print(
        f"aviso: {pdf.name}: nenhuma planilha corresponde ao nome deste arquivo; "
        "conferencia de ordem ignorada.",
        file=sys.stderr,
    )
    return None


def conferir_documento(
    caminho_pdf: str | Path,
    caminho_planilha: str | Path,
    avisar: bool = True,
) -> Conferencia:
    """Le o PDF e a planilha e devolve a conferencia de quantidade e ordem."""
    pdf = Path(caminho_pdf)
    planilha = Path(caminho_planilha)
    return Conferencia(
        planilha=planilha,
        pdf=pdf,
        inscricoes=ler_inscricoes_planilha(planilha, avisar),
        documento=analisar_documento(pdf, avisar),
    )


def ordem_das_paginas(
    caminho_pdf: str | Path,
    inscricoes: Iterable[str],
    leituras: Iterable[Leitura] | None = None,
) -> tuple[list[int], list[int], list[int]]:
    """Ordem das paginas que poe as inscricoes na sequencia da planilha.

    Devolve ``(ordem, sem_inscricao, fora_da_planilha)``, com a pagina de origem
    (1-based) de cada posicao final em ``ordem``. A ordenacao e' estavel: as
    folhas do mesmo candidato (folha extra) ficam juntas, na ordem original, e
    as paginas sem inscricao reconhecida - ou com inscricao que nao esta na
    planilha - vao para o fim, tambem na ordem original. ``leituras`` evita
    repetir o OCR quando as leituras ja' foram feitas.
    """
    caminho = Path(caminho_pdf)
    if leituras is None:
        leituras = extrair_leituras(caminho)

    posicao_na_planilha = {
        inscricao: posicao for posicao, inscricao in enumerate(inscricoes)
    }
    inscricoes_por_pagina: dict[int, set[str]] = {}
    for leitura in leituras:
        inscricoes_por_pagina.setdefault(leitura.pagina, set()).add(leitura.inscricao)

    with pymupdf.open(caminho) as documento:
        total = documento.page_count

    chave: dict[int, tuple[float, int]] = {}
    sem_inscricao: list[int] = []
    fora_da_planilha: list[int] = []
    for pagina in range(1, total + 1):
        encontradas = inscricoes_por_pagina.get(pagina, set())
        if not encontradas:
            sem_inscricao.append(pagina)
        conhecidas = [
            posicao_na_planilha[inscricao]
            for inscricao in encontradas
            if inscricao in posicao_na_planilha
        ]
        if conhecidas:
            chave[pagina] = (min(conhecidas), pagina)
        else:
            if encontradas:
                fora_da_planilha.append(pagina)
            chave[pagina] = (float("inf"), pagina)

    ordem = sorted(range(1, total + 1), key=lambda pagina: chave[pagina])
    return ordem, sem_inscricao, fora_da_planilha


def _hash_pagina(pagina: pymupdf.Page) -> str:
    """Impressao digital do desenho da pagina (usada para conferir a copia)."""
    pixmap = pagina.get_pixmap(
        dpi=DPI_CONFERENCIA, colorspace=pymupdf.csGRAY, alpha=False
    )
    return hashlib.sha256(pixmap.samples).hexdigest()


def _conferir_copia(origem: Path, destino: Path, ordem: list[int]) -> str | None:
    """Confere se cada pagina da copia reproduz a pagina original esperada.

    A comparacao e' do desenho das paginas (pixmap em baixa resolucao), nao dos
    bytes do arquivo: o PDF e' reescrito, mas o conteudo de cada pagina tem de
    ser o mesmo. Devolve a descricao do primeiro problema encontrado, ou
    ``None`` quando a copia esta' correta.
    """
    with pymupdf.open(origem) as entrada, pymupdf.open(destino) as copia:
        if copia.page_count != len(ordem):
            return f"o PDF gerado tem {copia.page_count} pagina(s), esperado {len(ordem)}"
        for posicao, pagina in enumerate(ordem, start=1):
            if _hash_pagina(entrada[pagina - 1]) != _hash_pagina(copia[posicao - 1]):
                return (
                    f"a pagina {posicao} da copia nao corresponde a pagina "
                    f"{pagina} do original"
                )
    return None


def gerar_pdf_reordenado(
    caminho_pdf: str | Path,
    destino_pdf: str | Path,
    inscricoes: Iterable[str],
    leituras: Iterable[Leitura] | None = None,
    verificar: bool = True,
    avisar: bool = True,
) -> Reordenacao:
    """Grava uma copia do PDF com as paginas na ordem das inscricoes dadas.

    Apenas a ordem muda: cada pagina e' copiada como esta' (``insert_pdf``), sem
    rasterizar, recomprimir imagens ou alterar o conteudo, e os metadados do
    arquivo original sao mantidos. Com ``verificar``, a copia e' conferida
    pagina a pagina antes de a funcao retornar; se algo nao bater, o arquivo
    gerado e' apagado e o problema vira excecao.
    """
    origem = Path(caminho_pdf)
    destino = Path(destino_pdf)
    ordem, sem_inscricao, fora_da_planilha = ordem_das_paginas(
        origem, inscricoes, leituras
    )

    destino.parent.mkdir(parents=True, exist_ok=True)
    with pymupdf.open(origem) as entrada:
        saida = pymupdf.open()
        try:
            for pagina in ordem:
                saida.insert_pdf(entrada, from_page=pagina - 1, to_page=pagina - 1)
            saida.set_metadata(entrada.metadata or {})
            xml = entrada.get_xml_metadata()
            if xml:
                saida.set_xml_metadata(xml)
            saida.save(destino, garbage=0, deflate=False)
        finally:
            saida.close()

    reordenacao = Reordenacao(origem, destino, ordem, sem_inscricao, fora_da_planilha)

    if avisar:
        for pagina in sem_inscricao:
            print(
                f"aviso: {origem.name}, pagina {pagina}: sem inscricao reconhecida; "
                "mantida no fim do PDF.",
                file=sys.stderr,
            )
        for pagina in fora_da_planilha:
            print(
                f"aviso: {origem.name}, pagina {pagina}: inscricao fora da planilha; "
                "mantida no fim do PDF.",
                file=sys.stderr,
            )

    if verificar:
        problema = _conferir_copia(origem, destino, ordem)
        if problema is not None:
            destino.unlink(missing_ok=True)
            raise RuntimeError(f"copia descartada: {problema}")

    return reordenacao


def _caminhos_tesseract() -> Iterator[Path]:
    """Caminhos testados, em ordem de prioridade, para achar o tesseract.

    Comeca pela variavel de ambiente (que tambem serve no Linux) e pelo PATH;
    depois vem os diretorios em que o instalador do Windows coloca o executavel,
    montados a partir das variaveis de ambiente da propria instalacao.
    """
    configurado = os.environ.get(VARIAVEL_TESSERACT, "").strip()
    if configurado:
        yield Path(configurado).expanduser()

    encontrado = shutil.which("tesseract")
    if encontrado:
        yield Path(encontrado)

    for variaveis, partes in CAMINHOS_TESSERACT:
        bases = [os.environ.get(variavel, "") for variavel in variaveis]
        if all(bases):
            yield Path(*bases, *partes)

    yield from CAMINHOS_TESSERACT_FIXOS


def localizar_tesseract() -> Path | None:
    """Caminho do executavel do tesseract, ou ``None`` quando nao ha instalacao."""
    for caminho in _caminhos_tesseract():
        if caminho.is_file():
            return caminho
    return None


def configurar_tesseract() -> Path | None:
    """Aponta o pytesseract para o executavel encontrado (Windows inclusive).

    Sem essa configuracao o pytesseract chama apenas ``tesseract``, que no
    Windows falha porque o instalador nao acrescenta a pasta ao PATH.
    """
    caminho = localizar_tesseract()
    if caminho is not None:
        pytesseract.pytesseract.tesseract_cmd = str(caminho)
    return caminho


def verificar_tesseract() -> bool:
    """Confere se o binario do tesseract esta' disponivel para o pytesseract."""
    configurar_tesseract()
    try:
        pytesseract.get_tesseract_version()
    except (pytesseract.TesseractNotFoundError, OSError):
        print(MENSAGEM_TESSERACT, file=sys.stderr)
        return False
    return True


def criar_pastas_padrao(pastas: Iterable[Path] | None = None) -> list[Path]:
    """Garante as pastas de trabalho do programa, criando as que faltarem.

    Na inicializacao (CLI e janela) sao verificadas ``redacao`` (PDFs),
    ``ensalados`` (planilhas) e ``resultado`` (planilhas geradas): a pasta ausente
    e' criada, para o usuario so' ter o trabalho de colocar os arquivos dentro.
    Quando a pasta nao pode ser criada (por exemplo, sem permissao de escrita no
    diretorio do script), o aviso vai para o stderr e o programa continua — os
    caminhos ainda podem ser apontados na linha de comando ou na janela.

    Devolve as pastas que foram criadas nesta chamada.
    """
    alvos = (
        list(pastas)
        if pastas is not None
        else [PASTA_PADRAO, PASTA_PLANILHA_PADRAO, PASTA_RESULTADO_PADRAO]
    )
    criadas: list[Path] = []
    for pasta in alvos:
        if pasta.is_dir():
            continue
        try:
            pasta.mkdir(parents=True, exist_ok=True)
        except OSError as erro:
            print(
                f"aviso: nao foi possivel criar a pasta {pasta}: {erro}",
                file=sys.stderr,
            )
            continue
        criadas.append(pasta)
    return criadas


def _linhas_situacao(documento: Documento) -> list[str]:
    """Linhas da segunda listagem: totais e quem deixou a folha em branco."""
    em_branco = documento.em_branco
    linhas = [
        f"{SITUACAO_COM_REDACAO}: {len(documento.com_redacao)} candidato(s)",
        f"{SITUACAO_EM_BRANCO}: {len(em_branco)} candidato(s)",
    ]
    linhas.extend(
        f"  {redacao.inscricao} (pagina {redacao.pagina})" for redacao in em_branco
    )
    return linhas


def _salvar_situacoes(destino: Path, resultados: Iterable[tuple[Path, Documento]]) -> None:
    """Grava a situacao de cada candidato em CSV (um registro por candidato)."""
    destino.parent.mkdir(parents=True, exist_ok=True)
    with destino.open("w", newline="", encoding="utf-8") as arquivo_csv:
        escritor = csv.writer(arquivo_csv)
        escritor.writerow(["arquivo", "inscricao", "pagina", "situacao"])
        for pdf, documento in resultados:
            for redacao in documento.redacoes:
                situacao = (
                    SITUACAO_COM_REDACAO if redacao.com_redacao else SITUACAO_EM_BRANCO
                )
                escritor.writerow([pdf.name, redacao.inscricao, redacao.pagina, situacao])


def _rotulo_redacao(redacao: Redacao | None) -> str:
    """Situacao da redacao no relatorio ("-" quando o candidato nao esta no PDF)."""
    if redacao is None:
        return "-"
    return SITUACAO_COM_REDACAO if redacao.com_redacao else SITUACAO_EM_BRANCO


def _rotulo_ordem(esperada: str | None, lida: str | None) -> str:
    """Veredito de uma posicao da conferencia."""
    if lida is None:
        return ORDEM_FALTANDO
    if esperada is None:
        return ORDEM_SOBRANDO
    return ORDEM_OK if esperada == lida else ORDEM_FORA_DE_ORDEM


def conferir_lote(
    resultados: list[tuple[Path, Documento]],
    planilhas: list[Path],
    total_pdfs: int,
) -> list[Conferencia]:
    """Conferencia de cada PDF lido contra a planilha correspondente."""
    if not planilhas:
        return []

    inscricoes_por_planilha: dict[Path, list[str]] = {}
    conferencias: list[Conferencia] = []
    for pdf, documento in resultados:
        planilha = _escolher_planilha(pdf, planilhas, total_pdfs)
        if planilha is None:
            continue
        if planilha not in inscricoes_por_planilha:
            inscricoes_por_planilha[planilha] = ler_inscricoes_planilha(planilha)
        if not inscricoes_por_planilha[planilha]:
            continue
        conferencias.append(
            Conferencia(planilha, pdf, inscricoes_por_planilha[planilha], documento)
        )
    return conferencias


def _linhas_conferencia(conferencia: Conferencia) -> list[str]:
    """Relatorio final: planilha x PDF, redacao e veredito de quantidade/ordem."""
    posicoes = conferencia.posicoes
    largura_planilha = max([len("PLANILHA"), *(len(a or "-") for _, a, _ in posicoes)])
    largura_pdf = max([len("PDF"), *(len(b or "-") for _, _, b in posicoes)])

    linhas = [
        f"{'#':>4}  {'PLANILHA':<{largura_planilha}}  {'PDF':<{largura_pdf}}  REDACAO"
    ]
    for posicao, esperada, lida in posicoes:
        redacao = conferencia.documento.redacao_de(esperada or lida or "")
        marca = _rotulo_ordem(esperada, lida)
        alerta = "" if marca == ORDEM_OK else f"  [{marca}]"
        linhas.append(
            f"{posicao:>4}  {(esperada or '-'):<{largura_planilha}}  "
            f"{(lida or '-'):<{largura_pdf}}  {_rotulo_redacao(redacao)}{alerta}"
        )

    total_planilha = len(conferencia.inscricoes)
    total_pdf = len(conferencia.documento.inscricoes)
    linhas.append("")
    linhas.append(
        f"Quantidade: {total_planilha} na planilha, {total_pdf} no PDF - "
        f"{'OK' if conferencia.quantidade_ok else 'DIVERGENTE'}"
    )
    linhas.extend(
        f"  faltando no PDF: {inscricao}" for inscricao in conferencia.faltando
    )
    linhas.extend(
        f"  sobrando no PDF: {inscricao}" for inscricao in conferencia.sobrando
    )

    if conferencia.fora_de_ordem:
        divergentes = ", ".join(
            str(posicao) for posicao, _, _ in conferencia.fora_de_ordem
        )
        linhas.append(f"Ordem: divergente nas posicoes {divergentes} - DIVERGENTE")
        linhas.extend(
            f"  posicao {posicao}: planilha {esperada}, PDF {lida}"
            for posicao, esperada, lida in conferencia.fora_de_ordem
        )
    elif conferencia.quantidade_ok:
        linhas.append("Ordem: igual a da planilha - OK")
    else:
        linhas.append(
            "Ordem: posicoes comuns na ordem da planilha, mas as quantidades"
            " sao diferentes - DIVERGENTE"
        )

    em_branco = conferencia.documento.em_branco
    resumo = f"{SITUACAO_EM_BRANCO}: {len(em_branco)} candidato(s)"
    if em_branco:
        resumo += " - " + ", ".join(redacao.inscricao for redacao in em_branco)
    linhas.append(resumo)
    return linhas


def _salvar_conferencias(destino: Path, conferencias: Iterable[Conferencia]) -> None:
    """Grava a conferencia posicao a posicao em CSV."""
    destino.parent.mkdir(parents=True, exist_ok=True)
    with destino.open("w", newline="", encoding="utf-8") as arquivo_csv:
        escritor = csv.writer(arquivo_csv)
        escritor.writerow(
            [
                "arquivo",
                "planilha",
                "posicao",
                "inscricao_planilha",
                "inscricao_pdf",
                "ordem",
                "redacao",
            ]
        )
        for conferencia in conferencias:
            for posicao, esperada, lida in conferencia.posicoes:
                redacao = conferencia.documento.redacao_de(esperada or lida or "")
                escritor.writerow(
                    [
                        conferencia.pdf.name,
                        conferencia.planilha.name,
                        posicao,
                        esperada or "",
                        lida or "",
                        _rotulo_ordem(esperada, lida),
                        _rotulo_redacao(redacao),
                    ]
                )


# ------------------------------------------------ planilha de resultado (.xlsx)


def _rotulo_coluna(indice: int) -> str:
    """Rotulo da coluna do Excel (0 -> A, 25 -> Z, 26 -> AA)."""
    rotulo = ""
    indice += 1
    while indice:
        indice, resto = divmod(indice - 1, 26)
        rotulo = chr(ord("A") + resto) + rotulo
    return rotulo


def _nome_aba(nome: str, usados: Iterable[str]) -> str:
    """Nome de aba valido e unico: sem caracteres proibidos e ate 31 letras."""
    usados = list(usados)
    limpo = CARACTERES_INVALIDOS_ABA.sub("-", nome).strip()[:LIMITE_NOME_ABA]
    limpo = limpo or ABA_RESUMO
    final, numero = limpo, 2
    while final in usados:
        sufixo = f" ({numero})"
        final = limpo[: LIMITE_NOME_ABA - len(sufixo)] + sufixo
        numero += 1
    return final


def _atributo_xml(texto: str) -> str:
    """Texto pronto para um atributo XML (aspas e ``&`` escapados)."""
    return _escapar_xml(texto, {'"': "&quot;"})


def _celula_xml(referencia: str, valor: object, negrito: bool = False) -> str:
    """Celula da aba: texto embutido, numero ou booleano.

    Celulas vazias nao sao escritas, exceto no cabecalho: ali a celula vazia
    ainda precisa existir para herdar o negrito.
    """
    estilo = ' s="1"' if negrito else ""
    if isinstance(valor, bool):
        return f'<c r="{referencia}"{estilo} t="b"><v>{int(valor)}</v></c>'
    if isinstance(valor, (int, float)):
        return f'<c r="{referencia}"{estilo}><v>{valor}</v></c>'
    texto = "" if valor is None else str(valor)
    if not texto:
        return f'<c r="{referencia}"{estilo}/>' if negrito else ""
    escapado = _escapar_xml(texto)
    espacos = ' xml:space="preserve"' if escapado != escapado.strip() else ""
    return (
        f'<c r="{referencia}"{estilo} t="inlineStr">'
        f"<is><t{espacos}>{escapado}</t></is></c>"
    )


def _aba_xml(linhas: list[list[object]], larguras: list[int]) -> bytes:
    """XML de uma aba: cabecalho em negrito, linha 1 fixa e colunas medidas."""
    colunas = "".join(
        f'<col min="{indice}" max="{indice}" width="{largura}" customWidth="1"/>'
        for indice, largura in enumerate(larguras, start=1)
    )
    linhas_xml = [
        f'<row r="{numero}">'
        + "".join(
            _celula_xml(
                f"{_rotulo_coluna(coluna)}{numero}", valor, negrito=numero == 1
            )
            for coluna, valor in enumerate(linha)
        )
        + "</row>"
        for numero, linha in enumerate(linhas, start=1)
    ]

    if len(linhas) > 1:
        congelar = (
            '<sheetViews><sheetView workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" '
            'state="frozen"/></sheetView></sheetViews>'
        )
    else:
        congelar = '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'

    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{_URI_PLANILHA}">'
        f'{congelar}<sheetFormatPr defaultRowHeight="15"/>'
        f"<cols>{colunas}</cols>"
        f"<sheetData>{''.join(linhas_xml)}</sheetData>"
        "</worksheet>"
    )
    return xml.encode("utf-8")


def _estilos_xml() -> bytes:
    """Estilos minimos: fonte normal e negrito (cabecalho das abas)."""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<styleSheet xmlns="{_URI_PLANILHA}">'
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/>'
        "<diagonal/></border></borders>"
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" '
        'borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" '
        'xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" '
        'xfId="0" applyFont="1"/></cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" '
        'builtinId="0"/></cellStyles>'
        "</styleSheet>"
    ).encode("utf-8")


def _workbook_xml(nomes: list[str]) -> bytes:
    """Indice de abas do arquivo, com o nome e o id de cada parte."""
    abas = "".join(
        f'<sheet name="{_atributo_xml(nome)}" sheetId="{indice}" '
        f'r:id="rId{indice}"/>'
        for indice, nome in enumerate(nomes, start=1)
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<workbook xmlns="{_URI_PLANILHA}" xmlns:r="{_URI_RELACOES}">'
        f"<sheets>{abas}</sheets></workbook>"
    ).encode("utf-8")


def _relacoes_workbook(nomes: list[str]) -> bytes:
    """Relacionamentos do workbook: uma parte por aba e os estilos."""
    abas = "".join(
        f'<Relationship Id="rId{indice}" Type="{_URI_RELACOES}/worksheet" '
        f'Target="worksheets/sheet{indice}.xml"/>'
        for indice in range(1, len(nomes) + 1)
    )
    estilos = (
        f'<Relationship Id="rId{len(nomes) + 1}" Type="{_URI_RELACOES}/styles" '
        'Target="styles.xml"/>'
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{_NS_PACOTE}">{abas}{estilos}</Relationships>'
    ).encode("utf-8")


def _relacoes_pacote() -> bytes:
    """Relacionamento raiz do pacote: aponta o workbook."""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{_NS_PACOTE}">'
        f'<Relationship Id="rId1" Type="{_URI_RELACOES}/officeDocument" '
        'Target="xl/workbook.xml"/></Relationships>'
    ).encode("utf-8")


def _tipos_conteudo(nomes: list[str]) -> bytes:
    """Tipos de conteudo do pacote (workbook, estilos e cada aba)."""
    abas = "".join(
        f'<Override PartName="/xl/worksheets/sheet{indice}.xml" '
        f'ContentType="{_NS_TIPO_ABA}"/>'
        for indice in range(1, len(nomes) + 1)
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Types xmlns="{_NS_CONTEUDO}">'
        '<Default Extension="rels" ContentType="application/'
        'vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        f'<Override PartName="/xl/workbook.xml" ContentType="{_NS_TIPO_PLANILHA}"/>'
        f'<Override PartName="/xl/styles.xml" ContentType="{_NS_TIPO_ESTILOS}"/>'
        f"{abas}</Types>"
    ).encode("utf-8")


def salvar_planilha(
    destino: str | Path,
    abas: Iterable[tuple[str, list[list[object]], list[int]]],
) -> Path:
    """Grava um .xlsx com as abas dadas e devolve o caminho do arquivo.

    ``abas`` e' uma sequencia de ``(nome, linhas, larguras)``: cada linha e' uma
    lista de valores (texto, numero ou booleano) e a primeira linha de cada aba
    vira o cabecalho em negrito. O pacote OOXML e' escrito do zero com
    ``zipfile`` e ``xml.sax.saxutils``, sem dependencias novas; um arquivo de
    mesmo nome e' substituido.
    """
    caminho = Path(destino)
    caminho.parent.mkdir(parents=True, exist_ok=True)

    preparadas: list[tuple[str, list[list[object]], list[int]]] = []
    nomes: list[str] = []
    for nome, linhas, larguras in abas:
        nome_unico = _nome_aba(nome, nomes)
        nomes.append(nome_unico)
        preparadas.append((nome_unico, list(linhas), list(larguras)))
    if not preparadas:
        preparadas = [(ABA_RESUMO, [], [24])]
        nomes = [ABA_RESUMO]

    with zipfile.ZipFile(caminho, "w", zipfile.ZIP_DEFLATED) as pacote:
        pacote.writestr("[Content_Types].xml", _tipos_conteudo(nomes))
        pacote.writestr("_rels/.rels", _relacoes_pacote())
        pacote.writestr("xl/workbook.xml", _workbook_xml(nomes))
        pacote.writestr("xl/_rels/workbook.xml.rels", _relacoes_workbook(nomes))
        pacote.writestr("xl/styles.xml", _estilos_xml())
        for indice, (_, linhas, larguras) in enumerate(preparadas, start=1):
            pacote.writestr(
                f"xl/worksheets/sheet{indice}.xml", _aba_xml(linhas, larguras)
            )
    return caminho


def _abas_resultado(
    pdf: Path,
    documento: Documento,
    conferencia: Conferencia | None,
) -> list[tuple[str, list[list[object]], list[int]]]:
    """Conteudo da planilha de resultado: resumo, conferencia/folhas e brancos."""
    if conferencia is not None:
        planilha: object = conferencia.planilha.name
        total_planilha: object = len(conferencia.inscricoes)
        quantidade = "OK" if conferencia.quantidade_ok else "DIVERGENTE"
        ordem = "OK" if conferencia.ordem_ok else "DIVERGENTE"
    else:
        planilha = "nao informada"
        total_planilha = "-"
        quantidade = ordem = "nao conferido"

    resumo: list[list[object]] = [
        ["ITEM", "VALOR"],
        ["ARQUIVO", pdf.name],
        ["PLANILHA", planilha],
        ["INSCRIÇÕES NO PDF", len(documento.inscricoes)],
        ["INSCRIÇÕES NA PLANILHA", total_planilha],
        ["QUANTIDADE", quantidade],
        ["ORDEM", ordem],
        [SITUACAO_COM_REDACAO, len(documento.com_redacao)],
        [SITUACAO_EM_BRANCO, len(documento.em_branco)],
    ]

    if conferencia is not None:
        detalhe: list[list[object]] = [
            [
                "#",
                "INSCRIÇÃO NA PLANILHA",
                "INSCRIÇÃO NO PDF",
                "PÁGINA",
                "REDAÇÃO",
                "ORDEM",
            ]
        ]
        for posicao, esperada, lida in conferencia.posicoes:
            redacao = conferencia.documento.redacao_de(esperada or lida or "")
            detalhe.append(
                [
                    posicao,
                    esperada or "-",
                    lida or "-",
                    redacao.pagina if redacao is not None else "-",
                    _rotulo_redacao(redacao),
                    _rotulo_ordem(esperada, lida),
                ]
            )
        nome_detalhe, larguras = ABA_CONFERENCIA, [6, 23, 23, 9, 15, 17]
    else:
        detalhe = [["#", "INSCRIÇÃO", "PÁGINA", "REDAÇÃO"]]
        for indice, redacao in enumerate(documento.redacoes, start=1):
            detalhe.append(
                [indice, redacao.inscricao, redacao.pagina, _rotulo_redacao(redacao)]
            )
        nome_detalhe, larguras = ABA_FOLHAS, [6, 23, 9, 15]

    brancos: list[list[object]] = [["#", "INSCRIÇÃO", "PÁGINA"]]
    brancos.extend(
        [indice, redacao.inscricao, redacao.pagina]
        for indice, redacao in enumerate(documento.em_branco, start=1)
    )

    return [
        (ABA_RESUMO, resumo, [30, 60]),
        (nome_detalhe, detalhe, larguras),
        (ABA_BRANCOS, brancos, [6, 23, 9]),
    ]


def salvar_resultado(
    caminho_pdf: str | Path,
    documento: Documento,
    conferencia: Conferencia | None = None,
    pasta: str | Path | None = None,
) -> Path:
    """Grava a planilha de resultado do PDF e devolve o caminho do arquivo.

    O arquivo fica na pasta de resultados (``resultado`` por padrao) com o mesmo
    nome do PDF de entrada; um resultado anterior de mesmo nome e' substituido.
    """
    pdf = Path(caminho_pdf)
    destino = (
        Path(pasta) if pasta is not None else PASTA_RESULTADO_PADRAO
    ) / f"{pdf.stem}{EXTENSAO_RESULTADO}"
    return salvar_planilha(destino, _abas_resultado(pdf, documento, conferencia))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Extrai as inscricoes (CAN-XXXXXX-PUCGO) das folhas de redacao em PDF, "
            "informa quais candidatos deixaram a redacao em branco e confere a "
            "quantidade e a ordem das inscricoes com a planilha de inscritos."
        )
    )
    parser.add_argument(
        "pasta",
        nargs="?",
        default=str(PASTA_PADRAO),
        help=(
            "pasta com os PDFs, ou um arquivo PDF "
            "(padrao: pasta 'redacao' ao lado deste script)"
        ),
    )
    parser.add_argument(
        "--planilha",
        type=Path,
        help=(
            "planilha .xlsx/.xlsm com a ordem correta das inscricoes "
            "(padrao: a planilha da pasta 'ensalados')"
        ),
    )
    parser.add_argument(
        "--saida",
        type=Path,
        help="arquivo .txt onde salvar a lista de inscricoes na ordem de aparicao",
    )
    parser.add_argument(
        "--saida-situacao",
        type=Path,
        help="arquivo .csv onde salvar a situacao da redacao de cada candidato",
    )
    parser.add_argument(
        "--saida-conferencia",
        type=Path,
        help="arquivo .csv onde salvar a conferencia de quantidade e ordem",
    )
    parser.add_argument(
        "--resultado",
        type=Path,
        help=(
            "pasta onde salvar a planilha de resultado em Excel, uma por PDF "
            "(padrao: pasta 'resultado' ao lado deste script)"
        ),
    )
    args = parser.parse_args(argv)

    # Pastas de trabalho (redacao/ensalados/resultado): criadas na inicializacao
    # quando faltarem, para o usuario so' precisar colocar os arquivos dentro.
    criar_pastas_padrao()

    if not verificar_tesseract():
        return 1

    pasta = Path(args.pasta)
    arquivos_pdf = localizar_pdfs(pasta)
    if not arquivos_pdf:
        if pasta.exists():
            print(f"Nenhum arquivo PDF encontrado em {pasta}.", file=sys.stderr)
        else:
            print(f"Pasta nao encontrada: {pasta}", file=sys.stderr)
        return 1

    planilhas = localizar_planilhas(args.planilha)

    todas: list[str] = []
    resultados: list[tuple[Path, Documento]] = []

    for arquivo in arquivos_pdf:
        print(f"\n{arquivo.name}\n")

        try:
            documento = analisar_documento(arquivo)
        except Exception as erro:  # PDF corrompido/protegido nao interrompe o lote
            print(f"erro: nao foi possivel ler {arquivo.name}: {erro}", file=sys.stderr)
            continue

        if not documento.inscricoes:
            print("(nenhuma inscricao encontrada)", file=sys.stderr)

        for inscricao in documento.inscricoes:
            print(inscricao)

        todas.extend(documento.inscricoes)
        resultados.append((arquivo, documento))

    print(f"\nTotal: {len(todas)} inscricao(oes) em {len(arquivos_pdf)} arquivo(s).")

    conferencias = conferir_lote(resultados, planilhas, len(arquivos_pdf))

    if args.saida:
        args.saida.parent.mkdir(parents=True, exist_ok=True)
        args.saida.write_text("\n".join(todas) + "\n", encoding="utf-8")
        print(f"Lista salva em {args.saida}")

    if resultados:
        print("\nSituacao das redacoes:")
        for arquivo, documento in resultados:
            print(f"\n{arquivo.name}")
            for linha in _linhas_situacao(documento):
                print(linha)

        com_redacao = sum(len(documento.com_redacao) for _, documento in resultados)
        em_branco = sum(len(documento.em_branco) for _, documento in resultados)
        print(
            f"\nResumo: {com_redacao} candidato(s) com redacao, "
            f"{em_branco} em branco."
        )

    if conferencias:
        print("\nConferencia com a planilha:")
        for conferencia in conferencias:
            print(f"\n{conferencia.pdf.name}  x  {conferencia.planilha.name}")
            for linha in _linhas_conferencia(conferencia):
                print(linha)

        corretas = sum(1 for conferencia in conferencias if conferencia.ok)
        print(
            f"\nConferencia: {len(conferencias)} arquivo(s) conferido(s), "
            f"{corretas} com quantidade e ordem corretas, "
            f"{len(conferencias) - corretas} com divergencia(s)."
        )

    if args.saida_situacao:
        _salvar_situacoes(args.saida_situacao, resultados)
        print(f"Situacao salva em {args.saida_situacao}")

    if args.saida_conferencia:
        if conferencias:
            _salvar_conferencias(args.saida_conferencia, conferencias)
            print(f"Conferencia salva em {args.saida_conferencia}")
        else:
            print(
                "aviso: conferencia nao gerada: nenhuma planilha foi lida.",
                file=sys.stderr,
            )

    por_pdf = {conferencia.pdf: conferencia for conferencia in conferencias}
    pasta_resultado = args.resultado or PASTA_RESULTADO_PADRAO
    geradas: list[Path] = []
    for arquivo, documento in resultados:
        try:
            geradas.append(
                salvar_resultado(
                    arquivo, documento, por_pdf.get(arquivo), pasta_resultado
                )
            )
        except (OSError, ValueError) as erro:
            print(
                f"aviso: nao foi possivel salvar a planilha de resultado de "
                f"{arquivo.name}: {erro}",
                file=sys.stderr,
            )

    if geradas:
        print("\nPlanilha(s) de resultado:")
        for destino in geradas:
            print(f"  {destino}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
