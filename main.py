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

Uso:
    python main.py                  # le os PDFs da pasta "redacao"
    python main.py outra_pasta      # le os PDFs da pasta informada
    python main.py --saida lista.txt
    python main.py --saida-situacao situacao.csv
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
from collections.abc import Iterable, Iterator
from io import BytesIO
from pathlib import Path
from typing import NamedTuple

import pymupdf
import pytesseract
from PIL import Image, ImageFilter, ImageOps

PASTA_PADRAO = Path(__file__).resolve().parent / "redacao"

# Idioma do OCR: os dados procurados (CAN, 6 digitos e PUCGO) sao alfanumericos
# e o modelo "eng" e o que vem por padrao na instalacao do tesseract.
IDIOMA_OCR = "eng"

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
    """Resultado da leitura de um PDF: inscricoes e situacao das redacoes."""

    inscricoes: list[str]
    redacoes: list[Redacao]

    @property
    def com_redacao(self) -> list[Redacao]:
        return [redacao for redacao in self.redacoes if redacao.com_redacao]

    @property
    def em_branco(self) -> list[Redacao]:
        return [redacao for redacao in self.redacoes if not redacao.com_redacao]


def _compactar(texto: str) -> str:
    """Remove espacos, pontuacao e acentos, mantendo apenas A-Z e 0-9."""
    return re.sub(r"[^0-9A-Z]", "", texto.upper())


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
    )


def _verificar_tesseract() -> bool:
    try:
        pytesseract.get_tesseract_version()
    except pytesseract.TesseractNotFoundError:
        print(
            "Tesseract nao encontrado. Instale o binario (ex.: sudo dnf install tesseract)",
            file=sys.stderr,
        )
        return False
    return True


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


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Extrai as inscricoes (CAN-XXXXXX-PUCGO) das folhas de redacao em PDF "
            "e informa quais candidatos deixaram a redacao em branco."
        )
    )
    parser.add_argument(
        "pasta",
        nargs="?",
        default=str(PASTA_PADRAO),
        help="pasta com os PDFs (padrao: pasta 'redacao' ao lado deste script)",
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
    args = parser.parse_args(argv)

    if not _verificar_tesseract():
        return 1

    pasta = Path(args.pasta)
    if not pasta.is_dir():
        print(f"Pasta nao encontrada: {pasta}", file=sys.stderr)
        return 1

    arquivos_pdf = sorted(
        (arquivo for arquivo in pasta.glob("*.pdf") if arquivo.is_file()),
        key=lambda arquivo: arquivo.name.lower(),
    )

    if not arquivos_pdf:
        print(f"Nenhum arquivo PDF encontrado em {pasta}.", file=sys.stderr)
        return 1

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

    if args.saida_situacao:
        _salvar_situacoes(args.saida_situacao, resultados)
        print(f"Situacao salva em {args.saida_situacao}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
