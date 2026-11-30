"""Interface grafica (CustomTkinter) para conferir as inscricoes das redacoes.

A tela reaproveita o leitor do ``main.py`` e cobre o fluxo inteiro:

* a analise usa **apenas os arquivos escolhidos**: os PDFs listados no campo
  (um ou mais, separados por ``;``) e a planilha ``.xlsx``/``.xlsm`` apontada. A
  pasta de entrada nao e' varrida: PDF que nao estiver no campo fica de fora, e
  so' os PDFs analisados geram planilha de resultado;
* a leitura roda em segundo plano (o OCR leva alguns segundos por folha) e o
  resultado aparece em cartoes de resumo, na lista de redacoes em branco e na
  tabela posicao a posicao (planilha x PDF);
* a cada analise, cada PDF ganha uma planilha de resultado em Excel na pasta
  ``resultado`` (abas *Resumo*, *Conferência*/*Folhas* e *Redações em branco*),
  a mesma que o ``main.py`` grava na linha de comando;
* quando as folhas estao fora de ordem, o usuario gera uma copia do PDF com as
  paginas na ordem da planilha e escolhe, na hora, onde salvar a copia. So' a
  ordem muda: as paginas sao copiadas como estao, sem perda de qualidade e sem
  alterar os dados;
* cada posicao da conferencia tem um botao que copia a inscricao com um clique,
  e as redacoes em branco aparecem destacadas nas listas;
* o rodape mostra os arquivos escolhidos no momento (PDF e planilha) e, durante
  a leitura, o andamento com uma animacao simples.

As mensagens que o ``main.py`` escreve no stderr sao capturadas e mostradas na
aba "Avisos".

Uso:
    python interface.py
"""

from __future__ import annotations

import contextlib
import io
import os
import queue
import subprocess
import sys
import threading
from pathlib import Path
from tkinter import filedialog, messagebox
from typing import Callable, NamedTuple

import customtkinter as ctk

import main as nucleo

TITULO = "OrdenaCom - Conferencia das redacoes"
GEOMETRIA = "1220x800"
TAMANHO_MINIMO = (1060, 700)
LARGURA_ENTRADA = 430
INTERVALO_FILA_MS = 80

# Separador dos caminhos listados no campo dos PDFs (o mesmo do PATH no Windows;
# aceito tambem no Linux, onde ";" praticamente nao aparece em nome de arquivo).
SEPARADOR_CAMINHOS = ";"
EXTENSAO_PDF = ".pdf"

# Cores no formato (claro, escuro) do CustomTkinter.
Cor = tuple[str, str]

COR_CARTAO = ("#ffffff", "#1e1e1e")
COR_BORDA = ("#d8dde5", "#333a45")
COR_SUAVE = ("#5b6573", "#9aa5b4")
COR_SUCESSO = ("#0f7a3d", "#5cdb8f")
COR_FALHA = ("#b3261e", "#ff8f86")
COR_ALERTA = ("#8a5a00", "#f5c451")
COR_BOTAO = ("#e6eaf0", "#2f3641")
COR_BOTAO_ATIVO = ("#d3d9e3", "#3c4553")

FUNDO_TEXTO = ("#f6f8fa", "#151515")
COR_LINHA_ALERTA = ("#fdf0cd", "#3b3421")

# Animacao do rodape enquanto a leitura roda: um "giro" simples no inicio da
# mensagem, trocado a cada INTERVALO_ANIMACAO_MS.
INTERVALO_ANIMACAO_MS = 130
QUADROS_ANIMACAO = ("|", "/", "-", "\\")


class ErroDeEntrada(Exception):
    """Problema nos caminhos informados, com mensagem pronta para a tela."""


class Cartao(NamedTuple):
    """Cartao de resumo: valor grande e uma linha de detalhe."""

    valor: ctk.CTkLabel
    detalhe: ctk.CTkLabel


class Linha(NamedTuple):
    """Linha da tabela de posicoes.

    ``celulas`` sao os textos de cada coluna (com a cor, quando houver);
    ``copia`` e' a inscricao do botao de copiar (``None`` esconde o botao) e
    ``alerta`` destaca a linha inteira (redacao em branco).
    """

    celulas: list[tuple[str, Cor | None]]
    copia: str | None = None
    alerta: bool = False


class Aplicativo(ctk.CTk):
    """Janela principal: entrada dos arquivos, resultado e reordenacao."""

    def __init__(self) -> None:
        super().__init__()
        ctk.set_appearance_mode("System")
        ctk.set_default_color_theme("blue")

        self.title(TITULO)
        self.geometry(GEOMETRIA)
        self.minsize(*TAMANHO_MINIMO)

        self._fila: queue.Queue[Callable[[], None]] = queue.Queue()
        self._ocupado = False
        self._pdfs: list[Path] = []
        self._documentos: dict[Path, nucleo.Documento] = {}
        self._conferencias: dict[Path, nucleo.Conferencia] = {}
        self._avisos = ""
        self._pdf_atual: Path | None = None
        self._arquivo_gerado: Path | None = None
        self._pasta_destino: Path | None = None
        self._resultados: list[Path] = []
        self._pasta_pdfs = nucleo.PASTA_PADRAO
        # Rodape: ultima mensagem escrita, quadro atual da animacao e o id do
        # ``after`` que a mantem girando durante a leitura.
        self._mensagem_status = ""
        self._quadro_animacao = 0
        self._animacao: str | None = None
        # Pastas de trabalho (redacao/ensalados/resultado): criadas na abertura,
        # antes de montar os campos (o padrao da planilha depende de ensalados/).
        self._pastas_criadas = nucleo.criar_pastas_padrao()

        self._configurar_fontes()
        self._montar()
        self._mostrar_pdf(None)
        self.protocol("WM_DELETE_WINDOW", self._ao_fechar)
        self.after(INTERVALO_FILA_MS, self._processar_fila)

    # ------------------------------------------------------------------ layout

    def _configurar_fontes(self) -> None:
        self.fonte_titulo = ctk.CTkFont(size=22, weight="bold")
        self.fonte_subtitulo = ctk.CTkFont(size=12)
        self.fonte_secao = ctk.CTkFont(size=11, weight="bold")
        self.fonte_corpo = ctk.CTkFont(size=13)
        self.fonte_botao = ctk.CTkFont(size=13, weight="bold")
        self.fonte_pequena = ctk.CTkFont(size=12)
        self.fonte_rotulo = ctk.CTkFont(size=11, weight="bold")
        self.fonte_valor = ctk.CTkFont(size=22, weight="bold")

    def _montar(self) -> None:
        self.grid_columnconfigure(0, minsize=LARGURA_ENTRADA, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._montar_cabecalho()
        self._montar_entrada()
        self._montar_resultado()

    def _montar_cabecalho(self) -> None:
        cabecalho = ctk.CTkFrame(self, fg_color="transparent")
        cabecalho.grid(row=0, column=0, columnspan=2, sticky="ew", padx=20, pady=(16, 10))
        cabecalho.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            cabecalho, text="OrdenaCom", font=self.fonte_titulo, anchor="w"
        ).grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(
            cabecalho,
            text="Conferência das inscrições das redações com a planilha de inscritos",
            font=self.fonte_subtitulo,
            text_color=COR_SUAVE,
            anchor="w",
        ).grid(row=1, column=0, sticky="w", pady=(2, 0))

        self.tema = ctk.CTkOptionMenu(
            cabecalho,
            values=["Sistema", "Claro", "Escuro"],
            width=120,
            font=self.fonte_pequena,
            command=self._trocar_tema,
        )
        self.tema.set("Sistema")
        self.tema.grid(row=0, column=1, rowspan=2, sticky="e")

    def _montar_entrada(self) -> None:
        painel = ctk.CTkFrame(self, fg_color="transparent")
        painel.grid(row=1, column=0, sticky="nsew", padx=(20, 10), pady=(0, 16))
        painel.grid_columnconfigure(0, weight=1)
        painel.grid_rowconfigure(2, weight=1)

        self._montar_card_arquivos(painel)
        self._montar_card_reordenar(painel)
        self._montar_rodape(painel)

    def _montar_card_arquivos(self, painel: ctk.CTkFrame) -> None:
        card = ctk.CTkFrame(
            painel, fg_color=COR_CARTAO, corner_radius=12,
            border_width=1, border_color=COR_BORDA,
        )
        card.grid(row=0, column=0, sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            card, text="ARQUIVOS DE ENTRADA", font=self.fonte_secao,
            text_color=COR_SUAVE, anchor="w",
        ).grid(row=0, column=0, columnspan=3, sticky="w", padx=16, pady=(14, 8))

        # Os campos listam exatamente os arquivos escolhidos: um ou mais PDFs
        # (separados por ";") e a planilha. Nada e' varrido em tempo de analise.
        self.var_pdfs = ctk.StringVar(value="")
        self.var_planilha = ctk.StringVar(value=self._planilha_padrao())
        # Cada mudanca nos campos atualiza o rodape, que sempre mostra os
        # arquivos escolhidos no momento.
        self.var_pdfs.trace_add("write", self._ao_mudar_arquivos)
        self.var_planilha.trace_add("write", self._ao_mudar_arquivos)

        ctk.CTkLabel(
            card, text="PDFs das redações (arquivos escolhidos; use ; entre eles)",
            font=self.fonte_pequena, anchor="w",
        ).grid(row=1, column=0, columnspan=3, sticky="w", padx=16)

        ctk.CTkEntry(
            card, textvariable=self.var_pdfs, font=self.fonte_pequena,
            placeholder_text="Nenhum PDF escolhido — clique em PDF",
        ).grid(
            row=2, column=0, columnspan=2, sticky="ew", padx=(16, 6), pady=(4, 10)
        )
        self._botao_secundario(
            card, "PDF", 62, self._escolher_pdfs,
        ).grid(row=2, column=2, padx=(0, 16), pady=(4, 10))

        ctk.CTkLabel(
            card, text="Planilha de inscritos (.xlsx / .xlsm) — opcional",
            font=self.fonte_pequena, anchor="w",
        ).grid(row=3, column=0, columnspan=3, sticky="w", padx=16)

        ctk.CTkEntry(
            card, textvariable=self.var_planilha, font=self.fonte_pequena,
            placeholder_text="Sem planilha: a ordem não é conferida",
        ).grid(
            row=4, column=0, columnspan=2, sticky="ew", padx=(16, 6), pady=(4, 10)
        )
        self._botao_secundario(
            card, "Arquivo", 62, self._escolher_arquivo_planilha,
        ).grid(row=4, column=2, padx=(0, 16), pady=(4, 10))

        self.botao_analisar = ctk.CTkButton(
            card, text="Analisar PDF", height=38, font=self.fonte_botao,
            command=self._analisar,
        )
        self.botao_analisar.grid(
            row=5, column=0, columnspan=2, sticky="ew", padx=(16, 6), pady=(2, 16)
        )

        self.botao_resultados = self._botao_secundario(
            card, "Abrir resultados", 108, self._abrir_resultados,
        )
        self.botao_resultados.grid(row=5, column=2, padx=(0, 16), pady=(2, 16))

    def _montar_card_reordenar(self, painel: ctk.CTkFrame) -> None:
        card = ctk.CTkFrame(
            painel, fg_color=COR_CARTAO, corner_radius=12,
            border_width=1, border_color=COR_BORDA,
        )
        card.grid(row=1, column=0, sticky="ew", pady=(12, 0))
        card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            card, text="REORDENAR PDF", font=self.fonte_secao,
            text_color=COR_SUAVE, anchor="w",
        ).grid(row=0, column=0, columnspan=3, sticky="w", padx=16, pady=(14, 4))

        ctk.CTkLabel(
            card,
            text=(
                "Gera uma cópia com as páginas na ordem da planilha. As páginas "
                "são copiadas como estão: nada é reescrito, a qualidade e as "
                "informações não mudam."
            ),
            font=self.fonte_pequena, text_color=COR_SUAVE,
            anchor="w", justify="left", wraplength=LARGURA_ENTRADA - 70,
        ).grid(row=1, column=0, columnspan=3, sticky="w", padx=16, pady=(0, 10))

        ctk.CTkLabel(
            card, text="PDF a reordenar", font=self.fonte_pequena, anchor="w",
        ).grid(row=2, column=0, columnspan=3, sticky="w", padx=16)

        self.var_pdf_escolhido = ctk.StringVar(value="-")
        self.seletor_pdf = ctk.CTkOptionMenu(
            card, values=["-"], variable=self.var_pdf_escolhido,
            font=self.fonte_pequena, state="disabled", command=self._trocar_pdf,
        )
        self.seletor_pdf.grid(
            row=3, column=0, columnspan=3, sticky="ew", padx=16, pady=(4, 10)
        )

        botoes = ctk.CTkFrame(card, fg_color="transparent")
        botoes.grid(row=4, column=0, columnspan=3, sticky="ew", padx=16, pady=(0, 8))
        botoes.grid_columnconfigure(0, weight=1)

        self.botao_reordenar = ctk.CTkButton(
            botoes, text="Gerar PDF reordenado", height=38, font=self.fonte_botao,
            state="disabled", command=self._gerar_pdf,
        )
        self.botao_reordenar.grid(row=0, column=0, sticky="ew", padx=(0, 8))

        self.botao_abrir_pasta = self._botao_secundario(
            botoes, "Abrir pasta", 108, self._abrir_pasta,
        )
        self.botao_abrir_pasta.configure(state="disabled")
        self.botao_abrir_pasta.grid(row=0, column=1)

        self.dica_reordenar = ctk.CTkLabel(
            card, text="Faça a análise para conferir a ordem das páginas.",
            font=self.fonte_pequena, text_color=COR_SUAVE,
            anchor="w", justify="left", wraplength=LARGURA_ENTRADA - 70,
        )
        self.dica_reordenar.grid(
            row=5, column=0, columnspan=3, sticky="w", padx=16, pady=(0, 14)
        )

    def _botao_secundario(
        self,
        pai: ctk.CTkBaseClass,
        texto: str,
        largura: int,
        comando: Callable[[], None],
    ) -> ctk.CTkButton:
        return ctk.CTkButton(
            pai, text=texto, width=largura, height=28, font=self.fonte_rotulo,
            fg_color=COR_BOTAO, hover_color=COR_BOTAO_ATIVO,
            text_color=("gray10", "gray90"), command=comando,
        )

    def _status_inicial(self) -> str:
        """Rodape na abertura, mencionando as pastas criadas quando houver."""
        if not self._pastas_criadas:
            return "Escolha os PDFs (e a planilha) e clique em Analisar PDF."
        nomes = ", ".join(pasta.name for pasta in self._pastas_criadas)
        return (
            f"Pasta(s) criada(s) ao lado do programa: {nomes}. "
            "Coloque os arquivos nelas e escolha-os nos campos."
        )

    def _montar_rodape(self, painel: ctk.CTkFrame) -> None:
        rodape = ctk.CTkFrame(painel, fg_color="transparent")
        rodape.grid(row=2, column=0, sticky="sew", pady=(12, 0))
        rodape.grid_columnconfigure(0, weight=1)
        rodape.grid_rowconfigure(1, weight=1)

        self.progresso = ctk.CTkProgressBar(rodape, mode="indeterminate", height=6)
        self.progresso.grid(row=0, column=0, sticky="ew")
        self.progresso.set(0)

        # Rodape em forma de "console": mostra os arquivos escolhidos no momento
        # e, durante a leitura, a mensagem de andamento com a animacao. A caixa
        # cresce com a janela (e encolhe no tamanho minimo, rolando o texto).
        self.status = self._caixa_texto(rodape, altura=88, linha=1)
        self.status.grid_configure(pady=(8, 0))
        self._definir_status(self._status_inicial())

    def _montar_resultado(self) -> None:
        painel = ctk.CTkFrame(self, fg_color="transparent")
        painel.grid(row=1, column=1, sticky="nsew", padx=(10, 20), pady=(0, 16))
        painel.grid_columnconfigure(0, weight=1)
        painel.grid_rowconfigure(1, weight=1)

        self.cartoes = ctk.CTkFrame(painel, fg_color="transparent")
        self.cartoes.grid(row=0, column=0, sticky="ew")
        for coluna in range(4):
            self.cartoes.grid_columnconfigure(coluna, weight=1, uniform="cartao")

        self.cartao_planilha = self._cartao_resumo(self.cartoes, 0, "PLANILHA")
        self.cartao_pdf = self._cartao_resumo(self.cartoes, 1, "PDF")
        self.cartao_quantidade = self._cartao_resumo(self.cartoes, 2, "QUANTIDADE")
        self.cartao_ordem = self._cartao_resumo(self.cartoes, 3, "ORDEM")

        card = ctk.CTkFrame(
            painel, fg_color=COR_CARTAO, corner_radius=12,
            border_width=1, border_color=COR_BORDA,
        )
        card.grid(row=1, column=0, sticky="nsew", pady=12)
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(2, weight=1)

        self.titulo_tabela = ctk.CTkLabel(
            card, text="POSIÇÕES", font=self.fonte_secao,
            text_color=COR_SUAVE, anchor="w",
        )
        self.titulo_tabela.grid(row=0, column=0, sticky="w", padx=16, pady=(14, 0))

        self.resumo_tabela = ctk.CTkLabel(
            card, text="", font=self.fonte_pequena,
            text_color=COR_SUAVE, anchor="w", justify="left",
        )
        self.resumo_tabela.grid(row=1, column=0, sticky="w", padx=16, pady=(0, 6))

        self.corpo_tabela = ctk.CTkScrollableFrame(card, fg_color="transparent")
        self.corpo_tabela.grid(row=2, column=0, sticky="nsew", padx=6, pady=(0, 10))
        self.corpo_tabela.grid_columnconfigure(0, weight=1)

        self.tabela = ctk.CTkFrame(self.corpo_tabela, fg_color="transparent")
        self.tabela.grid(row=0, column=0, sticky="ew")

        self.abas = ctk.CTkTabview(painel, height=150, fg_color="transparent")
        self.abas.grid(row=2, column=0, sticky="ew")
        for nome in ("Redações em branco", "Avisos"):
            aba = self.abas.add(nome)
            aba.grid_columnconfigure(0, weight=1)
            aba.grid_rowconfigure(0, weight=1)
        self.texto_brancos = self._caixa_texto(self.abas.tab("Redações em branco"))
        self.texto_avisos = self._caixa_texto(self.abas.tab("Avisos"))

    def _cartao_resumo(self, pai: ctk.CTkFrame, coluna: int, titulo: str) -> Cartao:
        cartao = ctk.CTkFrame(
            pai, fg_color=COR_CARTAO, corner_radius=12,
            border_width=1, border_color=COR_BORDA,
        )
        cartao.grid(row=0, column=coluna, sticky="nsew", padx=(0 if coluna == 0 else 8, 0))
        cartao.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            cartao, text=titulo, font=self.fonte_secao,
            text_color=COR_SUAVE, anchor="w",
        ).grid(row=0, column=0, sticky="w", padx=14, pady=(12, 0))

        valor = ctk.CTkLabel(cartao, text="-", font=self.fonte_valor, anchor="w")
        valor.grid(row=1, column=0, sticky="w", padx=14, pady=(2, 0))

        detalhe = ctk.CTkLabel(
            cartao, text="", font=self.fonte_pequena, text_color=COR_SUAVE,
            anchor="w", justify="left", wraplength=165,
        )
        detalhe.grid(row=2, column=0, sticky="ew", padx=14, pady=(2, 12))

        return Cartao(valor, detalhe)

    def _caixa_texto(
        self,
        pai: ctk.CTkBaseClass,
        altura: int = 100,
        linha: int = 0,
    ) -> ctk.CTkTextbox:
        caixa = ctk.CTkTextbox(
            pai, font=self.fonte_pequena, wrap="word", height=altura,
            fg_color=FUNDO_TEXTO, border_width=0,
        )
        caixa.grid(row=linha, column=0, sticky="nsew")
        caixa.configure(state="disabled")
        return caixa

    # ----------------------------------------------------------- textos e estado

    @staticmethod
    def _escrever(caixa: ctk.CTkTextbox, texto: str) -> None:
        caixa.configure(state="normal")
        caixa.delete("1.0", "end")
        caixa.insert("1.0", texto)
        caixa.configure(state="disabled")

    def _definir_status(self, texto: str) -> None:
        """Mensagem do rodape; os arquivos escolhidos continuam logo abaixo."""
        self._mensagem_status = texto
        self._renderizar_status()

    def _renderizar_status(self) -> None:
        """Desenha o rodape: mensagem (girando, se ocupado) + arquivos atuais."""
        if self._ocupado:
            quadro = QUADROS_ANIMACAO[self._quadro_animacao]
            mensagem = f"{quadro} {self._mensagem_status}"
        else:
            mensagem = self._mensagem_status
        self._escrever(
            self.status,
            "\n".join(filter(None, [mensagem, self._texto_arquivos()])),
        )

    def _ao_mudar_arquivos(self, *_args: object) -> None:
        """Os campos de PDF/planilha mudaram: atualiza os nomes no rodape."""
        self._renderizar_status()

    def _texto_arquivos(self) -> str:
        """Nomes dos arquivos escolhidos agora: o(s) PDF(s) e a planilha."""
        pdfs = [Path(item).name for item in self._separar_caminhos(self.var_pdfs.get())]
        planilhas = [
            Path(item).name for item in self._separar_caminhos(self.var_planilha.get())
        ]
        if not pdfs:
            linha_pdf = "PDF: nenhum escolhido (clique em PDF)"
        elif len(pdfs) == 1:
            linha_pdf = f"PDF: {pdfs[0]}"
        else:
            lista = "; ".join(pdfs[:3])
            if len(pdfs) > 3:
                lista += f"; (+{len(pdfs) - 3})"
            linha_pdf = f"PDFs ({len(pdfs)}): {lista}"
        linha_planilha = (
            f"Excel: {planilhas[0]}" if planilhas else "Excel: não informado"
        )
        return f"{linha_pdf}\n{linha_planilha}"

    def _iniciar_animacao(self) -> None:
        if self._animacao is None:
            self._animacao = self.after(INTERVALO_ANIMACAO_MS, self._animar_status)

    def _parar_animacao(self) -> None:
        if self._animacao is not None:
            self.after_cancel(self._animacao)
            self._animacao = None

    def _animar_status(self) -> None:
        """Troca o quadro do rodape a cada intervalo enquanto estiver ocupado."""
        self._animacao = None
        if not self._ocupado:
            self._renderizar_status()
            return
        self._quadro_animacao = (self._quadro_animacao + 1) % len(QUADROS_ANIMACAO)
        self._renderizar_status()
        self._iniciar_animacao()

    def _definir_cartao(
        self, cartao: Cartao, valor: str, detalhe: str, cor: Cor | None = None
    ) -> None:
        cartao.valor.configure(text=valor, text_color=cor or ("gray10", "gray90"))
        cartao.detalhe.configure(text=detalhe)

    def _ocupar(self, ocupado: bool) -> None:
        self._ocupado = ocupado
        self.botao_analisar.configure(state="disabled" if ocupado else "normal")
        if ocupado:
            self._quadro_animacao = 0
            self.progresso.start()
            # Desenha ja' com o primeiro quadro: a animacao so' troca depois.
            self._renderizar_status()
            self._iniciar_animacao()
        else:
            self.progresso.stop()
            self.progresso.set(0)
            self._parar_animacao()
            self._renderizar_status()
        self._atualizar_reordenacao()

    def _atualizar_reordenacao(self) -> None:
        conferencia = (
            self._conferencias.get(self._pdf_atual) if self._pdf_atual else None
        )
        pode_gerar = not self._ocupado and conferencia is not None
        self.botao_reordenar.configure(state="normal" if pode_gerar else "disabled")
        self.seletor_pdf.configure(
            state="normal" if len(self._pdfs) > 1 and not self._ocupado else "disabled"
        )

        if self._pdf_atual is None:
            dica = "Faça a análise para conferir a ordem das páginas."
        elif conferencia is None:
            dica = "A reordenação precisa da planilha: aponte o arquivo e analise de novo."
        elif conferencia.ok:
            dica = "O PDF já está na ordem da planilha: não há páginas para reordenar."
        else:
            dica = (
                "O PDF está fora da ordem da planilha. Clique em Gerar PDF "
                "reordenado e escolha onde salvar a cópia."
            )
        self.dica_reordenar.configure(text=dica)

    # -------------------------------------------------------- escolha dos caminhos

    @staticmethod
    def _caminho(texto: str) -> Path:
        return Path(texto).expanduser()

    @staticmethod
    def _planilha_padrao() -> str:
        """Planilha da pasta "ensalados", quando ha' exatamente uma (senao, vazio).

        O campo recebe o arquivo, nunca a pasta: assim a analise usa uma
        planilha definida, mesmo que outra apareca na pasta depois.
        """
        pasta = nucleo.PASTA_PLANILHA_PADRAO
        if not pasta.is_dir():
            return ""
        planilhas = sorted(
            (
                arquivo
                for extensao in nucleo.EXTENSOES_PLANILHA
                for arquivo in pasta.glob(f"*{extensao}")
                if arquivo.is_file()
            ),
            key=lambda arquivo: arquivo.name.lower(),
        )
        return str(planilhas[0]) if len(planilhas) == 1 else ""

    @classmethod
    def _pasta_inicial(cls, texto: str) -> str | None:
        caminho = cls._caminho(texto)
        if caminho.is_dir():
            return str(caminho)
        if caminho.parent.is_dir():
            return str(caminho.parent)
        return None

    def _dialogo_pasta(self, titulo: str, texto_inicial: str) -> str:
        opcoes: dict[str, object] = {"parent": self, "title": titulo}
        inicial = self._pasta_inicial(texto_inicial)
        if inicial is not None:
            opcoes["initialdir"] = inicial
        return filedialog.askdirectory(**opcoes)  # type: ignore[arg-type]

    def _dialogo_arquivo(
        self, titulo: str, texto_inicial: str, tipos: list[tuple[str, str]]
    ) -> str:
        opcoes: dict[str, object] = {
            "parent": self,
            "title": titulo,
            "filetypes": tipos,
        }
        inicial = self._pasta_inicial(texto_inicial)
        if inicial is not None:
            opcoes["initialdir"] = inicial
        return filedialog.askopenfilename(**opcoes)  # type: ignore[arg-type]

    def _dialogo_arquivos(
        self, titulo: str, pasta_inicial: str, tipos: list[tuple[str, str]]
    ) -> tuple[str, ...]:
        opcoes: dict[str, object] = {
            "parent": self,
            "title": titulo,
            "filetypes": tipos,
        }
        if Path(pasta_inicial).is_dir():
            opcoes["initialdir"] = pasta_inicial
        return tuple(filedialog.askopenfilenames(**opcoes))  # type: ignore[arg-type]

    def _escolher_pdfs(self) -> None:
        """Escolhe um ou mais PDFs; o campo passa a listar apenas esses arquivos."""
        arquivos = self._dialogo_arquivos(
            "Escolher os PDFs das redações",
            str(self._pasta_pdfs),
            [("Arquivos PDF", "*.pdf"), ("Todos os arquivos", "*.*")],
        )
        if not arquivos:
            return
        self.var_pdfs.set(f"{SEPARADOR_CAMINHOS} ".join(arquivos))
        self._pasta_pdfs = Path(arquivos[0]).parent

    def _escolher_arquivo_planilha(self) -> None:
        arquivo = self._dialogo_arquivo(
            "Escolher a planilha de inscritos",
            self.var_planilha.get(),
            [("Planilha do Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")],
        )
        if arquivo:
            self.var_planilha.set(arquivo)

    @staticmethod
    def _separar_caminhos(texto: str) -> list[str]:
        """Caminhos de um campo: separados por ';' ou por linha (aspas ignoradas)."""
        itens: list[str] = []
        for parte in texto.replace(SEPARADOR_CAMINHOS, "\n").splitlines():
            item = parte.strip().strip('"').strip()
            if item:
                itens.append(item)
        return itens

    def _pdfs_da_entrada(self, texto: str) -> list[Path]:
        """PDFs escolhidos: apenas os arquivos listados no campo, na ordem dele.

        Diferente de ``localizar_pdfs`` (que varre a pasta, usada pelo CLI), aqui
        uma pasta e' recusada: quem nao foi escolhido fica fora da analise.
        """
        itens = self._separar_caminhos(texto)
        if not itens:
            raise ErroDeEntrada(
                "Nenhum PDF escolhido.\n\n"
                "Use o botão PDF para selecionar os arquivos das redações "
                "(Ctrl+clique ou Shift+clique escolhem vários de uma vez)."
            )

        pdfs: list[Path] = []
        for item in itens:
            caminho = self._caminho(item)
            if caminho.is_dir():
                raise ErroDeEntrada(
                    f"Este caminho é uma pasta:\n{caminho}\n\n"
                    "A análise usa apenas os PDFs escolhidos no campo. Selecione "
                    "os arquivos com o botão PDF."
                )
            if not caminho.is_file():
                raise ErroDeEntrada(f"PDF não encontrado:\n{caminho}")
            if caminho.suffix.lower() != EXTENSAO_PDF:
                raise ErroDeEntrada(f"O arquivo não é um PDF:\n{caminho}")
            if caminho not in pdfs:
                pdfs.append(caminho)
        return pdfs

    def _planilhas_da_entrada(self, texto: str) -> list[Path]:
        """Planilhas escolhidas no campo (vazio: analise sem conferencia)."""
        texto = texto.strip()
        if not texto:
            return []

        planilhas: list[Path] = []
        for item in self._separar_caminhos(texto):
            caminho = self._caminho(item)
            if caminho.is_dir():
                raise ErroDeEntrada(
                    f"Este caminho é uma pasta:\n{caminho}\n\n"
                    "Escolha o arquivo da planilha (.xlsx ou .xlsm) com o botão "
                    "Arquivo."
                )
            if not caminho.is_file():
                raise ErroDeEntrada(f"Planilha não encontrada:\n{caminho}")
            if caminho.suffix.lower() not in nucleo.EXTENSOES_PLANILHA:
                raise ErroDeEntrada(
                    f"Formato de planilha não aceito (use .xlsx ou .xlsm):\n{caminho}"
                )
            if caminho not in planilhas:
                planilhas.append(caminho)
        return planilhas

    # ---------------------------------------------------------------- a analise

    def _analisar(self) -> None:
        if self._ocupado:
            return
        # Sem o binario do tesseract o OCR falha em todas as folhas; avisar antes
        # de comecar evita uma espera inutil e mostra como resolver.
        if not nucleo.verificar_tesseract():
            messagebox.showerror(
                "tesseract não encontrado", nucleo.MENSAGEM_TESSERACT, parent=self
            )
            return
        # As variaveis do Tk so' podem ser lidas na thread principal: os
        # caminhos sao copiados aqui e passados para a thread de trabalho.
        texto_pdfs = self.var_pdfs.get().strip()
        texto_planilha = self.var_planilha.get().strip()
        self._ocupar(True)
        self._definir_status("Lendo os PDFs… o OCR leva alguns segundos por folha.")
        self._em_segundo_plano(
            lambda: self._tarefa_analise(texto_pdfs, texto_planilha),
            self._ao_concluir_analise,
            self._ao_falhar_analise,
        )

    def _status_de_fundo(self, mensagem: str) -> None:
        self._postar(lambda: self._definir_status(mensagem))

    def _tarefa_analise(
        self, texto_pdfs: str, texto_planilha: str
    ) -> dict[str, object]:
        pdfs = self._pdfs_da_entrada(texto_pdfs)
        planilhas = self._planilhas_da_entrada(texto_planilha)

        resultados: list[tuple[Path, nucleo.Documento]] = []
        problemas: list[str] = []
        buffer = io.StringIO()

        with contextlib.redirect_stderr(buffer):
            for indice, pdf in enumerate(pdfs, start=1):
                self._status_de_fundo(f"Lendo {pdf.name} ({indice}/{len(pdfs)})…")
                try:
                    resultados.append((pdf, nucleo.analisar_documento(pdf)))
                except Exception as erro:
                    problemas.append(f"erro: não foi possível ler {pdf.name}: {erro}")
            if len(planilhas) == 1:
                # Na janela a planilha escolhida vale para os PDFs escolhidos: nao
                # ha' emparelhamento por nome (regra do CLI, feita para lotes com
                # varias planilhas na mesma pasta).
                conferencias = self._conferir_com_planilha(resultados, planilhas[0])
            else:
                conferencias = nucleo.conferir_lote(resultados, planilhas, len(pdfs))
            planilhas_geradas = self._salvar_resultados(
                resultados, conferencias, problemas
            )

        if not planilhas:
            problemas.append(
                "aviso: planilha não informada; a conferência de quantidade e "
                "ordem não foi feita."
            )
        avisos = "\n".join(filter(None, [buffer.getvalue().strip(), *problemas]))
        if not resultados:
            raise ErroDeEntrada("Nenhum PDF pôde ser lido.\n\n" + avisos)

        return {
            "documentos": {pdf: documento for pdf, documento in resultados},
            "conferencias": {
                conferencia.pdf: conferencia for conferencia in conferencias
            },
            "resultados": planilhas_geradas,
            "avisos": avisos,
        }

    @staticmethod
    def _conferir_com_planilha(
        resultados: list[tuple[Path, nucleo.Documento]], planilha: Path
    ) -> list[nucleo.Conferencia]:
        """Confere cada PDF lido contra a planilha escolhida na janela."""
        inscricoes = nucleo.ler_inscricoes_planilha(planilha)
        if not inscricoes:
            return []
        return [
            nucleo.Conferencia(planilha, pdf, inscricoes, documento)
            for pdf, documento in resultados
        ]

    @staticmethod
    def _salvar_resultados(
        resultados: list[tuple[Path, nucleo.Documento]],
        conferencias: list[nucleo.Conferencia],
        problemas: list[str],
    ) -> list[Path]:
        """Grava a planilha de resultado de cada PDF (aba Resumo, etc.)."""
        por_pdf = {conferencia.pdf: conferencia for conferencia in conferencias}
        geradas: list[Path] = []
        for pdf, documento in resultados:
            try:
                geradas.append(
                    nucleo.salvar_resultado(
                        pdf,
                        documento,
                        por_pdf.get(pdf),
                        nucleo.PASTA_RESULTADO_PADRAO,
                    )
                )
            except (OSError, ValueError) as erro:
                problemas.append(
                    f"aviso: não foi possível salvar a planilha de resultado de "
                    f"{pdf.name}: {erro}"
                )
        return geradas

    def _ao_concluir_analise(self, dados: dict[str, object]) -> None:
        self._documentos = dict(dados["documentos"])
        self._conferencias = dict(dados["conferencias"])
        self._resultados = list(dados["resultados"])
        self._avisos = str(dados["avisos"])
        self._pdfs = list(self._documentos)

        nomes = [pdf.name for pdf in self._pdfs]
        self.seletor_pdf.configure(values=nomes or ["-"])
        self.var_pdf_escolhido.set(nomes[0] if nomes else "-")
        self._pdf_atual = self._pdfs[0] if self._pdfs else None

        self._ocupar(False)
        self._mostrar_pdf(self._pdf_atual)

        em_branco = sum(
            len(documento.em_branco) for documento in self._documentos.values()
        )
        divergentes = [
            conferencia
            for conferencia in self._conferencias.values()
            if not conferencia.ok
        ]
        partes = [f"{len(self._pdfs)} PDF(s) lido(s)"]
        if not self._conferencias:
            partes.append("sem planilha para conferir")
        elif divergentes:
            partes.append(f"{len(divergentes)} com divergência(s) na conferência")
        else:
            partes.append("quantidade e ordem conferem com a planilha")
        partes.append(f"{em_branco} redação(ões) em branco")
        if self._resultados:
            partes.append(
                f"{len(self._resultados)} planilha(s) de resultado em "
                f"{nucleo.PASTA_RESULTADO_PADRAO}"
            )
        self._definir_status("; ".join(partes) + ".")

    def _ao_falhar_analise(self, erro: Exception) -> None:
        self._ocupar(False)
        if isinstance(erro, ErroDeEntrada):
            mensagem = str(erro)
            self._definir_status(mensagem.splitlines()[0])
        else:
            mensagem = f"Erro inesperado durante a leitura:\n{erro}"
            self._definir_status("A análise não foi concluída.")
        messagebox.showerror("Análise não concluída", mensagem, parent=self)

    # ------------------------------------------------------------- os resultados

    def _trocar_pdf(self, nome: str) -> None:
        for pdf in self._pdfs:
            if pdf.name == nome:
                self._pdf_atual = pdf
                self._mostrar_pdf(pdf)
                return

    def _mostrar_pdf(self, pdf: Path | None) -> None:
        if pdf is None:
            self._definir_cartao(self.cartao_planilha, "-", "nenhuma análise ainda")
            self._definir_cartao(self.cartao_pdf, "-", "nenhuma análise ainda")
            self._definir_cartao(self.cartao_quantidade, "-", "")
            self._definir_cartao(self.cartao_ordem, "-", "")
            self.titulo_tabela.configure(text="POSIÇÕES")
            self.resumo_tabela.configure(text="")
            self._limpar_tabela()
            self._escrever(self.texto_brancos, "Nenhum PDF analisado ainda.")
            self._escrever(self.texto_avisos, "Nenhum aviso.")
            self._atualizar_reordenacao()
            return

        documento = self._documentos[pdf]
        conferencia = self._conferencias.get(pdf)
        self._atualizar_cartoes(pdf, documento, conferencia)
        self._atualizar_abas(documento)
        if conferencia is None:
            self._tabela_do_pdf(documento)
        else:
            self._tabela_da_conferencia(conferencia)
        self._atualizar_reordenacao()

    def _atualizar_cartoes(
        self,
        pdf: Path,
        documento: nucleo.Documento,
        conferencia: nucleo.Conferencia | None,
    ) -> None:
        folhas = f"{len(documento.redacoes)} folha(s) lida(s)"
        if conferencia is None:
            self._definir_cartao(self.cartao_planilha, "-", "planilha não informada")
            self._definir_cartao(
                self.cartao_pdf,
                str(len(documento.inscricoes)),
                f"{pdf.name} · {folhas}",
            )
            self._definir_cartao(self.cartao_quantidade, "-", "sem planilha")
            self._definir_cartao(self.cartao_ordem, "-", "sem planilha")
            return

        nome_planilha = conferencia.planilha.name
        if not conferencia.planilha.exists():
            nome_planilha += " (não encontrada)"
        self._definir_cartao(
            self.cartao_planilha, str(len(conferencia.inscricoes)), nome_planilha
        )
        self._definir_cartao(
            self.cartao_pdf,
            str(len(conferencia.documento.inscricoes)),
            f"{pdf.name} · {folhas}",
        )
        total_planilha = len(conferencia.inscricoes)
        total_pdf = len(conferencia.documento.inscricoes)
        self._definir_cartao(
            self.cartao_quantidade,
            "OK" if conferencia.quantidade_ok else "DIVERGENTE",
            f"{total_planilha} na planilha · {total_pdf} no PDF",
            COR_SUCESSO if conferencia.quantidade_ok else COR_FALHA,
        )

        posicoes_fora = [posicao for posicao, _, _ in conferencia.fora_de_ordem]
        if conferencia.ordem_ok:
            detalhe = "mesma sequência da planilha"
        elif posicoes_fora:
            detalhe = "fora de ordem nas posições " + self._posicoes(posicoes_fora)
        elif conferencia.faltando:
            detalhe = f"{len(conferencia.faltando)} inscrição(ões) faltando no PDF"
        elif conferencia.sobrando:
            detalhe = f"{len(conferencia.sobrando)} inscrição(ões) sobrando no PDF"
        else:
            detalhe = "mesma sequência da planilha"
        self._definir_cartao(
            self.cartao_ordem,
            "OK" if conferencia.ordem_ok else "DIVERGENTE",
            detalhe,
            COR_SUCESSO if conferencia.ordem_ok else COR_FALHA,
        )

    @staticmethod
    def _posicoes(posicoes: list[int]) -> str:
        texto = ", ".join(str(posicao) for posicao in posicoes[:6])
        if len(posicoes) > 6:
            texto += f" (+{len(posicoes) - 6})"
        return texto

    def _atualizar_abas(self, documento: nucleo.Documento) -> None:
        if documento.em_branco:
            linhas = [
                f"{indice}. {redacao.inscricao} - página {redacao.pagina}"
                for indice, redacao in enumerate(documento.em_branco, start=1)
            ]
            texto = "\n".join(linhas)
        else:
            texto = "Nenhuma redação em branco: todas as folhas têm redação."
        self._escrever(self.texto_brancos, texto)
        self._escrever(self.texto_avisos, self._avisos or "Nenhum aviso.")

    @staticmethod
    def _texto_redacao(redacao: nucleo.Redacao | None) -> str:
        if redacao is None:
            return "-"
        return (
            nucleo.SITUACAO_COM_REDACAO
            if redacao.com_redacao
            else nucleo.SITUACAO_EM_BRANCO
        )

    @staticmethod
    def _cor_redacao(redacao: nucleo.Redacao | None) -> Cor:
        if redacao is not None and not redacao.com_redacao:
            return COR_ALERTA
        return COR_SUAVE

    @staticmethod
    def _cor_veredito(veredito: str) -> Cor:
        if veredito == nucleo.ORDEM_OK:
            return COR_SUCESSO
        if veredito == nucleo.ORDEM_SOBRANDO:
            return COR_ALERTA
        return COR_FALHA

    @staticmethod
    def _veredito(esperada: str | None, lida: str | None) -> str:
        """Veredito de uma posicao da conferencia (mesma regra do relatorio)."""
        if lida is None:
            return nucleo.ORDEM_FALTANDO
        if esperada is None:
            return nucleo.ORDEM_SOBRANDO
        if esperada == lida:
            return nucleo.ORDEM_OK
        return nucleo.ORDEM_FORA_DE_ORDEM

    def _limpar_tabela(self) -> None:
        for filho in self.tabela.winfo_children():
            filho.destroy()

    def _renderizar_tabela(
        self,
        colunas: list[tuple[str, int, int]],
        linhas: list[Linha],
    ) -> None:
        """Desenha a tabela: uma faixa por linha, com destaque e botao de copiar.

        A faixa (e nao cada celula) recebe o fundo, para a linha inteira ficar
        destacada quando a redacao esta em branco.
        """
        self._limpar_tabela()
        for indice, (titulo, largura, peso) in enumerate(colunas):
            self.tabela.grid_columnconfigure(indice, minsize=largura, weight=peso)
            if not titulo:
                continue
            ctk.CTkLabel(
                self.tabela, text=titulo, font=self.fonte_rotulo,
                text_color=COR_SUAVE, anchor="w",
            ).grid(row=0, column=indice, sticky="w", padx=6, pady=(2, 6))

        for numero, linha in enumerate(linhas, start=1):
            faixa = ctk.CTkFrame(
                self.tabela,
                fg_color=COR_LINHA_ALERTA if linha.alerta else "transparent",
                corner_radius=6,
            )
            faixa.grid(row=numero, column=0, columnspan=len(colunas), sticky="ew")
            for indice, (_, largura, peso) in enumerate(colunas):
                faixa.grid_columnconfigure(indice, minsize=largura, weight=peso)
            for indice, (texto, cor) in enumerate(linha.celulas):
                ctk.CTkLabel(
                    faixa, text=texto, font=self.fonte_corpo, anchor="w",
                    text_color=cor or ("gray15", "gray85"),
                ).grid(row=0, column=indice, sticky="w", padx=6, pady=2)

            copia = linha.copia
            if copia:
                ctk.CTkButton(
                    faixa, text="Copiar", width=62, height=22,
                    font=self.fonte_rotulo,
                    fg_color=COR_BOTAO, hover_color=COR_BOTAO_ATIVO,
                    text_color=("gray10", "gray90"),
                    command=lambda valor=copia: self._copiar(valor),
                ).grid(
                    row=0, column=len(colunas) - 1, sticky="w", padx=6, pady=2
                )

    def _copiar(self, inscricao: str) -> None:
        """Copia a inscricao para a area de transferencia, com um clique."""
        try:
            self.clipboard_clear()
            self.clipboard_append(inscricao)
            self.update()
        except Exception as erro:
            messagebox.showerror(
                "Não foi possível copiar",
                f"Inscrição: {inscricao}\n\n{erro}",
                parent=self,
            )
            return
        self._definir_status(f"Inscrição copiada: {inscricao}")

    def _tabela_da_conferencia(self, conferencia: nucleo.Conferencia) -> None:
        self.titulo_tabela.configure(text="CONFERÊNCIA POSIÇÃO A POSIÇÃO")
        divergencias = (
            len(conferencia.fora_de_ordem)
            + len(conferencia.faltando)
            + len(conferencia.sobrando)
        )
        resumo = (
            f"{conferencia.planilha.name} · {len(conferencia.posicoes)} "
            f"posição(ões) · {divergencias} divergência(s)"
        )
        em_branco = len(conferencia.documento.em_branco)
        if em_branco:
            resumo += f" · {em_branco} destacada(s) por redação em branco"
        self.resumo_tabela.configure(text=resumo)

        linhas: list[Linha] = []
        for posicao, esperada, lida in conferencia.posicoes:
            veredito = self._veredito(esperada, lida)
            redacao = conferencia.documento.redacao_de(esperada or lida or "")
            linhas.append(
                Linha(
                    [
                        (str(posicao), None),
                        (esperada or "-", None),
                        (lida or "-", None),
                        (self._texto_redacao(redacao), self._cor_redacao(redacao)),
                        (veredito, self._cor_veredito(veredito)),
                    ],
                    copia=esperada or lida,
                    alerta=redacao is not None and not redacao.com_redacao,
                )
            )
        self._renderizar_tabela(
            [
                ("#", 36, 0),
                ("PLANILHA", 150, 1),
                ("PDF", 150, 1),
                ("REDAÇÃO", 110, 0),
                ("ORDEM", 130, 0),
                ("COPIAR", 70, 0),
            ],
            linhas,
        )

    def _tabela_do_pdf(self, documento: nucleo.Documento) -> None:
        self.titulo_tabela.configure(text="FOLHAS NA ORDEM DO PDF")
        resumo = (
            "Planilha não informada: as posições abaixo são as do próprio PDF."
        )
        if documento.em_branco:
            resumo += (
                f" {len(documento.em_branco)} folha(s) destacada(s) por redação "
                "em branco."
            )
        self.resumo_tabela.configure(text=resumo)
        linhas = [
            Linha(
                [
                    (str(indice), None),
                    (redacao.inscricao, None),
                    (str(redacao.pagina), None),
                    (self._texto_redacao(redacao), self._cor_redacao(redacao)),
                ],
                copia=redacao.inscricao,
                alerta=not redacao.com_redacao,
            )
            for indice, redacao in enumerate(documento.redacoes, start=1)
        ]
        self._renderizar_tabela(
            [
                ("#", 36, 0),
                ("INSCRIÇÃO", 170, 1),
                ("PÁGINA", 80, 0),
                ("REDAÇÃO", 120, 0),
                ("COPIAR", 70, 0),
            ],
            linhas,
        )

    # ---------------------------------------------------- copia na ordem certa

    def _gerar_pdf(self) -> None:
        if self._ocupado or self._pdf_atual is None:
            return
        conferencia = self._conferencias.get(self._pdf_atual)
        if conferencia is None:
            messagebox.showinfo(
                "Planilha necessária",
                "A reordenação segue a ordem da planilha.\n"
                "Informe a planilha de inscritos e clique em Analisar.",
                parent=self,
            )
            return
        if conferencia.ok:
            messagebox.showinfo(
                "PDF já está na ordem correta",
                "A quantidade e a ordem das inscrições já conferem com a "
                "planilha: não há páginas para reordenar.",
                parent=self,
            )
            return

        # O destino e' escolhido agora, na hora de gerar (nao ha' campo fixo).
        inicial = (
            str(self._pasta_destino)
            if self._pasta_destino is not None
            else str(self._pdf_atual.parent)
        )
        pasta = self._dialogo_pasta("Pasta para salvar o PDF reordenado", inicial)
        if not pasta:
            return
        self._pasta_destino = Path(pasta)

        destino = self._pasta_destino / (
            f"{self._pdf_atual.stem}{nucleo.SUFIXO_REORDENADO}.pdf"
        )
        if destino.exists() and not messagebox.askyesno(
            "Substituir arquivo?",
            f"O arquivo já existe nesta pasta:\n{destino.name}\n\nSubstituir?",
            parent=self,
        ):
            return

        self._ocupar(True)
        self._definir_status(f"Gerando {destino.name}…")
        self._em_segundo_plano(
            lambda: self._tarefa_reordenar(conferencia, destino),
            self._ao_concluir_reordenacao,
            self._ao_falhar_reordenacao,
        )

    @staticmethod
    def _tarefa_reordenar(
        conferencia: nucleo.Conferencia, destino: Path
    ) -> tuple[nucleo.Reordenacao, str]:
        buffer = io.StringIO()
        with contextlib.redirect_stderr(buffer):
            reordenacao = nucleo.gerar_pdf_reordenado(
                conferencia.pdf,
                destino,
                conferencia.inscricoes,
                conferencia.documento.leituras,
            )
        return reordenacao, buffer.getvalue().strip()

    def _ao_concluir_reordenacao(
        self, dados: tuple[nucleo.Reordenacao, str]
    ) -> None:
        reordenacao, avisos = dados
        self._ocupar(False)
        self._arquivo_gerado = reordenacao.destino
        self.botao_abrir_pasta.configure(state="normal")

        if avisos:
            self._avisos = "\n".join(filter(None, [self._avisos, avisos]))
            self._escrever(self.texto_avisos, self._avisos)
        self._definir_status(f"PDF gerado: {reordenacao.destino}")

        linhas = [
            f"Páginas copiadas: {reordenacao.total_paginas}",
            f"Páginas que mudaram de posição: {reordenacao.movidas}",
        ]
        if reordenacao.ja_estava_em_ordem:
            linhas.append("(o PDF já estava na ordem da planilha)")
        if reordenacao.sem_inscricao:
            paginas = ", ".join(str(pagina) for pagina in reordenacao.sem_inscricao)
            linhas.append(f"Sem inscrição reconhecida (no fim): {paginas}")
        if reordenacao.fora_da_planilha:
            paginas = ", ".join(str(pagina) for pagina in reordenacao.fora_da_planilha)
            linhas.append(f"Inscrição fora da planilha (no fim): {paginas}")
        linhas += [
            "",
            "As páginas foram copiadas como estão e conferidas uma a uma:",
            "o conteúdo, as informações e a qualidade não foram alterados.",
            "",
            f"Arquivo: {reordenacao.destino}",
        ]
        messagebox.showinfo(
            "PDF reordenado gerado", "\n".join(linhas), parent=self
        )

    def _ao_falhar_reordenacao(self, erro: Exception) -> None:
        self._ocupar(False)
        self._definir_status("Não foi possível gerar o PDF reordenado.")
        messagebox.showerror(
            "Não foi possível gerar o PDF",
            f"{erro}\n\nO arquivo gerado foi descartado, o original não foi alterado.",
            parent=self,
        )

    # -------------------------------------------------------------- utilitarios

    def _abrir_pasta(self) -> None:
        if self._arquivo_gerado is None:
            return
        self._abrir_caminho(self._arquivo_gerado.parent)

    def _abrir_resultados(self) -> None:
        """Abre a pasta das planilhas de resultado, gerando-a se faltar."""
        pasta = nucleo.PASTA_RESULTADO_PADRAO
        # A pasta e' criada na abertura do programa: a dica vale quando ainda nao
        # ha' nenhuma planilha de resultado nela (nem desta analise, nem antiga).
        if not self._resultados and not any(
            pasta.glob(f"*{nucleo.EXTENSAO_RESULTADO}")
        ):
            messagebox.showinfo(
                "Nenhum resultado ainda",
                "As planilhas de resultado são geradas junto com a análise.\n"
                "Clique em Analisar PDF para criá-las.",
                parent=self,
            )
            return
        self._abrir_caminho(pasta)

    def _abrir_caminho(self, pasta: Path) -> None:
        try:
            pasta.mkdir(parents=True, exist_ok=True)
            if sys.platform.startswith("win"):
                os.startfile(pasta)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(pasta)])
            else:
                subprocess.Popen(["xdg-open", str(pasta)])
        except Exception as erro:
            messagebox.showerror(
                "Não foi possível abrir a pasta",
                f"{pasta}\n\n{erro}",
                parent=self,
            )

    def _em_segundo_plano(
        self,
        tarefa: Callable[[], object],
        ao_concluir: Callable[[object], None],
        ao_falhar: Callable[[Exception], None],
    ) -> None:
        """Roda ``tarefa`` fora da thread do Tk e devolve o resultado na fila."""

        def executar() -> None:
            try:
                resultado = tarefa()
            except Exception as erro:
                # ``erro`` e' apagado no fim do except; guarda a referencia antes.
                falha = erro
                self._postar(lambda: ao_falhar(falha))
            else:
                self._postar(lambda: ao_concluir(resultado))

        threading.Thread(target=executar, daemon=True).start()

    def _postar(self, acao: Callable[[], None]) -> None:
        self._fila.put(acao)

    def _processar_fila(self) -> None:
        while True:
            try:
                acao = self._fila.get_nowait()
            except queue.Empty:
                break
            try:
                acao()
            except Exception as erro:  # nunca deixar o laço da interface morrer
                print(f"erro na interface: {erro}", file=sys.stderr)
        self.after(INTERVALO_FILA_MS, self._processar_fila)

    def _ao_fechar(self) -> None:
        if self._ocupado and not messagebox.askyesno(
            "Leitura em andamento",
            "A leitura dos PDFs ainda está em andamento. Fechar mesmo assim?",
            parent=self,
        ):
            return
        self._parar_animacao()
        self.destroy()

    @staticmethod
    def _trocar_tema(valor: str) -> None:
        ctk.set_appearance_mode(
            {"Sistema": "System", "Claro": "Light", "Escuro": "Dark"}[valor]
        )


def main() -> None:
    aplicativo = Aplicativo()
    aplicativo.mainloop()


if __name__ == "__main__":
    main()
