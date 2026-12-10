"""
Apontamento de Horas — interface gráfica.

Usa o main.py como "motor": a tela escolhe e confere a planilha, cuida do
login no ServiceNow e mostra o andamento do encerramento dos chamados.

Organização da tela (de cima para baixo):
  · cabeçalho fixo ......... nome do programa e login
  · corpo com rolagem ...... Andamento (só aparece quando algo roda),
                             Planilha de controle e Opções
  · rodapé fixo ............ dica do que fazer e o botão principal
"""
import ctypes
import json
import os
import queue
import sys
import threading
import time
import traceback
import webbrowser
from pathlib import Path
from tkinter import filedialog

import customtkinter as ctk

PASTA_APP = Path(__file__).resolve().parent
ARQUIVO_CONFIG = PASTA_APP.parent / "config.json"   # fora de /app: sobrevive às atualizações
ICONE = PASTA_APP / "icone.ico"
sys.path.insert(0, str(PASTA_APP))

# Antes de carregar o motor: se houver versão nova na pasta da rede, atualiza e reabre.
try:
    import atualizador   # noqa: E402
    atualizador.verificar(__file__)
    VERSAO = atualizador.versao_instalada(__file__)
except Exception:
    VERSAO = ""

import main as motor   # noqa: E402


# =====================================================================
#                    CORES, FONTES E ESPAÇAMENTOS
# =====================================================================
FUNDO = "#F4F6FA"
CARTAO = "#FFFFFF"
BORDA = "#E3E8EF"
TEXTO = "#1F2937"
SUAVE = "#6B7280"
CINZA_CLARO = "#EEF1F5"
HOVER_NEUTRO = "#E9EDF3"
AZUL = "#2F6FEB"
AZUL_ESCURO = "#2259C7"
AZUL_CLARO = "#EAF1FE"
AZUL_HOVER = "#D9E6FD"
AZUL_DESATIVADO = "#9DB7EE"
VERDE = "#1E9E5A"
VERDE_ESCURO = "#17824A"
VERDE_CLARO = "#E7F6EE"
AMARELO = "#B7791F"
AMARELO_CLARO = "#FDF4E3"
VERMELHO = "#D64545"
VERMELHO_CLARO = "#FDECEC"
CINZA_TEXTO = "#5B6472"
APAGADO = "#A8B0BC"          # número zerado nos blocos do resumo
FUNDO_APAGADO = "#F6F8FB"
FAMILIA = "Segoe UI"

MARGEM = 28                  # da borda da janela até o conteúdo
PAD = 20                     # da borda do cartão até o que está dentro dele
ESPACO = 14                  # entre um cartão e outro
FOLGA_ROLAGEM = 8            # a barra de rolagem ocupa a direita: cabeçalho e rodapé recuam para alinhar
LARGURA_BOTAO_PRINCIPAL = 280


def fonte(tamanho=13, peso="normal"):
    return ctk.CTkFont(family=FAMILIA, size=tamanho, weight=peso)


def botao_primario(pai, texto, comando, **kw):
    kw.setdefault("height", 38)
    return ctk.CTkButton(pai, text=texto, command=comando, corner_radius=8, fg_color=AZUL,
                         hover_color=AZUL_ESCURO, font=fonte(13, "bold"), **kw)


def botao_secundario(pai, texto, comando, **kw):
    kw.setdefault("height", 38)
    return ctk.CTkButton(pai, text=texto, command=comando, corner_radius=8, fg_color=AZUL_CLARO,
                         hover_color=AZUL_HOVER, text_color=AZUL, font=fonte(13, "bold"), **kw)


def botao_texto(pai, texto, comando, cor=SUAVE, **kw):
    kw.setdefault("height", 30)
    return ctk.CTkButton(pai, text=texto, command=comando, fg_color="transparent",
                         hover_color=HOVER_NEUTRO, text_color=cor, font=fonte(12), **kw)


def linha(pai):
    """Faixa invisível para alinhar coisas lado a lado."""
    return ctk.CTkFrame(pai, fg_color="transparent")


def separador(pai):
    return ctk.CTkFrame(pai, height=1, fg_color=BORDA, corner_radius=0)


def titulo_cartao(pai, texto):
    return ctk.CTkLabel(pai, text=texto, font=fonte(15, "bold"), text_color=TEXTO, anchor="w")


def escala_da_tela(widget) -> float:
    """Zoom do Windows (100%, 125%, 150%...) que o customtkinter aplica nas medidas."""
    try:
        return float(ctk.ScalingTracker.get_widget_scaling(widget)) or 1.0
    except Exception:
        return 1.0


def aplicar_icone(janela):
    if sys.platform == "win32" and ICONE.exists():
        try:
            janela.iconbitmap(str(ICONE))
        except Exception:
            pass


def abrir_no_windows(caminho):
    if hasattr(os, "startfile"):
        os.startfile(str(caminho))


def formatar_tempo(segundos):
    segundos = int(segundos)
    h, resto = divmod(segundos, 3600)
    m, s = divmod(resto, 60)
    return f"{h}h{m:02d}" if h else f"{m:02d}:{s:02d}"


def carregar_config():
    try:
        return json.loads(ARQUIVO_CONFIG.read_text(encoding="utf-8"))
    except Exception:
        return {}


def salvar_config(dados):
    try:
        ARQUIVO_CONFIG.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


# =====================================================================
#      PONTE ENTRE O MOTOR (thread de trabalho) E A TELA
# =====================================================================
fila_ui = queue.Queue()


class EscritorFila:
    """Tudo que o motor imprime vai para os detalhes técnicos."""
    def write(self, texto):
        if texto:
            fila_ui.put(("log", texto))

    def flush(self):
        pass


sys.stdout = EscritorFila()
sys.stderr = EscritorFila()


def notificar_tela(evento, **dados):
    fila_ui.put(("evento", (evento, dados)))


def esperar_resposta_da_tela(tipo, **dados):
    """Chamado pela thread do motor: pede algo à tela e espera a resposta."""
    pedido = {"tipo": tipo, "dados": dados, "evento": threading.Event(), "resposta": None}
    fila_ui.put(("pedido", pedido))
    pedido["evento"].wait()
    return pedido["resposta"]


# =====================================================================
#                         COMPONENTES
# =====================================================================
class Cartao(ctk.CTkFrame):
    def __init__(self, pai, **kw):
        super().__init__(pai, fg_color=CARTAO, corner_radius=14, border_width=1,
                         border_color=BORDA, **kw)


class Contador(ctk.CTkFrame):
    """Quadradinho com número grande e legenda; o número 'rola' até o valor novo."""
    def __init__(self, pai, legenda, cor, fundo):
        super().__init__(pai, fg_color=fundo, corner_radius=10)
        self.mostrado = 0
        self.alvo = 0
        self.lbl = ctk.CTkLabel(self, text="0", font=fonte(24, "bold"), text_color=cor)
        self.lbl.pack(pady=(10, 0))
        self.lbl_legenda = ctk.CTkLabel(self, text=legenda, font=fonte(12), text_color=cor)
        self.lbl_legenda.pack(pady=(0, 10))

    def legenda(self, texto):
        self.lbl_legenda.configure(text=texto)

    def definir(self, valor, animar=True):
        self.alvo = max(0, valor)
        if not animar:
            self.mostrado = self.alvo
            self.lbl.configure(text=str(self.alvo))

    def passo(self):
        if self.mostrado != self.alvo:
            dif = self.alvo - self.mostrado
            salto = max(1, abs(dif) // 6)
            self.mostrado += salto if dif > 0 else -salto
            self.lbl.configure(text=str(self.mostrado))


class Bloco(ctk.CTkFrame):
    """
    Bloco do resumo da planilha: número em cima, legenda embaixo.
    Com `comando`, vira clicável (aparece o "›") quando o número é maior que zero.
    Zerado, fica apagado — os cinco blocos ficam sempre no mesmo lugar.
    """
    def __init__(self, pai, legenda, cor, fundo, comando=None):
        super().__init__(pai, fg_color=FUNDO_APAGADO, corner_radius=10)
        self.legenda, self.cor, self.fundo, self.comando = legenda, cor, fundo, comando
        self.valor = 0
        self.travado = False
        self.lbl_numero = ctk.CTkLabel(self, text="0", font=fonte(20, "bold"), text_color=APAGADO, height=26)
        self.lbl_numero.pack(pady=(8, 0), padx=4)
        self.lbl_legenda = ctk.CTkLabel(self, text=legenda, font=fonte(11), text_color=APAGADO, height=18)
        self.lbl_legenda.pack(pady=(0, 8), padx=4)
        if comando:
            for w in (self, self.lbl_numero, self.lbl_legenda):
                w.bind("<Button-1>", self._clicar)

    def definir(self, valor):
        self.valor = valor
        clicavel = bool(self.comando and valor)
        cor, fundo = (self.cor, self.fundo) if valor else (APAGADO, FUNDO_APAGADO)
        self.configure(fg_color=fundo)
        self.lbl_numero.configure(text=str(valor), text_color=cor)
        self.lbl_legenda.configure(text=self.legenda + ("  ›" if clicavel else ""), text_color=cor)
        for w in (self, self.lbl_numero, self.lbl_legenda):
            try:
                w.configure(cursor="hand2" if clicavel else "")
            except Exception:
                pass

    def travar(self, travar):
        self.travado = travar

    def _clicar(self, _evento=None):
        if self.comando and self.valor and not self.travado:
            self.comando()


# =====================================================================
#                              A TELA
# =====================================================================
class App(ctk.CTk):
    def __init__(self):
        super().__init__(fg_color=FUNDO)
        ctk.set_appearance_mode("light")
        self.title("Apontamento de Horas" + (f"  ·  versão {VERSAO}" if VERSAO else ""))
        aplicar_icone(self)
        self.minsize(700, 640)
        self._centralizar(780, 860)

        cfg = carregar_config()
        self.planilha = cfg.get("planilha", "")
        self.ja_logou = cfg.get("ja_logou", False)
        self.online = cfg.get("online", True)
        self.linha_inicial = int(cfg.get("linha_inicial", motor.LINHA_INICIAL_PADRAO))
        self.puxar_forms = bool(cfg.get("puxar_forms", False))
        self.so_puxados = bool(cfg.get("so_puxados", True))
        self.ids_rodada = None              # IDs puxados do Forms nesta rodada (None = sem filtro)
        self.fora_da_rodada = 0             # linhas pendentes que ficaram de fora por causa do filtro
        self.copia_online = None            # última cópia baixada da planilha online (para conferir)
        self.itens = []
        self.resumo = None

        self.thread = None
        self.parar = threading.Event()
        self.fase = ""
        self.inicio_execucao = None
        self.alvo_barra = 0.0
        self.total = 0
        self.contagem = {"ok": 0, "ja_encerrado": 0, "erro": 0}
        self.ultimo_resultado = None
        self.rotulos_quebra = []            # (rótulo, desconto): textos que quebram linha conforme a largura
        self._largura_vista = 0

        # cabeçalho em cima e rodapé embaixo ficam fixos; só o miolo rola
        self._montar_cabecalho()
        self._montar_rodape()
        self.corpo = ctk.CTkScrollableFrame(self, fg_color="transparent",
                                            scrollbar_button_color="#DCE1E8",
                                            scrollbar_button_hover_color="#B8C0CC")
        self.corpo.pack(fill="both", expand=True, padx=MARGEM - 14, pady=(4, 0))
        self.miolo = ctk.CTkFrame(self.corpo, fg_color="transparent")
        self.miolo.pack(fill="both", expand=True, padx=(8, 4), pady=(4, 8))

        self._montar_planilha()
        self._montar_opcoes()
        self._montar_andamento()

        if not (self.planilha and os.path.isfile(self.planilha)):
            self.planilha = ""
        self._trocar_fonte(self.seg_fonte.get())
        if not self.online and self.planilha:
            self.after(200, self._analisar_planilha)
        self.protocol("WM_DELETE_WINDOW", self._ao_fechar)
        self.bind("<Configure>", self._ao_redimensionar, add="+")
        self.after(120, self._ajustar_quebras)
        self.after(60, self._processar_fila)
        self.after(16, self._animar)
        self.after(1000, self._relogio)

    def _centralizar(self, largura, altura):
        self.update_idletasks()
        altura = min(altura, self.winfo_screenheight() - 80)
        x = max(0, (self.winfo_screenwidth() - largura) // 2)
        y = max(0, (self.winfo_screenheight() - altura) // 2 - 20)
        self.geometry(f"{largura}x{altura}+{x}+{y}")

    # ---------- montagem ----------
    def _montar_cabecalho(self):
        topo = linha(self)
        topo.pack(fill="x", padx=(MARGEM, MARGEM + FOLGA_ROLAGEM), pady=(18, 8))
        ctk.CTkLabel(topo, text="AH", font=fonte(16, "bold"), width=46, height=46, corner_radius=12,
                     fg_color=VERDE, text_color="#FFFFFF").pack(side="left", padx=(0, 12))
        self.btn_login = ctk.CTkButton(topo, text="", height=34, corner_radius=8, command=self._fazer_login)
        self.btn_login.pack(side="right")
        textos = linha(topo)
        textos.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(textos, text="Apontamento de Horas", font=fonte(20, "bold"),
                     text_color=TEXTO, anchor="w", height=26).pack(anchor="w")
        ctk.CTkLabel(textos, text="Encerra no ServiceNow os chamados da planilha de controle.",
                     font=fonte(12), text_color=SUAVE, anchor="w", height=20).pack(anchor="w")
        self._atualizar_login()

    def _atualizar_login(self):
        """Sem login: botão em destaque. Com login salvo: fica discreto, só para refazer."""
        if self.ja_logou:
            self.btn_login.configure(text="✓  Login salvo  ·  entrar de novo", width=220, font=fonte(12),
                                     fg_color="transparent", hover_color=HOVER_NEUTRO, text_color=SUAVE)
        else:
            self.btn_login.configure(text="Entrar no ServiceNow e Microsoft", width=250, font=fonte(12, "bold"),
                                     fg_color=AZUL_CLARO, hover_color=AZUL_HOVER, text_color=AZUL)

    def _montar_rodape(self):
        rodape = ctk.CTkFrame(self, fg_color=CARTAO, corner_radius=0)
        rodape.pack(side="bottom", fill="x")
        separador(rodape).pack(fill="x")
        dentro = linha(rodape)
        dentro.pack(fill="x", padx=(MARGEM, MARGEM + FOLGA_ROLAGEM), pady=14)
        self.btn_principal = ctk.CTkButton(
            dentro, text="Encerrar chamados", width=LARGURA_BOTAO_PRINCIPAL, height=46, corner_radius=10,
            fg_color=AZUL, hover_color=AZUL_ESCURO, text_color_disabled="#FFFFFF",
            font=fonte(15, "bold"), command=self._rodar)
        self.btn_principal.pack(side="right")
        self.lbl_dica = ctk.CTkLabel(dentro, text="", font=fonte(12), text_color=SUAVE, anchor="w",
                                     justify="left", wraplength=400)
        self.lbl_dica.pack(side="left", fill="x", expand=True, padx=(0, 16))

    def _montar_planilha(self):
        card = self.card_planilha = Cartao(self.miolo)
        card.pack(fill="x", pady=(0, ESPACO))

        # título + de onde vem a planilha
        cab = linha(card)
        cab.pack(fill="x", padx=PAD, pady=(16, 0))
        titulo_cartao(cab, "Planilha de controle").pack(side="left")
        self.seg_fonte = ctk.CTkSegmentedButton(cab, values=["Online", "Arquivo do computador"], height=28,
                                                font=fonte(12), selected_color=AZUL,
                                                selected_hover_color=AZUL_ESCURO, command=self._trocar_fonte)
        self.seg_fonte.set("Online" if self.online else "Arquivo do computador")
        self.seg_fonte.pack(side="right")

        # qual planilha está em uso (e o botão de escolher, no modo arquivo)
        origem = self.linha_origem = linha(card)
        origem.pack(fill="x", padx=PAD, pady=(6, PAD - 4))
        self.lbl_planilha = ctk.CTkLabel(origem, text="", font=fonte(12), text_color=SUAVE, anchor="w",
                                         justify="left", wraplength=480)
        self.lbl_planilha.pack(side="left", fill="x", expand=True)
        self.btn_planilha = botao_secundario(origem, "Escolher", self._escolher_planilha, width=110, height=32)
        self.rotulos_quebra.append((self.lbl_planilha, 130))

        # modo online: de qual linha começar + conferir
        self.bloco_online = linha(card)
        separador(self.bloco_online).pack(fill="x", pady=(0, 12))
        lin = linha(self.bloco_online)
        lin.pack(fill="x")
        ctk.CTkLabel(lin, text="Começar na linha", font=fonte(13), text_color=TEXTO).pack(side="left")
        self.ent_linha = ctk.CTkEntry(lin, width=96, height=32, corner_radius=8, justify="center",
                                      font=fonte(13), border_width=1, border_color="#CBD3DE",
                                      fg_color="#FFFFFF", text_color=TEXTO)
        self.ent_linha.insert(0, str(self.linha_inicial))
        self.ent_linha.pack(side="left", padx=10)
        self.btn_conferir = botao_secundario(lin, "Conferir planilha", self._conferir_online,
                                             width=150, height=32)
        self.btn_conferir.pack(side="right")
        self.lbl_online_info = ctk.CTkLabel(
            self.bloco_online, font=fonte(11), text_color=SUAVE, anchor="w", justify="left", wraplength=620,
            text="Entram as linhas novas (Status vazio), as com ERRO (tenta de novo) e as com CORRIGIR "
                 "que já foram corrigidas. OK e REPETIDO ficam como estão.")
        self.lbl_online_info.pack(fill="x", pady=(8, 0))
        self.rotulos_quebra.append((self.lbl_online_info, 0))

        # resultado da conferência: cinco blocos sempre na mesma ordem
        self.bloco_resumo = linha(card)
        separador(self.bloco_resumo).pack(fill="x", pady=(0, 10))
        cab_resumo = linha(self.bloco_resumo)
        cab_resumo.pack(fill="x")
        ctk.CTkLabel(cab_resumo, text="Resultado da conferência", font=fonte(12, "bold"),
                     text_color=SUAVE, anchor="w", height=24).pack(side="left")
        self.btn_reler = botao_texto(cab_resumo, "↻  Conferir de novo", self._reler,
                                     cor=AZUL, width=130, height=24)
        blocos = linha(self.bloco_resumo)
        blocos.pack(fill="x", pady=(6, 0))
        self.bl_prontos = Bloco(blocos, "prontos", VERDE, VERDE_CLARO)
        self.bl_ajustados = Bloco(blocos, "com ajuste", AZUL, AZUL_CLARO, lambda: self._ver_lista("ajustados"))
        self.bl_corrigir = Bloco(blocos, "para corrigir", AMARELO, AMARELO_CLARO, self._ver_correcoes)
        self.bl_repetidos = Bloco(blocos, "repetidos", CINZA_TEXTO, CINZA_CLARO,
                                  lambda: self._ver_lista("repetidos"))
        self.bl_pulados = Bloco(blocos, "já concluídos", CINZA_TEXTO, CINZA_CLARO)
        self.blocos_resumo = (self.bl_prontos, self.bl_ajustados, self.bl_corrigir, self.bl_repetidos,
                              self.bl_pulados)
        for i, bloco in enumerate(self.blocos_resumo):
            blocos.grid_columnconfigure(i, weight=1, uniform="resumo")
            bloco.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 3, 0 if i == 4 else 3))

        # avisos da leitura da planilha (faixa colorida)
        self.lbl_aviso_planilha = ctk.CTkLabel(card, text="", font=fonte(11), text_color=AMARELO,
                                               fg_color=AMARELO_CLARO, corner_radius=8, anchor="w",
                                               justify="left", wraplength=600, padx=12, pady=6)
        self.rotulos_quebra.append((self.lbl_aviso_planilha, 28))

    def _montar_opcoes(self):
        """Opções do modo online: cada uma com o nome, uma explicação curta e a chave à direita."""
        card = self.card_opcoes = Cartao(self.miolo)
        titulo_cartao(card, "Opções").pack(anchor="w", padx=PAD, pady=(16, 6))

        lin = linha(card)
        lin.pack(fill="x", padx=PAD)
        self.sw_forms = ctk.CTkSwitch(lin, text="", width=40, progress_color=AZUL,
                                      command=self._trocar_puxar_forms)
        if self.puxar_forms:
            self.sw_forms.select()
        self.sw_forms.pack(side="right")
        self.btn_forms = botao_secundario(lin, "Puxar agora", self._puxar_forms, width=110, height=30)
        self.btn_forms.pack(side="right", padx=(12, 14))
        textos = linha(lin)
        textos.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(textos, text="Puxar respostas do Forms antes de encerrar", font=fonte(13),
                     text_color=TEXTO, anchor="w", height=22).pack(anchor="w")
        desc = ctk.CTkLabel(textos, font=fonte(11), text_color=SUAVE, anchor="w", justify="left", wraplength=420,
                            text="Copia as respostas novas do Forms para a planilha online. "
                                 "\"Puxar agora\" faz só essa cópia, sem encerrar.")
        desc.pack(anchor="w")
        self.rotulos_quebra.append((desc, 190))

        # sub-opção do Forms: só aparece com a chave do Forms ligada
        self.lin_so_puxados = linha(card)
        self.ck_so_puxados = ctk.CTkCheckBox(
            self.lin_so_puxados, text="Encerrar só os chamados puxados nesta rodada", font=fonte(12),
            text_color=TEXTO, checkbox_width=18, checkbox_height=18, border_width=2, corner_radius=4,
            fg_color=AZUL, hover_color=AZUL, command=self._trocar_so_puxados)
        if self.so_puxados:
            self.ck_so_puxados.select()
        self.ck_so_puxados.pack(anchor="w")
        desc = ctk.CTkLabel(self.lin_so_puxados, font=fonte(11), text_color=SUAVE, anchor="w", justify="left",
                            wraplength=420, text="Os que ficaram com ERRO ou CORRIGIR em rodadas anteriores esperam. "
                                                 "Para tentar de novo, desmarque ou desligue o Forms.")
        desc.pack(anchor="w", padx=(26, 0))
        self.rotulos_quebra.append((desc, 120))
        self.sep_forms = separador(card)
        self.sep_forms.pack(fill="x", padx=PAD, pady=12)
        self._mostrar_so_puxados()

        lin = linha(card)
        lin.pack(fill="x", padx=PAD, pady=(0, 16))
        self.ck_varredura = ctk.CTkSwitch(lin, text="", width=40, progress_color=AMARELO,
                                          command=self._trocar_varredura)
        self.ck_varredura.pack(side="right")
        textos = linha(lin)
        textos.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(textos, text="Varredura", font=fonte(13), text_color=TEXTO, anchor="w",
                     height=22).pack(anchor="w")
        desc = ctk.CTkLabel(textos, font=fonte(11), text_color=SUAVE, anchor="w", justify="left", wraplength=540,
                            text="Reconfere todos os chamados a partir da linha inicial, inclusive os que já "
                                 "estão OK. Demora mais; use de vez em quando, para revisar.")
        desc.pack(anchor="w")
        self.rotulos_quebra.append((desc, 70))

        separador(card).pack(fill="x", padx=PAD, pady=(0, 12))
        lin = linha(card)
        lin.pack(fill="x", padx=PAD, pady=(0, 16))
        self.btn_corrigir = botao_secundario(lin, "Corrigir", self._corrigir_terminos, width=100, height=32)
        self.btn_corrigir.pack(side="right")
        textos = linha(lin)
        textos.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(textos, text="Corrigir o término real dos já encerrados", font=fonte(13), text_color=TEXTO,
                     anchor="w", height=22).pack(anchor="w")
        desc = ctk.CTkLabel(textos, font=fonte(11), text_color=SUAVE, anchor="w", justify="left", wraplength=540,
                            text="Para as linhas \"OK - encerrado\" a partir da linha inicial: põe o término real "
                                 "no dia em que o chamado foi encerrado (sábado e domingo ficam no próprio dia). "
                                 "Só muda o término; para depois do primeiro para você conferir.")
        desc.pack(anchor="w")
        self.rotulos_quebra.append((desc, 120))

    def _montar_andamento(self):
        """Cartão do andamento: fica escondido até algo rodar e aparece no topo, acima da planilha."""
        self.cartao = Cartao(self.miolo)
        c = self.cartao
        topo = linha(c)
        topo.pack(fill="x", padx=PAD, pady=(16, 0))
        self.lbl_titulo = ctk.CTkLabel(topo, text="", font=fonte(18, "bold"), text_color=TEXTO, anchor="w")
        self.lbl_titulo.pack(side="left")
        self.lbl_relogio = ctk.CTkLabel(topo, text="", font=fonte(12), text_color=SUAVE)
        self.lbl_relogio.pack(side="right")
        self.lbl_sub = ctk.CTkLabel(c, text="", font=fonte(13), text_color=SUAVE, anchor="w",
                                    justify="left", wraplength=620)
        self.lbl_sub.pack(fill="x", padx=PAD)
        self.rotulos_quebra.append((self.lbl_sub, 0))

        self.barra = ctk.CTkProgressBar(c, height=10, corner_radius=5, progress_color=AZUL, fg_color="#E6EAF0")
        self.barra.set(0)
        self.barra.pack(fill="x", padx=PAD, pady=(12, 14))

        self.tiles = linha(c)
        self.tiles.pack(fill="x", padx=PAD)
        for i in range(3):
            self.tiles.grid_columnconfigure(i, weight=1, uniform="t")
        self.ct_ok = Contador(self.tiles, "encerrados", VERDE, VERDE_CLARO)
        self.ct_ja = Contador(self.tiles, "já estavam encerrados", CINZA_TEXTO, CINZA_CLARO)
        self.ct_erro = Contador(self.tiles, "falharam", VERMELHO, VERMELHO_CLARO)
        self.contadores = (self.ct_ok, self.ct_ja, self.ct_erro)
        for i, t in enumerate(self.contadores):
            t.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 5, 0 if i == 2 else 5))

        rodape = linha(c)
        rodape.pack(fill="x", padx=PAD, pady=(14, 8))
        self.btn_parar = ctk.CTkButton(rodape, text="Parar após este chamado", width=190, height=36,
                                       corner_radius=8, fg_color="transparent", border_width=1,
                                       border_color=VERMELHO, text_color=VERMELHO,
                                       hover_color=VERMELHO_CLARO, font=fonte(13, "bold"),
                                       command=self._pedir_parada)
        self.btn_de_novo = botao_primario(rodape, "Tentar de novo as que falharam", self._rodar, width=230, height=36)
        self.btn_relatorio = botao_secundario(rodape, "Abrir relatório", self._abrir_relatorio, width=130, height=36)
        self.btn_relatorio.pack(side="right")
        self.btn_prints = botao_secundario(rodape, "Prints dos erros", lambda: abrir_no_windows(motor.ERROS_DIR),
                                           width=130, height=36)

        # detalhes técnicos: dentro do próprio cartão, logo abaixo dos botões
        self.btn_detalhes = botao_texto(c, "Ver detalhes técnicos  ▾", self._alternar_detalhes,
                                        width=180, height=26)
        self.btn_detalhes.pack(anchor="w", padx=PAD - 8, pady=(0, 10))
        self.caixa_log = ctk.CTkTextbox(c, height=220, corner_radius=10, border_width=1,
                                        border_color=BORDA, fg_color="#F8FAFC", text_color="#374151",
                                        font=ctk.CTkFont(family="Consolas", size=11), wrap="word")
        for tag, cor in (("ok", VERDE), ("erro", VERMELHO), ("aviso", AMARELO), ("titulo", AZUL)):
            self.caixa_log.tag_config(tag, foreground=cor)
        self.caixa_log.configure(state="disabled")

    # ---------- arrumação da tela ----------
    def _arrumar_planilha(self):
        """Mostra, sempre na mesma ordem, só os blocos que fazem sentido no momento."""
        for w in (self.bloco_online, self.bloco_resumo, self.lbl_aviso_planilha, self.btn_planilha,
                  self.btn_reler):
            w.pack_forget()
        visiveis = []                                    # (bloco, espaço acima dele)
        if self.online:
            visiveis.append((self.bloco_online, 14))
            self.btn_conferir.configure(text="Conferir de novo" if self.resumo is not None
                                        else "Conferir planilha")
            self.card_opcoes.pack(fill="x", pady=(0, ESPACO), after=self.card_planilha)
        else:
            self.btn_planilha.pack(side="right", padx=(12, 0), before=self.lbl_planilha)
            self.btn_reler.pack(side="right")
            self.card_opcoes.pack_forget()
        if self.resumo is not None:
            visiveis.append((self.bloco_resumo, 14))
        if self.lbl_aviso_planilha.cget("text"):
            visiveis.append((self.lbl_aviso_planilha, 12))
        # o último bloco visível leva o respiro do fim do cartão
        self.linha_origem.pack_configure(pady=(6, 0 if visiveis else PAD - 4))
        for n, (bloco, acima) in enumerate(visiveis):
            bloco.pack(fill="x", padx=PAD, pady=(acima, PAD - 4 if n == len(visiveis) - 1 else 0))

    def _definir_aviso(self, texto, erro=False):
        self.lbl_aviso_planilha.configure(text=texto, text_color=VERMELHO if erro else AMARELO,
                                          fg_color=VERMELHO_CLARO if erro else AMARELO_CLARO)

    def _mostrar_cartao(self):
        """Abre o cartão do andamento no topo, acima da planilha."""
        if not self.cartao.winfo_manager():
            self.cartao.pack(fill="x", pady=(0, ESPACO), before=self.card_planilha)
        try:
            self.corpo._parent_canvas.yview_moveto(0.0)
        except Exception:
            pass

    def _ao_redimensionar(self, evento):
        if evento.widget is self and evento.width != self._largura_vista:
            self._largura_vista = evento.width
            self.after(30, self._ajustar_quebras)

    def _ajustar_quebras(self):
        """Os textos longos quebram linha de acordo com a largura da janela."""
        escala = escala_da_tela(self)
        dentro_do_cartao = self.miolo.winfo_width() / escala - 2 * PAD
        if dentro_do_cartao < 200:                       # janela ainda não desenhada
            return
        for rotulo, desconto in self.rotulos_quebra:
            rotulo.configure(wraplength=int(dentro_do_cartao - desconto))
        livre = self.winfo_width() / escala - 2 * MARGEM - FOLGA_ROLAGEM - LARGURA_BOTAO_PRINCIPAL - 20
        self.lbl_dica.configure(wraplength=int(max(160, livre)))

    # ---------- planilha: online ou arquivo ----------
    def _trocar_fonte(self, escolha):
        self.online = escolha == "Online"
        self.itens, self.resumo = [], None
        self._definir_aviso("")
        self._arrumar_planilha()
        if not self.online and self.planilha:
            self._analisar_planilha()
        self._mostrar_planilha()
        self._salvar()
        self._atualizar_dica()

    def _ler_linha_inicial(self):
        try:
            valor = int(self.ent_linha.get().strip())
            if valor < 2:
                raise ValueError
        except ValueError:
            DialogoAviso(self, "Linha inicial", "Digite o número da linha a partir da qual começar (ex.: 1200).")
            return None
        self.linha_inicial = valor
        self._salvar()
        return valor

    def _reler(self):
        self._conferir_online() if self.online else self._analisar_planilha()

    def _conferir_online(self, depois=None):
        """Baixa a planilha online (navegador invisível) e mostra o resumo; `depois` roda em seguida."""
        if self.thread and self.thread.is_alive():
            return
        if depois is None:
            self.parar.clear()            # só conferir: nada da rodada anterior deve interferir
            self.ids_rodada = None
        if self._ler_linha_inicial() is None:
            return

        def trabalho():
            try:
                fila_ui.put(("conferido", (motor.baixar_planilha_para_conferir(), depois)))
            except Exception as erro:
                fila_ui.put(("conferido_erro", motor.motivo_amigavel(erro)))

        self._travar(True, texto_botao="Conferindo a planilha online...")
        self.lbl_planilha.configure(text="Baixando a planilha online para conferir...", text_color=SUAVE)
        self.thread = threading.Thread(target=trabalho, daemon=True)
        self.thread.start()

    def _escolher_planilha(self):
        inicial = os.path.dirname(self.planilha) if self.planilha else None
        caminho = filedialog.askopenfilename(title="Planilha de controle de chamados", initialdir=inicial,
                                             filetypes=[("Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")])
        if caminho:
            self.planilha = os.path.normpath(caminho)
            self._salvar()
            self._analisar_planilha()

    def _analisar_planilha(self):
        """Lê a planilha e mostra quantos chamados estão prontos, para corrigir e já concluídos."""
        self._mostrar_planilha()
        avisos = []
        caminho = self.copia_online if self.online else self.planilha
        try:
            self.itens = motor.ler_itens_da_planilha(
                caminho, notificar=lambda ev, **d: avisos.append(d.get("texto", "")),
                aba=motor.ABA_PLANILHA_ONLINE if self.online else None,
                linha_inicial=self.linha_inicial if self.online else None)
            self.fora_da_rodada = 0
            if self.ids_rodada is not None and not self._varredura():
                pendentes = [i for i in self.itens if not i["ja_concluido"]]
                self.itens = motor.filtrar_rodada(self.itens, self.ids_rodada)
                self.fora_da_rodada = len(pendentes) - sum(1 for i in self.itens if not i["ja_concluido"])
                if self.fora_da_rodada:
                    avisos.append(f"Só os chamados puxados do Forms nesta rodada. {self.fora_da_rodada} linha(s) "
                                  "pendente(s) de antes (ERRO / CORRIGIR) ficam para outra rodada.")
            self.resumo = motor.resumo_da_planilha(self.itens, varredura=self._varredura())
        except Exception as erro:
            self.itens, self.resumo = [], None
            self._definir_aviso(f"Não consegui ler a planilha: {erro}", erro=True)
            self._arrumar_planilha()
            self._atualizar_dica()
            return

        r = self.resumo
        self.bl_prontos.definir(len(r["prontos"]))
        self.bl_ajustados.definir(len(r.get("ajustados") or []))
        self.bl_corrigir.definir(len(r["invalidos"]))
        self.bl_repetidos.definir(len(r.get("repetidos") or []))
        self.bl_pulados.definir(len(r["pulados"]))
        self._definir_aviso("⚠  " + "\n⚠  ".join(avisos) if avisos else "")
        self._arrumar_planilha()
        self._atualizar_dica()

    def _mostrar_planilha(self):
        if self.online:
            self.lbl_planilha.configure(text=f"Planilha de controle  ·  aba “{motor.ABA_PLANILHA_ONLINE}”  "
                                             "·  SharePoint", text_color=SUAVE)
            return
        if self.planilha:
            nome = os.path.basename(self.planilha)
            pasta = os.path.dirname(self.planilha)
            if len(pasta) > 46:
                pasta = "…" + pasta[-45:]
            self.lbl_planilha.configure(text=f"{nome}   ·   {pasta}", text_color=TEXTO)
            self.btn_planilha.configure(text="Trocar")
        else:
            self.lbl_planilha.configure(text="Nenhuma planilha escolhida", text_color=SUAVE)
            self.btn_planilha.configure(text="Escolher")

    def _ver_lista(self, tipo):
        if not self.resumo or not self.resumo.get(tipo):
            return
        itens = self.resumo[tipo]
        alvo = motor.url_planilha(motor.PLANILHA_ONLINE_URL, "editar") if self.online else self.planilha
        if tipo == "ajustados":
            DialogoCorrecoes(self, itens, alvo, titulo=f"{len(itens)} chamado(s) com ajuste automático",
                             explicacao="Vão para o ServiceNow com o ajuste abaixo. O que foi feito fica "
                                        "escrito no Status de cada um.", campo="ajustes")
        else:
            DialogoCorrecoes(self, itens, alvo, titulo=f"{len(itens)} SGM(s) repetido(s)",
                             explicacao="O chamado é encerrado uma vez só. Estas linhas recebem o Status "
                                        "\"Repetido\" e não vão de novo para o ServiceNow.", campo="repetido_de")

    def _ver_correcoes(self):
        if self.resumo and self.resumo["invalidos"]:
            DialogoCorrecoes(self, self.resumo["invalidos"],
                             motor.url_planilha(motor.PLANILHA_ONLINE_URL, "editar") if self.online else self.planilha)

    def _atualizar_dica(self):
        if not self.ja_logou:
            texto = "Primeira vez? Clique em \"Entrar no ServiceNow e Microsoft\", lá em cima, antes de começar."
        elif not self.online and not self.planilha:
            texto = "Escolha a planilha de controle para começar."
        elif self.online and self.resumo is None:
            texto = "Clique em \"Conferir planilha\" para ver quantos chamados estão pendentes (ou já encerre)."
        elif self.resumo is not None and not self.resumo["prontos"]:
            texto = "Nenhum chamado pronto para encerrar nesta planilha."
        else:
            texto = "O navegador abre sozinho. Pode acompanhar por aqui."
        self.lbl_dica.configure(text=texto)

    def _salvar(self):
        salvar_config({"planilha": self.planilha, "ja_logou": self.ja_logou, "online": self.online,
                       "linha_inicial": self.linha_inicial, "puxar_forms": self.puxar_forms,
                       "so_puxados": self.so_puxados})

    def _quando_livre(self, funcao):
        """Chama `funcao` só quando o trabalho anterior (thread) terminou de vez."""
        if self.thread and self.thread.is_alive():
            self.after(100, lambda: self._quando_livre(funcao))
        else:
            funcao()

    def _varredura(self) -> bool:
        return bool(getattr(self, "ck_varredura", None) and self.online and self.ck_varredura.get())

    def _trocar_varredura(self):
        if self._varredura():
            DialogoAviso(self, "Varredura", "Na varredura, o programa abre na tela TODOS os chamados a partir da "
                         f"linha {self.ent_linha.get().strip()}, inclusive os que já estão como OK, e confere um "
                         "por um. Os abertos são encerrados; os que já estavam OK continuam como estão.\n\n"
                         "Demora mais (perto de 15 segundos por chamado). Use uma vez, para revisar.")
        if self.itens:
            self._analisar_planilha()

    # ---------- Forms ----------
    def _trocar_puxar_forms(self):
        self.puxar_forms = bool(self.sw_forms.get())
        self._mostrar_so_puxados()
        self._salvar()

    def _mostrar_so_puxados(self):
        """A sub-opção "só os puxados" só faz sentido com o Forms ligado."""
        if self.puxar_forms:
            self.lin_so_puxados.pack(fill="x", padx=PAD, pady=(10, 0), before=self.sep_forms)
        else:
            self.lin_so_puxados.pack_forget()

    def _trocar_so_puxados(self):
        self.so_puxados = bool(self.ck_so_puxados.get())
        self._salvar()

    def _puxar_forms(self, depois=None):
        """Copia as respostas novas do Forms para a planilha online; `depois` roda em seguida."""
        if self.thread and self.thread.is_alive():
            return
        self.parar.clear()

        def trabalho():
            try:
                fila_ui.put(("forms_ok", (motor.puxar_do_forms(notificar=notificar_tela, parar=self.parar), depois)))
            except Exception as erro:
                traceback.print_exc()
                fila_ui.put(("forms_erro", (motor.motivo_amigavel(erro), depois)))

        self._travar(True, texto_botao="Puxando respostas do Forms...")
        self.lbl_planilha.configure(text="Lendo as respostas do Forms (o navegador abre sozinho)...",
                                    text_color=SUAVE)
        self._mostrar_andamento_forms()
        self.thread = threading.Thread(target=trabalho, daemon=True)
        self.thread.start()

    def _mostrar_andamento_forms(self):
        """Cartão de andamento com o botão Parar também durante a parte do Forms/planilha."""
        self.fase = "forms"
        self.barra.configure(progress_color=AZUL, mode="indeterminate")
        self.barra.start()
        self.lbl_titulo.configure(text="Puxando respostas do Forms")
        self.lbl_sub.configure(text="O navegador abre sozinho. Se algo estiver errado, clique em Parar.")
        self.caixa_log.configure(state="normal")
        self.caixa_log.delete("1.0", "end")
        self.caixa_log.configure(state="disabled")
        for b in (self.btn_de_novo, self.btn_prints):
            b.pack_forget()
        self.tiles.pack_forget()                 # os contadores são só do encerramento dos chamados
        self.btn_parar.configure(state="normal", text="Parar")
        self.btn_parar.pack(side="left")
        self.inicio_execucao = time.time()
        self._mostrar_cartao()

    def _parar_andamento_forms(self, titulo, sub, cor=AZUL):
        self.barra.stop()
        self.barra.configure(mode="determinate", progress_color=cor)
        self.barra.set(1)
        self.alvo_barra = 1.0
        self.lbl_titulo.configure(text=titulo)
        self.lbl_sub.configure(text=sub)
        self.btn_parar.pack_forget()
        self.inicio_execucao = None

    def _forms_terminou(self, final, depois):
        self._travar(False)
        if final.get("parado") or self.parar.is_set():
            self._parar_andamento_forms("Parado", "Parado a seu pedido. O que já foi escrito fica na planilha e "
                                        "nada mais foi apagado do Forms.", cor=AMARELO)
            self._mostrar_planilha()
            DialogoAviso(self, "Parado", "Parei a seu pedido.\n\nO que já tinha sido copiado fica na planilha "
                         "e nada mais foi apagado do Forms. Na próxima vez, ele continua de onde parou.")
            return
        if depois and self.so_puxados:
            self.ids_rodada = list(final.get("ids_escritos") or [])     # só esses serão encerrados
        partes = [f"{final['novas']} resposta(s) nova(s) copiada(s) para a planilha"
                  if final["novas"] else "Nenhuma resposta nova no Forms"]
        if final["nao_escritas"]:
            partes.append(f"{len(final['nao_escritas'])} não puderam ser copiadas (continuam no Forms)")
        if final["apagadas"]:
            partes.append(f"{final['apagadas']} apagada(s) do Forms depois de conferidas")
        if final.get("datas_corrigidas"):
            partes.append(f"datas corrigidas em {final['datas_corrigidas']} linha(s) copiada(s) antes")
        if final.get("datas_nao_corrigidas"):
            partes.append(f"não consegui corrigir as datas das linhas {', '.join(map(str, final['datas_nao_corrigidas']))}")
        aud = final.get("auditoria") or {}
        if final.get("auditoria_arquivo"):
            problemas = []
            if aud.get("faltando"):
                problemas.append(f"{aud['faltando']} resposta(s) do backup não estão na planilha nem no Forms")
            if aud.get("diferentes"):
                problemas.append(f"{aud['diferentes']} linha(s) diferentes do que veio do Forms")
            if aud.get("repetidas"):
                problemas.append(f"{aud['repetidas']} ID(s) repetido(s)")
            if aud.get("estranhas"):
                problemas.append(f"{aud['estranhas']} linha(s) com ID que não veio do Forms")
            partes.append("conferência dos backups: " + ", ".join(problemas))
        elif aud.get("total"):
            partes.append(f"conferência dos backups: tudo certo ({aud.get('iguais', 0)} conferidas)")
        resumo = "; ".join(partes) + "."
        self._log(f"📥 Forms: {resumo}\n", "aviso")
        if final.get("auditoria_arquivo"):
            resumo += "\n\nDetalhes da conferência: " + final["auditoria_arquivo"]
        if final["aviso_apagar"]:
            resumo += "\n\n" + final["aviso_apagar"]
        if final.get("backup"):
            resumo += "\n\nBackup das respostas: " + final["backup"]
        if depois:
            self.lbl_titulo.configure(text="Forms pronto — conferindo a planilha")
            self.lbl_sub.configure(text=resumo.split("\n\n")[0])
            if final["aviso_apagar"] or final["nao_escritas"] or final.get("auditoria_arquivo"):
                DialogoAviso(self, "Forms", resumo)
            self._quando_livre(depois)
        else:
            self._parar_andamento_forms("Forms pronto", resumo.split("\n\n")[0], cor=VERDE)
            DialogoAviso(self, "Respostas do Forms", resumo +
                         "\n\n(Este botão só copia do Forms. Para encerrar, clique em \"Encerrar chamados\".)")
            self._quando_livre(self._conferir_online)

    def _forms_falhou(self, motivo, depois):
        self._travar(False)
        self._mostrar_planilha()
        self._parar_andamento_forms("Não consegui puxar do Forms", motivo, cor=VERMELHO)
        if depois and self.so_puxados:
            DialogoAviso(self, "Não consegui puxar do Forms",
                         f"{motivo}\n\nNada foi apagado do Forms e nada foi encerrado (está marcado para encerrar "
                         "só os chamados puxados nesta rodada).")
            return
        if depois:
            if DialogoConfirmar(self, "Não consegui puxar do Forms",
                                f"{motivo}\n\nNada foi apagado do Forms. Seguir só com o que já está na planilha?",
                                sim="Seguir", nao="Voltar", altura=240).resultado:
                self._quando_livre(depois)
        else:
            DialogoAviso(self, "Não consegui puxar do Forms", f"{motivo}\n\nNada foi apagado do Forms.")

    # ---------- login ----------
    def _fazer_login(self):
        if self.thread and self.thread.is_alive():
            return

        def trabalho():
            try:
                motor.fazer_login(lambda: esperar_resposta_da_tela("login"))
                fila_ui.put(("login_ok", None))
            except Exception as erro:
                fila_ui.put(("login_erro", str(erro)))

        self._travar(True, texto_botao="Aguardando login...")
        self.thread = threading.Thread(target=trabalho, daemon=True)
        self.thread.start()

    # ---------- execução ----------
    def _rodar(self):
        if self.thread and self.thread.is_alive():
            return
        # novo clique em "Encerrar": esquece o "Parar" da rodada anterior (senão a conferência
        # da planilha via o pedido antigo e parava antes de começar)
        self.parar.clear()
        self.ids_rodada = None
        if self.online:
            conferir_e_rodar = lambda: self._conferir_online(depois=self._rodar_conferido)
            if self.puxar_forms:
                self._puxar_forms(depois=conferir_e_rodar)          # Forms -> planilha -> encerrar
            else:
                conferir_e_rodar()                                  # baixa a versão mais nova antes
            return
        if not self.planilha or not os.path.isfile(self.planilha):
            DialogoAviso(self, "Falta a planilha", "Primeiro escolha a planilha de controle de chamados.")
            return
        self._analisar_planilha()
        self._rodar_conferido()

    def _rodar_conferido(self):
        if not self.resumo:
            return
        r = self.resumo
        if not r["prontos"] and self.ids_rodada is not None:
            texto = "Nenhum chamado novo veio do Forms nesta rodada."
            if r["invalidos"]:
                texto = f"Os {len(r['invalidos'])} chamado(s) puxados nesta rodada têm dados para corrigir na planilha."
            if self.fora_da_rodada:
                texto += (f"\n\n{self.fora_da_rodada} linha(s) pendente(s) de rodadas anteriores ficaram de fora; "
                          "para tentar de novo, desmarque \"Encerrar só os chamados puxados nesta rodada\".")
            self._parar_andamento_forms("Nada para encerrar", texto.split("\n\n")[0], cor=AMARELO)
            DialogoAviso(self, "Nada para encerrar", texto)
            return
        if not r["prontos"]:
            texto = "Todos os chamados da planilha já foram concluídos." if not r["invalidos"] else \
                    f"Os {len(r['invalidos'])} chamados restantes têm dados para corrigir na planilha."
            self._parar_andamento_forms("Nada para encerrar", texto, cor=AMARELO)
            DialogoAviso(self, "Nada para encerrar", texto)
            return
        if not self.ja_logou and not DialogoConfirmar(
                self, "Já entrou no ServiceNow?",
                "Na primeira vez é preciso fazer o login pelo botão \"Entrar no ServiceNow e Microsoft\". "
                "Se já fez, pode continuar.", sim="Continuar", nao="Voltar").resultado:
            return
        if r["invalidos"] and not DialogoConfirmar(
                self, f"{len(r['invalidos'])} chamado(s) com dado a corrigir",
                f"Esses ficam de fora e voltam marcados na planilha. Os outros {len(r['prontos'])} "
                "podem ser encerrados agora.", sim="Encerrar os outros", nao="Voltar").resultado:
            return
        if self._varredura() and not DialogoConfirmar(
                self, f"Varredura: conferir {len(r['prontos'])} chamado(s)?",
                f"Vou abrir na tela todos os chamados da linha {self.linha_inicial} em diante. Os abertos são "
                "encerrados; os que já estavam OK continuam como estão. Pode levar bastante tempo "
                f"(~{max(1, len(r['prontos']) * 15 // 60)} min).", sim="Fazer a varredura", nao="Voltar",
                altura=240).resultado:
            return
        so_rodada = self.ids_rodada is not None and not self._varredura()
        if self.online and not self._varredura() and not DialogoConfirmar(
                self, f"Encerrar {len(r['prontos'])} chamado(s)" + (" puxados agora?" if so_rodada else "?"),
                ("Só os que vieram do Forms nesta rodada" +
                 (f"; {self.fora_da_rodada} pendente(s) de antes ficam para outra rodada. " if self.fora_da_rodada
                  else ". ") if so_rodada else
                 f"Da linha {self.linha_inicial} em diante, na aba “{motor.ABA_PLANILHA_ONLINE}”. ") +
                "O resultado de cada um vai para a coluna Status da planilha online.",
                sim="Encerrar", nao="Voltar").resultado:
            return

        self._preparar()
        planilha = self.planilha
        args = dict(online=True, aba=motor.ABA_PLANILHA_ONLINE, linha_inicial=self.linha_inicial,
                    varredura=self._varredura(),
                    somente_ids=None if self._varredura() else self.ids_rodada) \
            if self.online else dict(caminho_planilha=planilha)

        def trabalho():
            try:
                final = motor.executar(**args, notificar=notificar_tela, parar=self.parar)
                fila_ui.put(("fim", final))
            except Exception as erro:
                traceback.print_exc()
                fila_ui.put(("falhou", motor.motivo_amigavel(erro)))

        self.thread = threading.Thread(target=trabalho, daemon=True)
        self.thread.start()

    def _preparar(self):
        self.parar.clear()
        for ct, texto in zip(self.contadores, ("encerrados", "já estavam encerrados", "falharam")):
            ct.legenda(texto)
        self.contagem = {"ok": 0, "ja_encerrado": 0, "erro": 0}
        for ct in self.contadores:
            ct.definir(0, animar=False)
        self.total = 0
        self.alvo_barra = 0
        self.barra.configure(progress_color=AZUL, mode="indeterminate")
        self.barra.start()
        self.lbl_titulo.configure(text="Abrindo o ServiceNow...")
        self.lbl_sub.configure(text="O navegador vai abrir sozinho.")
        self.caixa_log.configure(state="normal")
        self.caixa_log.delete("1.0", "end")
        self.caixa_log.configure(state="disabled")
        for b in (self.btn_de_novo, self.btn_prints):
            b.pack_forget()
        if not self.tiles.winfo_manager():
            self.tiles.pack(fill="x", padx=PAD, after=self.barra)
        self.fase = "encerrar"
        self.btn_parar.configure(state="normal", text="Parar após este chamado")
        self.btn_parar.pack(side="left")
        self.inicio_execucao = time.time()
        self.lbl_relogio.configure(text="⏱ 00:00")
        self._travar(True)
        self._mostrar_cartao()

    def _travar(self, travar, texto_botao="Trabalhando..."):
        estado = "disabled" if travar else "normal"
        for b in (self.btn_principal, self.btn_planilha, self.btn_login, self.btn_reler,
                  self.seg_fonte, self.ent_linha, self.btn_conferir, self.sw_forms, self.btn_forms,
                  self.btn_corrigir,
                  self.ck_varredura):
            b.configure(state=estado)
        for bloco in self.blocos_resumo:
            bloco.travar(travar)
        if travar:
            self.btn_principal.configure(text=texto_botao, fg_color=AZUL_DESATIVADO)
        else:
            self.btn_principal.configure(text="Encerrar chamados", fg_color=AZUL)

    def _pedir_parada(self):
        self.parar.set()
        texto = "Parando..." if self.fase == "forms" else "Parando após este chamado..."
        self.btn_parar.configure(state="disabled", text=texto)

    def _ao_fechar(self):
        if self.thread and self.thread.is_alive():
            if not DialogoConfirmar(self, "A automação ainda está rodando",
                                    "Se fechar agora, o chamado que está aberto pode ficar pela metade. "
                                    "Prefira \"Parar após este chamado\".",
                                    sim="Fechar mesmo assim", nao="Voltar").resultado:
                return
        self.destroy()

    # ---------- eventos do motor ----------
    def _processar_fila(self):
        try:
            for _ in range(300):
                tipo, dado = fila_ui.get_nowait()
                try:
                    self._tratar_item_fila(tipo, dado)
                except Exception:
                    # um erro ao mostrar um evento não pode travar a tela (antes, a fila parava de ser lida
                    # e o programa não respondia mais até ser fechado)
                    self._log_erro_interno(traceback.format_exc())
        except queue.Empty:
            pass
        finally:
            self.after(60, self._processar_fila)

    def _log_erro_interno(self, texto):
        try:
            with open(motor.RESULTADOS_DIR / "erros_tela.log", "a", encoding="utf-8") as f:
                f.write(time.strftime("%d/%m/%Y %H:%M:%S ") + texto + "\n")
        except Exception:
            pass
        try:
            if not (self.thread and self.thread.is_alive()):
                self._travar(False)          # nada rodando: devolve os botões
                self.barra.stop()
        except Exception:
            pass

    def _tratar_item_fila(self, tipo, dado):
        if tipo == "log":
            self._escrever_log(dado)
        elif tipo == "evento":
            self._evento(*dado)
        elif tipo == "pedido":
            self._responder(dado)
        elif tipo == "fim":
            self._finalizar(dado)
        elif tipo == "fim_correcao":
            self._correcao_terminou(dado)
        elif tipo == "falhou":
            self._falhou(dado)
        elif tipo == "conferido":
            self.copia_online, depois = dado
            self._travar(False)
            self._analisar_planilha()
            if depois and self.parar.is_set():
                self._parar_andamento_forms("Parado", "Parado a seu pedido antes de encerrar os chamados.",
                                            cor=AMARELO)
            elif depois:
                self._quando_livre(depois)
        elif tipo == "forms_ok":
            self._forms_terminou(*dado)
        elif tipo == "forms_erro":
            self._forms_falhou(*dado)
        elif tipo == "conferido_erro":
            self._travar(False)
            self._mostrar_planilha()
            DialogoAviso(self, "Não consegui abrir a planilha online", dado)
        elif tipo == "login_ok":
            self.ja_logou = True
            self._salvar()
            self._travar(False)
            self._atualizar_login()
            self._atualizar_dica()
            DialogoAviso(self, "Login salvo", "Pronto! Agora é só clicar em \"Encerrar chamados\".")
        elif tipo == "login_erro":
            self._travar(False)
            DialogoAviso(self, "Não consegui abrir o navegador", dado)

    def _evento(self, evento, dados):
        if evento == "inicio":
            self.total = dados["total"]
            self.barra.stop()
            self.barra.configure(mode="determinate")
            self.barra.set(0)
            self.lbl_titulo.configure(text=f"0 de {self.total} chamados")
        elif evento == "item_inicio":
            item = next((i for i in self.itens if i["linha"] == dados["linha"]), None)
            tecnico = f"  ·  {item['tecnico']}" if item and item["tecnico"] else ""
            self.lbl_titulo.configure(text=f"{dados['n'] - 1} de {dados['total']} chamados")
            self.lbl_sub.configure(text=f"Agora: {dados['sgm']}{tecnico}")
            self._log(f"\n[{dados['n']}/{dados['total']}] {dados['sgm']} (linha {dados['linha']})\n", "titulo")
        elif evento == "item_fim":
            self.contagem[dados["resultado"]] += 1
            self.ct_ok.definir(self.contagem["ok"])
            self.ct_ja.definir(self.contagem["ja_encerrado"])
            self.ct_erro.definir(self.contagem["erro"])
            self.alvo_barra = dados["n"] / dados["total"]
            self.lbl_titulo.configure(text=f"{dados['n']} de {dados['total']} chamados")
            textos = {"ok": ("✔ encerrado", "ok"), "ja_encerrado": ("• já estava encerrado", None),
                      "erro": (f"✘ falhou: {dados.get('motivo', '')}", "erro")}
            texto, tag = textos[dados["resultado"]]
            self._log(f"  {dados.get('texto') or texto}\n", tag)
            self._estimar_termino(dados["n"], dados["total"])
        elif evento == "anotando":
            self.lbl_titulo.configure(text="Anotando o Status na planilha")
            self.lbl_sub.configure(text=f"{dados['n']} de {dados['total']} — os chamados já foram todos tratados.")
            self.btn_parar.pack_forget()
        elif evento == "forms_etapa":
            self.lbl_sub.configure(text=dados["texto"])
            self.lbl_planilha.configure(text=dados["texto"], text_color=SUAVE)
        elif evento == "forms_linha":
            self.lbl_planilha.configure(text=f"Copiando do Forms para a planilha: {dados['n']} de {dados['total']} "
                                             f"(linha {dados['linha']})", text_color=SUAVE)
        elif evento == "aviso":
            self._log(f"⚠  {dados['texto']}\n", "aviso")
            if "sessão" in dados["texto"].lower():
                self.lbl_sub.configure(text=dados["texto"])

    def _estimar_termino(self, feitos, total):
        if not self.inicio_execucao or feitos == 0 or feitos >= total:
            return
        media = (time.time() - self.inicio_execucao) / feitos
        restante = media * (total - feitos)
        hora = time.strftime("%H:%M", time.localtime(time.time() + restante))
        atual = self.lbl_sub.cget("text").split("   ·   Termina")[0]
        self.lbl_sub.configure(text=f"{atual}   ·   Termina por volta das {hora}")

    def _responder(self, pedido):
        if pedido["tipo"] == "conferir_correcao":
            self._chamar_atencao()
            pedido["resposta"] = DialogoConfirmar(
                self, "Confira o primeiro chamado",
                f"Corrigi {pedido['dados']['texto']}.\n\nAbra esse chamado no ServiceNow e veja se o término real "
                "ficou certo. Se estiver, continue com os outros.",
                sim="Continuar", nao="Parar aqui", altura=260).resultado
            pedido["evento"].set()
            return
        if pedido["tipo"] == "login":
            DialogoConfirmar(self, "Faça o login",
                             "Abriram duas janelas. Na primeira, entre no ServiceNow e na conta Microsoft da empresa "
                             "(a planilha online). Na segunda, se usar o Forms, entre com a sua conta pessoal. "
                             "Quando estiver tudo aberto, clique em \"Já entrei\".",
                             sim="Já entrei", nao=None, altura=250)
            pedido["resposta"] = True
        pedido["evento"].set()

    def _finalizar(self, final):
        self._encerrar_execucao()
        self.ids_rodada = None              # o filtro vale só para a rodada que acabou
        if self._varredura() and not final.get("interrompido"):
            self.ck_varredura.deselect()
        c = final["contagem"]
        self.ultimo_resultado = final
        self.ct_ok.definir(c["ok"])
        self.ct_ja.definir(c["ja_encerrado"])
        self.ct_erro.definir(c["erro"])
        if final.get("sessao_expirada"):
            self.barra.configure(progress_color=AMARELO)
            self.lbl_titulo.configure(text="A sessão do ServiceNow expirou")
            self.lbl_sub.configure(text="Clique em \"Entrar no ServiceNow e Microsoft\", faça o login e depois em "
                                        "\"Encerrar chamados\" — os já encerrados são pulados.")
            self.ja_logou = False
            self._salvar()
            self._atualizar_login()
            self._atualizar_dica()
        elif final.get("interrompido"):
            self.lbl_titulo.configure(text="Parado")
            self.lbl_sub.configure(text=f"{c['ok']} encerrado(s) até aqui. Os que faltaram continuam "
                                        "na planilha para a próxima vez.")
        elif c["erro"]:
            self.barra.configure(progress_color=AMARELO)
            self.alvo_barra = 1.0
            self.lbl_titulo.configure(text=f"Terminou — {c['erro']} chamado(s) falharam")
            self.lbl_sub.configure(text="O motivo de cada um está no relatório e nos prints. "
                                        "Muitas vezes é só lentidão do ServiceNow: vale tentar de novo.")
            self.btn_de_novo.pack(side="left")
        else:
            self.barra.configure(progress_color=VERDE)
            self.alvo_barra = 1.0
            self.lbl_titulo.configure(text="Tudo pronto!  ✓")
            partes = [f"{c['ok']} encerrado(s)"]
            if c["ja_encerrado"]:
                partes.append(f"{c['ja_encerrado']} já estavam encerrados")
            self.lbl_sub.configure(text=", ".join(partes) + ".")
        if c["invalido"]:
            self.lbl_sub.configure(text=self.lbl_sub.cget("text")
                                   + f"\n{c['invalido']} ficaram de fora por dado a corrigir na planilha.")
        if c.get("repetido"):
            self.lbl_sub.configure(text=self.lbl_sub.cget("text")
                                   + f"\n{c['repetido']} linha(s) com SGM repetido marcadas como \"Repetido\".")
        if c["erro"]:
            self.btn_prints.pack(side="right", padx=8)
        if final.get("nao_anotados"):
            DialogoAviso(self, "Alguns status não foram anotados",
                         f"As linhas {', '.join(map(str, final['nao_anotados'][:10]))} mudaram de lugar na planilha "
                         "durante a execução. O resultado delas está no relatório.")
        if final.get("status_pendente"):
            DialogoAviso(self, "Status não anotado na planilha",
                         "A planilha ficou aberta no Excel e não deu para anotar o status. "
                         "O resultado está no relatório.")
        if self.online:
            # a cópia baixada antes ficou velha (o status foi escrito online): pede nova conferência
            self.resumo = None
            self._arrumar_planilha()
            self._atualizar_dica()
        else:
            self._analisar_planilha()
        self._chamar_atencao()

    # ---------- correção do término real ----------
    def _corrigir_terminos(self):
        if self.thread and self.thread.is_alive():
            return
        if not self.online:
            DialogoAviso(self, "Só na planilha online",
                         "A correção usa a planilha online (é nela que fica o Status). Mude para \"Online\".")
            return
        linha_inicial = self._ler_linha_inicial()
        if linha_inicial is None:
            return
        if not DialogoConfirmar(
                self, "Corrigir o término real?",
                f"Vou pegar as linhas \"OK - encerrado\" da linha {linha_inicial} em diante e, no ServiceNow, "
                "mudar SÓ o término real para o dia em que cada chamado foi encerrado (atendimento de sábado ou "
                f"domingo fica no próprio dia). Só mexo nos encerrados desde "
                f"{motor.CORRIGIR_ENCERRADOS_DESDE:%d/%m/%Y}.\n\nDepois do primeiro, paro para você conferir.",
                sim="Corrigir", nao="Voltar", altura=280).resultado:
            return
        self._preparar()
        self.fase = "corrigir"
        for ct, texto in zip(self.contadores, ("corrigidos", "já estavam certos", "falharam")):
            ct.legenda(texto)
        self.lbl_titulo.configure(text="Corrigindo o término real...")

        def trabalho():
            try:
                final = motor.corrigir_terminos(
                    notificar=notificar_tela, parar=self.parar, aba=motor.ABA_PLANILHA_ONLINE,
                    linha_inicial=linha_inicial,
                    confirmar_primeiro=lambda texto: esperar_resposta_da_tela("conferir_correcao", texto=texto))
                fila_ui.put(("fim_correcao", final))
            except Exception as erro:
                traceback.print_exc()
                fila_ui.put(("falhou", motor.motivo_amigavel(erro)))

        self.thread = threading.Thread(target=trabalho, daemon=True)
        self.thread.start()

    def _correcao_terminou(self, final):
        self._encerrar_execucao()
        c = final["contagem"]
        self.ultimo_resultado = final
        self.ct_ok.definir(c["ok"])
        self.ct_ja.definir(c["ja_encerrado"])
        self.ct_erro.definir(c["erro"])
        resumo = f"{c['ok']} corrigido(s), {c['ja_encerrado']} já estavam certos"
        if c["erro"]:
            resumo += f", {c['erro']} falharam (motivo no relatório)"
        if final.get("sessao_expirada"):
            self.barra.configure(progress_color=AMARELO)
            self.lbl_titulo.configure(text="A sessão do ServiceNow expirou")
            self.lbl_sub.configure(text=resumo + ". Entre de novo e clique em Corrigir: os já corrigidos são pulados.")
        elif final.get("interrompido"):
            self.barra.configure(progress_color=AMARELO)
            self.lbl_titulo.configure(text="Correção parada")
            self.lbl_sub.configure(text=resumo + ". Clique em Corrigir de novo para continuar: "
                                                 "os já corrigidos são pulados.")
        else:
            self.alvo_barra = 1.0
            self.barra.configure(progress_color=AMARELO if c["erro"] else VERDE)
            self.lbl_titulo.configure(text="Correção terminada" + ("" if c["erro"] else "  ✓"))
            self.lbl_sub.configure(text=resumo + ".")
        if c["erro"]:
            self.btn_prints.pack(side="right", padx=8)
        if final.get("nao_anotados"):
            DialogoAviso(self, "Alguns status não foram anotados",
                         f"As linhas {', '.join(map(str, final['nao_anotados'][:10]))} não receberam "
                         "\"término corrigido\" na planilha. O resultado está no relatório.")
        self.resumo = None
        self._arrumar_planilha()
        self._atualizar_dica()
        self._chamar_atencao()

    def _falhou(self, motivo):
        self._encerrar_execucao()
        self.barra.configure(progress_color=VERMELHO)
        self.lbl_titulo.configure(text="Algo deu errado")
        self.lbl_sub.configure(text=f"{motivo}\nSe precisar, abra \"Ver detalhes técnicos\" e tire um print.")
        self._chamar_atencao()

    def _encerrar_execucao(self):
        self.barra.stop()
        self.barra.configure(mode="determinate")
        self.barra.set(self.alvo_barra)
        self.btn_parar.pack_forget()
        self._travar(False)
        if self.inicio_execucao:
            self.lbl_relogio.configure(text=f"⏱ {formatar_tempo(time.time() - self.inicio_execucao)}")
        self.inicio_execucao = None

    def _chamar_atencao(self):
        self.bell()
        self.deiconify()
        self.lift()
        self.attributes("-topmost", True)
        self.after(400, lambda: self.attributes("-topmost", False))

    def _abrir_relatorio(self):
        if self.ultimo_resultado and self.ultimo_resultado.get("relatorio"):
            abrir_no_windows(self.ultimo_resultado["relatorio"])
            return
        relatorios = sorted(motor.RESULTADOS_DIR.glob("relatorio_*.xlsx"), key=os.path.getmtime) \
            if motor.RESULTADOS_DIR.exists() else []
        if relatorios:
            abrir_no_windows(relatorios[-1])
        else:
            DialogoAviso(self, "Relatório", "O relatório aparece aqui quando a automação terminar.")

    # ---------- log, animação, relógio ----------
    def _log(self, texto, tag=None):
        self.caixa_log.configure(state="normal")
        self.caixa_log.insert("end", texto, tag)
        self.caixa_log.see("end")
        self.caixa_log.configure(state="disabled")

    def _escrever_log(self, texto):
        for linha_log in texto.splitlines(keepends=True):
            tag = "aviso" if "⚠" in linha_log else "ok" if "✅" in linha_log else "erro" if "Erro" in linha_log else None
            self._log(linha_log, tag)

    def _alternar_detalhes(self):
        if self.caixa_log.winfo_manager():
            self.caixa_log.pack_forget()
            self.btn_detalhes.configure(text="Ver detalhes técnicos  ▾")
        else:
            self.caixa_log.pack(fill="x", padx=PAD, pady=(0, 16))
            self.btn_detalhes.configure(text="Esconder detalhes técnicos  ▴")

    def _animar(self):
        if self.barra.cget("mode") == "determinate":
            atual = self.barra.get()
            if abs(self.alvo_barra - atual) > 0.002:
                self.barra.set(atual + (self.alvo_barra - atual) * 0.18)
        for ct in self.contadores:
            ct.passo()
        self.after(16, self._animar)

    def _relogio(self):
        if self.inicio_execucao:
            self.lbl_relogio.configure(text=f"⏱ {formatar_tempo(time.time() - self.inicio_execucao)}")
        self.after(1000, self._relogio)


# =====================================================================
#                              JANELAS
# =====================================================================
class DialogoBase(ctk.CTkToplevel):
    def __init__(self, pai, titulo, largura, altura):
        super().__init__(pai, fg_color=FUNDO)
        self.title(titulo)
        self.resizable(False, False)
        self.resultado = None
        self.largura, self.altura = largura, altura
        self.transient(pai)
        self.after(250, lambda: aplicar_icone(self))
        pai.update_idletasks()
        x = pai.winfo_rootx() + (pai.winfo_width() - largura) // 2
        y = pai.winfo_rooty() + max(40, (pai.winfo_height() - altura) // 3)
        self.geometry(f"{largura}x{altura}+{max(0, x)}+{max(0, y)}")
        self.bind("<Escape>", lambda _: self.destroy())

    def _caber_texto(self):
        """Se o texto for maior que a altura pedida, a janela cresce — os botões nunca ficam cortados."""
        try:
            self.update_idletasks()
            try:
                escala = float(ctk.ScalingTracker.get_window_scaling(self)) or 1.0
            except Exception:
                escala = 1.0
            precisa = int(self.winfo_reqheight() / escala) + 2
            limite = int((self.winfo_screenheight() - 120) / escala)
            if precisa > self.altura:
                self.altura = min(precisa, limite)
                self.geometry(f"{self.largura}x{self.altura}")
        except Exception:
            pass

    def _esperar(self):
        self.lift()
        self.after(50, self.grab_set)
        self.wait_window()


class DialogoConfirmar(DialogoBase):
    def __init__(self, pai, titulo, texto, sim="OK", nao="Cancelar", largura=460, altura=200):
        super().__init__(pai, titulo, largura, altura)
        botoes = linha(self)
        botoes.pack(side="bottom", fill="x", padx=24, pady=20)     # primeiro: garante o lugar dos botões
        ctk.CTkLabel(self, text=titulo, font=fonte(17, "bold"), text_color=TEXTO, anchor="w",
                     justify="left", wraplength=largura - 48).pack(fill="x", padx=24, pady=(22, 6))
        ctk.CTkLabel(self, text=texto, font=fonte(13), text_color=SUAVE, justify="left",
                     anchor="w", wraplength=largura - 48).pack(fill="x", padx=24)
        btn_sim = botao_primario(botoes, sim, self._sim, width=max(110, 9 * len(sim)))
        btn_sim.pack(side="right")
        if nao:
            botao_texto(botoes, nao, self.destroy, height=38, width=100).pack(side="right", padx=8)
        self.bind("<Return>", lambda _: self._sim())
        self.after(100, btn_sim.focus_set)
        self._caber_texto()
        self._esperar()

    def _sim(self):
        self.resultado = True
        self.destroy()


class DialogoAviso(DialogoConfirmar):
    def __init__(self, pai, titulo, texto):
        super().__init__(pai, titulo, texto, sim="Entendi", nao=None, altura=190)


class DialogoCorrecoes(DialogoBase):
    """Lista as linhas da planilha que precisam de correção, com o motivo."""
    def __init__(self, pai, invalidos, planilha, titulo=None, explicacao=None, campo="problemas"):
        super().__init__(pai, "Corrigir na planilha", 640, 480)
        self.planilha = planilha
        ctk.CTkLabel(self, text=titulo or f"{len(invalidos)} chamado(s) para corrigir na planilha",
                     font=fonte(17, "bold"), text_color=TEXTO).pack(anchor="w", padx=24, pady=(22, 2))
        ctk.CTkLabel(self, text=explicacao or "Eles não vão para o ServiceNow até serem corrigidos. "
                                "Depois de corrigir, clique em \"Conferir de novo\".",
                     font=fonte(12), text_color=SUAVE, wraplength=590, justify="left",
                     anchor="w").pack(anchor="w", padx=24, pady=(0, 10))

        botoes = linha(self)
        botoes.pack(side="bottom", fill="x", padx=24, pady=18)
        botao_primario(botoes, "Fechar", self.destroy, width=110).pack(side="right")
        botao_secundario(botoes, "Abrir planilha", self._abrir, width=130).pack(side="right", padx=8)

        lista = ctk.CTkScrollableFrame(self, fg_color=CARTAO, corner_radius=12, border_width=1,
                                       border_color=BORDA, scrollbar_button_color="#DCE1E8")
        lista.pack(fill="both", expand=True, padx=24)
        lista.grid_columnconfigure(1, weight=1)
        for r, item in enumerate(invalidos):
            ctk.CTkLabel(lista, text=f"Linha {item['linha']}", font=fonte(12, "bold"), text_color=TEXTO,
                         width=70, anchor="nw").grid(row=r * 2, column=0, sticky="nw", padx=(12, 6), pady=(10, 0))
            ctk.CTkLabel(lista, text=item["sgm"] or "(sem SGM)", font=fonte(12, "bold"), text_color=AZUL,
                         anchor="w").grid(row=r * 2, column=1, sticky="w", pady=(10, 0))
            textos = item[campo] if campo != "repetido_de" else [f"Mesmo SGM da linha {item['repetido_de']} — não vai de novo"]
            ctk.CTkLabel(lista, text="\n".join("• " + p for p in textos), font=fonte(12),
                         text_color=SUAVE, anchor="w", justify="left", wraplength=440).grid(
                row=r * 2 + 1, column=1, sticky="w", pady=(0, 10))
        self._esperar()

    def _abrir(self):
        if str(self.planilha).startswith("http"):
            webbrowser.open(self.planilha)
        else:
            abrir_no_windows(self.planilha)


if __name__ == "__main__":
    if sys.platform == "win32":
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Automacoes.ApontamentoHoras")
        except Exception:
            pass
    App().mainloop()
