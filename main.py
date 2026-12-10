"""
Apontamento de horas — encerramento de chamados no ServiceNow a partir da planilha.

Lê os chamados (SGM, técnico, data, horários, validador) da planilha de
controle, abre cada SGM no ServiceNow, entra no MAN e faz:
Aceitar → Start Work → Retomar Trabalho → Não aplicar material →
Início/Término real → Informações de fechamento → Encerrado Concluído.

LOGIN: o script usa um perfil de navegador salvo — não digita usuário/senha.
  Primeiro uso (login manual):   python main.py --login
  Uso normal:                    python main.py [caminho_da_planilha.xlsx]

Também é o "motor" do aplicativo (app_apontamento.py): a tela chama
ler_itens_da_planilha(), executar() e fazer_login() diretamente.

O que precisar ser ajustado para o seu ambiente está marcado com:  🔧 AJUSTE AQUI
"""

import os
import re
import sys
import time
import unicodedata
from datetime import date, datetime, time as dtime, timedelta, timezone
from pathlib import Path

try:
    from dotenv import load_dotenv
    load_dotenv(Path(__file__).resolve().with_name(".env"))
except ImportError:
    pass


# ============================================================================
# CONFIGURAÇÕES
# ============================================================================
# 🔧 AJUSTE AQUI — endereço do ServiceNow (o .env, se existir, tem prioridade)
SERVICENOW_URL = os.getenv("SERVICENOW_URL") or "https://sua-instancia.service-now.com"
# lista "Tarefas de ordem de serviço" aberta por dentro da navegação do ServiceNow (nav_to)
SERVICENOW_TASK_LIST_URL = (os.getenv("SERVICENOW_TASK_LIST_URL")
                            or SERVICENOW_URL + "/nav_to.do?uri=%2Fwm_task_list.do"
                               "%3Fsysparm_query%3D%26sysparm_first_row%3D1%26sysparm_view%3D")
EXCEL_ONLINE_URL = os.getenv("EXCEL_ONLINE_URL", "")   # legado (modo linha de comando)

# ---------- Planilha online (Excel Online / SharePoint) ----------
# 🔧 AJUSTE AQUI — planilha de controle, aba e linha a partir da qual processar
PLANILHA_ONLINE_URL = os.getenv("PLANILHA_ONLINE_URL", "")   # link de compartilhamento da planilha
ABA_PLANILHA_ONLINE = os.getenv("ABA_PLANILHA_ONLINE", "base")
LINHA_INICIAL_PADRAO = int(os.getenv("LINHA_INICIAL", "2"))

# Pasta de trabalho: perfil do navegador (login salvo), prints de erro e relatórios.
# Fica no AppData do usuário — vale tanto rodando pelo PyCharm quanto pelo aplicativo.
PASTA_DADOS = Path(os.getenv("APONTAMENTO_DADOS")
                   or Path(os.environ.get("LOCALAPPDATA", Path.home())) / "ApontamentoHoras" / "dados")
DOWNLOAD_DIR = PASTA_DADOS / "downloads"
USER_DATA_DIR = PASTA_DADOS / "perfil_navegador"
# o Forms usa a conta Microsoft PESSOAL: fica num navegador separado, para não confundir o
# login da empresa (com duas contas, a Microsoft para em "Escolha uma conta")
FORMS_USER_DATA_DIR = PASTA_DADOS / "perfil_forms"
ERROS_DIR = PASTA_DADOS / "erros"
RESULTADOS_DIR = PASTA_DADOS / "resultados"

# 🔧 AJUSTE AQUI — o Forms exporta a data como texto M/D/AAAA (americano) e o
# Excel em português converte as que têm dia <= 12 invertendo dia e mês
# (ex: "11/3/2026" = 3 de novembro vira 11 de março). Com True, as datas que
# já chegam como data do Excel têm dia e mês destrocados.
DATAS_INVERTIDAS_PELO_EXCEL = True
# A partir desta resposta (ID), as linhas são copiadas do Forms pelo PRÓPRIO programa,
# que grava a data certa — a regra acima só vale para as linhas mais antigas (coladas à mão).
PRIMEIRO_ID_COPIADO_PELO_PROGRAMA = 27269

# 🔧 AJUSTE AQUI — a data de atendimento pode ser até N dias antes do envio do formulário
# (coluna "Hora de início"); mais que isso costuma ser dia/mês trocado na digitação.
MAX_DIAS_ATENDIMENTO_ANTES_DO_ENVIO = 31
# 🔧 AJUSTE AQUI — o BI da equipe conta os chamados pela data do TÉRMINO REAL. Com True, o
# término real vai com o DIA EM QUE O PROGRAMA ENCERRA (com a hora informada pelo técnico);
# o início real continua com o dia e a hora do atendimento. Com False, os dois vão com o dia
# do atendimento.
# Exceção: atendimento no sábado ou domingo (ninguém roda o programa) fica com o término no
# próprio dia, para continuar na semana dele.
TERMINO_NO_DIA_DO_FECHAMENTO = True

# 🔧 AJUSTE AQUI — horário usado quando a planilha diz "Dia inteiro"
HORARIO_DIA_INTEIRO = {"inicio": "07:00", "termino": "15:48"}

# Status escritos na coluna "Status" da planilha. Linhas com estes status são
# puladas na próxima execução.
# Status escritos na planilha: sempre começam com a palavra-chave (é ela que dá a cor)
#   OK (verde) · CORRIGIR (amarelo) · ERRO (vermelho) · REPETIDO (cinza)
STATUS_CONCLUIDO = "OK - encerrado"
STATUS_JA_ENCERRADO = "OK - já estava encerrado ({estado})"     # estado lido no ServiceNow
ESTADO_CONFERIDO_NA_TELA = "conferido na tela"
STATUS_REPETIDO = "REPETIDO - mesmo SGM da linha {linha}"
STATUS_CORRIGIR = "CORRIGIR - {motivo}"
STATUS_ERRO = "ERRO - {motivo}"
# Status que fazem a linha ser pulada nas próximas execuções (comparados pelo começo,
# sem acento/maiúscula). "Encerrado concluído" é o que a equipe já usava.
STATUS_QUE_PULAM = ("ok -", "ok –", "concluido", "ja encerrado", "encerrado concluido", "repetido")


def estado_e_encerrado(estado: str) -> bool:
    """Estado do ServiceNow que significa chamado fechado (encerrado, fechado ou cancelado)."""
    e = sem_acento(estado or "")
    return bool(re.search(r"encerrad|fechad|cancelad|closed|cancel", e))


def status_pula(texto) -> bool:
    s = sem_acento(texto or "")
    if not s.startswith(STATUS_QUE_PULAM):
        return False
    # "já encerrado" marcado pela consulta rápida antiga: confiava no campo "ativo" da API e
    # marcou chamados ainda abertos (ex.: Atribuído). Esses voltam a ser conferidos:
    if s.startswith(("ok - ja estava encerrado", "ja encerrado no servicenow")):
        m = re.search(r"\((.+)\)\s*$", s)
        if m is None:
            # "OK - já estava encerrado" sem estado (versões de 10/11) → confere de novo;
            # "Já encerrado no ServiceNow" sem estado (versão antiga, abria a tela) → vale
            return not s.startswith("ok - ja estava encerrado")
        # Só vale o que foi conferido NA TELA. Estado entre parênteses veio da consulta pela API
        # (versão de 09–10/11, que errou alguns): abre na tela uma vez para ter certeza.
        return m.group(1).strip() == sem_acento(ESTADO_CONFERIDO_NA_TELA)
    return True

# ---------- Colunas da planilha ----------
# Procuradas PELO NOME do cabeçalho (sem ligar para acento/maiúscula). Se não
# achar, usa a posição padrão (0 = coluna A).
COLUNAS = {
    "envio":     (["hora de inicio"], 2),                                                     # C (envio do Forms)
    "sgm":       (["numero chamado sgm", "numer chamad", "numero chamado", "chamado sgm", "sgm"], 4),  # E
    "tecnico":   (["tecnico", "nome do tecnico"], 6),                                         # G
    "data":      (["data de atendimento do chamado", "data de atendimento", "data"], 8),      # I
    "inicio":    (["horario de inicio do atendimento", "horario de inicio", "inicio"], 9),    # J
    "termino":   (["horario do fim do atendimento", "horario de termino", "fim", "termino"], 10),  # K
    "validador": (["nome do validador", "validador"], 11),                                    # L
    "matricula": (["matricula do validador", "matricula"], 12),                               # M
}

# ---------- Seletores do ServiceNow ----------
# 🔧 AJUSTE AQUI se algum seletor não bater com o seu ServiceNow
SELETOR_SERVICENOW_CARREGADO = "iframe#gsft_main, #gsft_main, sn-polaris-layout, table.data_list_table, form"
SELETOR_LISTA_CARREGADA = "table.data_list_table, .list2_no_records, tr.list2_no_records"
SELETOR_FORM_MAN = "input[id='sys_display.wm_task.assigned_to']"
SELETOR_CAMPO_INICIO_REAL = "input[id='wm_task.work_start']"
SELETOR_CODIGO_FECHAMENTO = "select[id='wm_task.u_fsm_close_code']"


# ---------- Forms (de onde vêm os chamados) ----------
FORMS_URL = os.getenv("FORMS_URL", "")   # link de edição do formulário (Microsoft Forms)
# domínio da conta corporativa, para escolher a conta certa na tela "Escolha uma conta"
DOMINIO_CONTA = os.getenv("DOMINIO_CONTA", "").lstrip("@")
# perguntas do Forms, na ordem — vão para as colunas E..N da aba (B=ID, C=início, D=conclusão)
FORMS_PERGUNTAS = ["numero chamado sgm", "coordenador", "tecnico", "matricula do tecnico",
                   "data de atendimento", "horario de inicio", "horario do fim", "nome do validador",
                   "matricula do validador", "observacao"]
FUSO_BRASILIA = timezone(timedelta(hours=-3))


class FormsLoginNecessario(Exception):
    """O Forms pediu login (conta Microsoft pessoal)."""


class ChamadoJaEncerrado(Exception):
    """O MAN abriu somente leitura e sem nenhuma ação disponível."""


class SessaoExpirada(Exception):
    """O ServiceNow mandou para a tela de login."""


# ============================================================================
# AVISOS PARA QUEM ESTÁ USANDO (terminal ou aplicativo)
# ============================================================================
def notificar_no_terminal(evento, **dados):
    """Versão padrão: escreve no terminal. O aplicativo passa a própria função."""
    if evento == "item_inicio":
        print(f"\n[{dados['n']}/{dados['total']}] {dados['sgm']} (linha {dados['linha']})")
    elif evento == "item_fim":
        marca = {"ok": "✔ encerrado", "ja_encerrado": "• já estava encerrado", "erro": "✘ falhou"}
        print(f"[{dados['n']}/{dados['total']}] {dados['sgm']} → {marca[dados['resultado']]}"
              + (f": {dados['motivo']}" if dados.get("motivo") else ""))
    elif evento == "inicio":
        print(f"{dados['total']} chamado(s) para processar"
              + (f" | {dados['pulados']} já concluído(s) na planilha" if dados["pulados"] else "")
              + (f" | {dados['invalidos']} com dado a corrigir na planilha" if dados["invalidos"] else ""))
    elif evento == "aviso":
        print(f"⚠️  {dados['texto']}")


# ============================================================================
# LIMPEZA DOS DADOS DA PLANILHA
# ============================================================================
def sem_acento(texto) -> str:
    """'José Antônio' -> 'jose antonio' (para comparar sem ligar para acento/maiúscula)."""
    texto = unicodedata.normalize("NFD", str(texto))
    return "".join(c for c in texto if unicodedata.category(c) != "Mn").lower().strip()


def texto_limpo(valor) -> str:
    """Texto sem espaços sobrando; número inteiro do Excel sem o '.0' (123456.0 -> '123456')."""
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    return re.sub(r"\s+", " ", str(valor)).strip()


def normalizar_sgm(valor):
    """
    Devolve (sgm, problema). sgm no formato SGM + 7 dígitos, ou None.
    Aceita: SGM0001234 | sgm 0001234 | SGM-1234 | 1234 | 0001234 no | 1234.0 (número do Excel)
    """
    if valor is None or str(valor).strip() == "":
        return None, None
    if isinstance(valor, (datetime, date, dtime, timedelta)):
        return None, f"Na coluna do SGM há uma data/horário ('{valor}') em vez do número do chamado"
    if isinstance(valor, (int, float)):
        if float(valor).is_integer() and 0 < valor < 10_000_000:
            return f"SGM{int(valor):07d}", None
        return None, f"SGM '{valor}' não é um número de chamado válido"

    texto = sem_acento(valor).upper()
    compacto = re.sub(r"[\s\-_./#:]+", "", texto)

    if re.fullmatch(r"\d{1,2}:\d{2}(:\d{2})?", str(valor).strip()):
        return None, f"Na coluna do SGM há um horário ('{valor}') em vez do número do chamado"
    if compacto.startswith("MAN"):
        return None, f"'{valor}' é um número MAN — a planilha precisa do número SGM"
    encontrados = re.findall(r"SGM0*(\d{1,7})(?!\d)", compacto)
    if len(set(encontrados)) > 1:
        return None, f"Mais de um SGM na mesma célula ('{valor}')"
    if encontrados:
        return f"SGM{int(encontrados[0]):07d}", None
    m = re.match(r"0*(\d{1,7})(?!\d)", compacto)
    if m and re.fullmatch(r"\d+[A-Z]*", compacto):   # número com sobra de texto: '0001234NO'
        return f"SGM{int(m.group(1)):07d}", None
    return None, f"SGM '{valor}' fora do formato esperado (SGM + 7 dígitos)"


def normalizar_hora(valor, papel: str = "inicio"):
    """
    Converte os formatos variados da planilha em datetime.time (ou None).
    Aceita: 07:00 | 7 | 7h | 7hrs | 07.00 hs | 8,30 | 08;20 | 15h48 | 7h30min | 0730 | 1548
            08:30:00 | 8:30h | 'às 8h' | '8 horas' | 3pm | Dia inteiro | hora do Excel
    """
    if valor is None or (isinstance(valor, str) and not valor.strip()):
        return None
    if isinstance(valor, datetime):
        return valor.time()
    if isinstance(valor, dtime):
        return valor
    if isinstance(valor, timedelta):              # célula formatada como duração [h]:mm
        seg = int(valor.total_seconds()) % 86400
        return dtime(seg // 3600, seg % 3600 // 60, seg % 60)

    if isinstance(valor, (int, float)):
        v = float(valor)
        if 0 <= v < 1:                              # fração do dia (hora do Excel)
            seg = round(v * 86400) % 86400
            return dtime(seg // 3600, seg % 3600 // 60, seg % 60)
        if 1 <= v < 24:                             # 7 -> 07:00 | 8.30 -> 08:30
            h = int(v)
            m = round((v - h) * 100)
            return dtime(h, m) if m < 60 else None
        if v.is_integer() and 100 <= v <= 2359:     # 730 -> 07:30 | 1548 -> 15:48
            h, m = divmod(int(v), 100)
            return dtime(h, m) if h < 24 and m < 60 else None
        return None

    texto = sem_acento(valor)
    if "dia inteiro" in texto or "integral" in texto:
        return datetime.strptime(HORARIO_DIA_INTEIRO[papel], "%H:%M").time()

    tarde = bool(re.search(r"\d\s*pm\b", texto))
    texto = re.sub(r"\b(as|a partir das|das|ate)\b", " ", texto)
    texto = re.sub(r"(horas|hora|hrs|hr|hs|min|am|pm)", lambda m: "h" if m.group(1).startswith("h") else "", texto)
    texto = (texto.replace("h", ":").replace(";", ":").replace(".", ":")
                  .replace(",", ":").replace(" ", ""))
    texto = re.sub(r":+", ":", texto)

    if re.fullmatch(r"\d{3,4}", texto):            # '0730' / '1548'
        texto = f"{texto[:-2]}:{texto[-2:]}"
    m = re.fullmatch(r"(\d{1,2})(?::(\d{1,2}))?(?::(\d{1,2}))?:?", texto)
    if not m:
        return None
    h, mi, s = int(m.group(1)), int(m.group(2) or 0), int(m.group(3) or 0)
    if m.group(2) and len(m.group(2)) == 1:        # '8:3' = 8h30 (como em '8,3')
        mi *= 10
    if tarde and h < 12:
        h += 12
    if h == 24 and mi == 0 and s == 0:             # '24:00' = fim do dia
        return dtime(23, 59, 59)
    if h > 23 or mi > 59 or s > 59:
        return None
    return dtime(h, mi, s)


def normalizar_data(valor, invertida: bool = True):
    """
    Converte a data (data do Excel, texto M/D/AAAA, D/M/AAAA, ISO...) em date.
    invertida=False: linha copiada pelo programa (data do Excel já está certa).
    """
    if isinstance(valor, (datetime, date)):
        data = valor.date() if isinstance(valor, datetime) else valor
        if invertida and DATAS_INVERTIDAS_PELO_EXCEL and data.day <= 12:
            data = date(data.year, data.day, data.month)
        return data
    if isinstance(valor, (int, float)) and 30000 < valor < 60000:   # número de série do Excel
        return (datetime(1899, 12, 30) + timedelta(days=int(valor))).date()
    if isinstance(valor, str) and valor.strip():
        texto = valor.strip()
        # Texto vem no formato americano M/D/AAAA (export do Forms); depois os outros
        formatos = ("%m/%d/%Y", "%m/%d/%Y %H:%M:%S", "%m/%d/%Y %H:%M", "%d/%m/%Y", "%m/%d/%y", "%d/%m/%y",
                    "%d.%m.%Y", "%d-%m-%Y",
                    "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d")
        if not invertida:      # linha do programa: ISO e o jeito brasileiro (D/M) primeiro
            formatos = ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y") + formatos
        for fmt in formatos:
            try:
                return datetime.strptime(texto, fmt).date()
            except ValueError:
                continue
    return None


def formatar_data_hora_servicenow(valor: datetime) -> str:
    return valor.strftime("%d/%m/%Y %H:%M:%S")


def termino_para_servicenow(inicio_real: str, termino_real: str, agora: datetime = None) -> str:
    """
    Término real que vai para o ServiceNow (ver TERMINO_NO_DIA_DO_FECHAMENTO): o dia de hoje
    com a hora do fim do atendimento. Se essa hora ainda não chegou, usa a hora atual (o
    ServiceNow não aceita término no futuro). Mantém o término do atendimento quando o
    atendimento foi no sábado ou domingo (fica na semana dele) ou quando ficaria antes do
    início (atendimento hoje, mais tarde).
    """
    if not TERMINO_NO_DIA_DO_FECHAMENTO or not termino_real:
        return termino_real
    fmt = "%d/%m/%Y %H:%M:%S"
    try:
        termino = datetime.strptime(termino_real, fmt)
        inicio = datetime.strptime(inicio_real, fmt) if inicio_real else None
    except ValueError:
        return termino_real
    if termino.weekday() >= 5:              # sábado (5) ou domingo (6): fica no dia do atendimento
        return termino_real
    agora = (agora or datetime.now()).replace(microsecond=0)
    novo = datetime.combine(agora.date(), termino.time())
    if novo > agora:
        novo = agora
    if inicio and novo <= inicio:
        return termino_real
    return formatar_data_hora_servicenow(novo)


def nomes_conferem(nome_planilha: str, valor_servicenow: str) -> bool:
    """
    Confere o PRIMEIRO nome da planilha contra o campo 'Atribuído a', palavra
    por palavra e sem acento. Aceita 'Mario.cezario', 'MARIO CEZARIO', 'Mário'
    contra '1704 - Manutenção - Mario Cezario'.
    """
    partes = [p for p in re.split(r"[^a-z0-9]+", sem_acento(nome_planilha)) if p]
    if not partes:
        return True
    palavras_servicenow = set(re.split(r"[^a-z0-9]+", sem_acento(valor_servicenow)))
    return partes[0] in palavras_servicenow


def localizar_colunas(ws):
    """Acha cada coluna pelo nome do cabeçalho; devolve {campo: índice} e a linha do cabeçalho."""
    for linha_cab in range(1, 6):
        titulos = {i: sem_acento(c.value) for i, c in enumerate(ws[linha_cab]) if c.value}
        achadas = {}
        for campo, (apelidos, _) in COLUNAS.items():
            for apelido in apelidos:                          # do mais específico ao mais genérico
                idx = next((i for i, t in titulos.items() if t == apelido), None)
                if idx is None:
                    idx = next((i for i, t in titulos.items()
                                if apelido in t and i not in achadas.values()), None)
                if idx is not None:
                    achadas[campo] = idx
                    break
        if "sgm" in achadas and len(achadas) >= 4:
            faltando = [c for c in COLUNAS if c not in achadas]
            for campo in faltando:
                achadas[campo] = COLUNAS[campo][1]
            return achadas, linha_cab, faltando
    return {c: pos for c, (_, pos) in COLUNAS.items()}, 1, list(COLUNAS)


def ler_itens_da_planilha(caminho_arquivo, notificar=notificar_no_terminal, aba: str = None,
                          linha_inicial: int = None) -> list:
    """
    Lê e confere a planilha. Cada item volta com 'problemas' (lista de textos):
    item com problema não vai para o ServiceNow — é para corrigir na planilha.
    """
    import openpyxl

    wb = openpyxl.load_workbook(caminho_arquivo, data_only=True)
    if aba and aba not in wb.sheetnames:
        raise RuntimeError(f"A aba “{aba}” não existe na planilha (abas: {', '.join(wb.sheetnames)})")
    ws = wb[aba] if aba else wb.active
    colunas, linha_cab, nao_achadas = localizar_colunas(ws)
    if nao_achadas:
        notificar("aviso", texto="Não achei pelo nome as colunas: " + ", ".join(nao_achadas)
                                 + " — usando a posição padrão delas. Confira se a planilha mudou.")

    status_col = None
    id_col = 1                                         # coluna B ("ID" da resposta), se não achar pelo nome
    for c in ws[linha_cab]:
        if sem_acento(c.value or "") == "status":
            status_col = c.column - 1
        if sem_acento(c.value or "") == "id":
            id_col = c.column - 1

    itens, vistos = [], {}
    hoje = date.today()
    try:
        backups_forms = carregar_backups_forms()       # respostas que este computador copiou do Forms
    except Exception:
        backups_forms = {}
    # 1ª linha copiada pelo programa: dela para baixo as datas estão certas, mesmo que um ID
    # tenha saído errado (ex.: "7360" no lugar de "27360" fazia a data ser lida com dia/mês trocados)
    linha_programa = None
    for r in ws.iter_rows(min_row=linha_cab + 1, min_col=id_col + 1, max_col=id_col + 1):
        v = texto_limpo(r[0].value)
        if v.isdigit() and int(v) >= PRIMEIRO_ID_COPIADO_PELO_PROGRAMA:
            linha_programa = r[0].row
            break
    for row in ws.iter_rows(min_row=max(linha_cab + 1, linha_inicial or 0)):
        def valor(campo):
            idx = colunas[campo]
            return row[idx].value if idx < len(row) else None

        bruto_sgm = valor("sgm")
        sgm, problema_sgm = normalizar_sgm(bruto_sgm)
        if sgm is None and problema_sgm is None:
            continue                                   # linha sem SGM: ignora

        linha = row[0].row
        problemas = [problema_sgm] if problema_sgm else []
        avisos = []
        ajustes = []    # o que o programa resolveu por conta (vai no Status e no relatório)

        id_linha = texto_limpo(row[id_col].value) if id_col < len(row) else ""
        invertida = not ((id_linha.isdigit() and int(id_linha) >= PRIMEIRO_ID_COPIADO_PELO_PROGRAMA)
                         or (linha_programa is not None and linha >= linha_programa))
        data = normalizar_data(valor("data"), invertida)
        inicio = normalizar_hora(valor("inicio"), "inicio")
        termino = normalizar_hora(valor("termino"), "termino")
        envio = normalizar_data(valor("envio"), invertida)   # quando o formulário foi preenchido
        # linha copiada do Forms pelo próprio programa: as datas certas estão no backup
        # (a versão anterior gravava data do Excel, que aqui seria lida com dia e mês trocados)
        # linha copiada do Forms por este computador e ainda não consertada (dia/mês trocados
        # pela versão anterior): a data certa está no backup
        b = backups_forms.get(id_linha)
        if b:
            if mesma_data_em_outro_formato(valor("data"), _data_do_backup(b["data"])):
                data = _data_do_backup(b["data"]).date()
            if mesma_data_em_outro_formato(valor("envio"), _data_do_backup(b["inicio"])):
                envio = _data_do_backup(b["inicio"]).date()
        if data is None:
            problemas.append(f"Data de atendimento não reconhecida ('{texto_limpo(valor('data'))}')")
        elif data > hoje:
            problemas.append(f"Data de atendimento no futuro ({data:%d/%m/%Y}) — confira dia e mês")
        elif envio and data > envio:
            problemas.append(f"Data de atendimento ({data:%d/%m/%Y}) depois do envio do formulário "
                             f"({envio:%d/%m/%Y}) — confira dia e mês")
        elif envio and (envio - data).days > MAX_DIAS_ATENDIMENTO_ANTES_DO_ENVIO:
            # decisão da equipe: encerra com a data da planilha, mas deixa registrado
            ajustes.append(f"data {data:%d/%m/%Y} mantida ({(envio - data).days} dias antes do envio)")

        # Horário não reconhecido (ex.: 'Ronda de inspeção' ou em branco) → horário padrão
        if inicio is None:
            padrao = datetime.strptime(HORARIO_DIA_INTEIRO["inicio"], "%H:%M").time()
            bruto = texto_limpo(valor('inicio'))
            ajustes.append(f"início {repr(bruto) if bruto else 'vazio'} virou {padrao:%H:%M}")
            inicio = padrao
        if termino is None:
            padrao = datetime.strptime(HORARIO_DIA_INTEIRO["termino"], "%H:%M").time()
            bruto = texto_limpo(valor('termino'))
            ajustes.append(f"término {repr(bruto) if bruto else 'vazio'} virou {padrao:%H:%M}")
            termino = padrao
        # Término antes do início → os dois foram digitados trocados
        if termino < inicio:
            ajustes.append(f"início e término trocados ({termino:%H:%M}/{inicio:%H:%M})")
            inicio, termino = termino, inicio

        inicio_dt = datetime.combine(data, inicio) if data and inicio else None
        termino_dt = datetime.combine(data, termino) if data and termino else None
        if inicio_dt and termino_dt and termino_dt == inicio_dt:
            problemas.append(f"Início e término iguais ({inicio:%H:%M})")

        validador = texto_limpo(valor("validador"))
        matricula = re.sub(r"\.0$", "", texto_limpo(valor("matricula")))
        if not validador:
            problemas.append("Nome do validador em branco")
        if not matricula:
            problemas.append("Matrícula do validador em branco")

        if sgm and sgm in vistos:
            avisos.append(f"SGM repetido na planilha (também na linha {vistos[sgm]})")
        elif sgm:
            vistos[sgm] = linha

        status_atual = texto_limpo(row[status_col].value) if status_col is not None and status_col < len(row) else ""
        itens.append({
            "linha": linha,
            "id": texto_limpo(row[id_col].value) if id_col < len(row) else "",
            "coluna_id": id_col,
            "sgm": sgm or texto_limpo(bruto_sgm),
            "inicio_real": formatar_data_hora_servicenow(inicio_dt) if inicio_dt else "",
            "termino_real": formatar_data_hora_servicenow(termino_dt) if termino_dt else "",
            "tecnico": texto_limpo(valor("tecnico")),
            "validador": validador,
            "matricula": matricula,
            "problemas": problemas,
            "avisos": avisos,
            "ajustes": ajustes,
            "ja_concluido": status_pula(status_atual),       # OK / REPETIDO: chamado já tratado
            "status_atual": status_atual,
        })
    return itens


def normalizar_id(valor) -> str:
    """ID do Forms como texto: 27300, "27300" e 27300.0 viram "27300"."""
    s = texto_limpo(valor)
    return s[:-2] if s.endswith(".0") else s


def filtrar_rodada(itens, ids) -> list:
    """
    Deixa só as linhas das respostas puxadas do Forms nesta rodada (`ids`). As linhas já
    resolvidas (OK / REPETIDO) continuam, para o programa ainda achar chamado repetido.
    Com `ids` None, devolve tudo.
    """
    if ids is None:
        return itens
    ids = {normalizar_id(i) for i in ids}
    return [i for i in itens if i["ja_concluido"] or normalizar_id(i.get("id")) in ids]


def status_ja_resolvido(texto) -> bool:
    """O Status diz que o chamado já foi encerrado (pelo programa ou já estava)."""
    return sem_acento(texto or "").startswith(("ok -", "ok –", "concluido", "encerrado concluido",
                                               "ja encerrado"))


def resumo_da_planilha(itens, varredura: bool = False) -> dict:
    """
    Separa o que vai para o ServiceNow. SGM repetido: só a primeira linha válida
    é encerrada; as outras viram "Repetido" (inclusive se o SGM já foi concluído
    numa linha anterior).
    """
    # Entram as linhas em que o programa tem o que fazer:
    #   Status vazio (nova) · ERRO (tenta de novo) · CORRIGIR (confere de novo: se já
    #   corrigiram, encerra; se não, continua CORRIGIR). OK e REPETIDO: nada a fazer.
    # Varredura: confere TODAS as linhas (inclusive OK), abrindo cada chamado na tela.
    if varredura:
        itens = [{**i, "ja_concluido": False} for i in itens]
    pulados = [i for i in itens if i["ja_concluido"]]
    tratados = {i["sgm"]: i["linha"] for i in pulados if i["sgm"].startswith("SGM")}
    prontos, invalidos, repetidos = [], [], []
    for i in (i for i in itens if not i["ja_concluido"] and not i["problemas"]):
        if i["sgm"] in tratados:
            repetidos.append({**i, "repetido_de": tratados[i["sgm"]]})
        else:
            tratados[i["sgm"]] = i["linha"]
            prontos.append(i)
    for i in (i for i in itens if not i["ja_concluido"] and i["problemas"]):
        if i["sgm"].startswith("SGM") and i["sgm"] in tratados:
            repetidos.append({**i, "repetido_de": tratados[i["sgm"]]})   # o mesmo chamado já vai por outra linha
        else:
            invalidos.append(i)
    return {"prontos": prontos, "invalidos": invalidos, "pulados": pulados,
            "repetidos": sorted(repetidos, key=lambda i: i["linha"]),
            "ajustados": [i for i in prontos if i["ajustes"]]}


# ============================================================================
# SERVICENOW (fluxo dentro do chamado — mesma sequência da versão anterior)
# ============================================================================
def aguardar_pagina(alvo, seletor: str = None, timeout: int = 30000, estado: str = "visible") -> None:
    """
    Espera o documento carregar (domcontentloaded) e, se informado, o `seletor`
    no `estado` pedido ("visible" ou "attached" — use "attached" para inputs
    ocultos). O ServiceNow nunca fica em "networkidle" (polling/websocket).
    """
    alvo.wait_for_load_state("domcontentloaded", timeout=timeout)
    if seletor:
        alvo.locator(seletor).first.wait_for(state=estado, timeout=timeout)
    else:
        alvo.wait_for_timeout(1000)


def baixar_planilha_excel_online(page) -> Path:
    from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
    try:
        with page.expect_download(timeout=30000) as download_info:
            try:
                page.goto(EXCEL_ONLINE_URL, timeout=30000)
            except Exception:
                pass  # esperado: a navegação "falha" porque virou download direto
        download = download_info.value
    except PlaywrightTimeoutError:
        raise RuntimeError("Nenhum download começou em 30s ao acessar o Excel Online — "
                           "a sessão da Microsoft provavelmente expirou. Faça o login de novo.")
    caminho_arquivo = DOWNLOAD_DIR / "planilha_chamados.xlsx"
    download.save_as(caminho_arquivo)
    if download.failure():
        raise RuntimeError(f"Download falhou: {download.failure()}")
    return caminho_arquivo


class SessaoMicrosoftExpirada(Exception):
    """O SharePoint/Excel Online mandou para a tela de login da Microsoft."""


def url_planilha(url: str, modo: str) -> str:
    """Link da planilha sem os parâmetros extras; modo 'download' ou 'editar'."""
    base = url.strip().split("?")[0]
    return base + ("?download=1" if modo == "download" else "?web=1")


def _salvar_planilha_baixada(conteudo: bytes) -> Path:
    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)
    caminho = DOWNLOAD_DIR / "planilha_online.xlsx"
    caminho.write_bytes(conteudo)
    return caminho


def _baixar_pelo_navegador(context, url_download: str) -> bytes:
    """Plano B: baixa como se fosse um clique no navegador (mesmo caminho de rede/proxy do Edge)."""
    page = context.new_page()
    try:
        with page.expect_download(timeout=90_000) as info:
            try:
                page.goto(url_download, timeout=60_000)
            except Exception:
                pass                                  # "Download is starting" é o esperado
            if "login" in page.url.lower():
                raise SessaoMicrosoftExpirada()
        caminho = info.value.path()
        return Path(caminho).read_bytes()
    finally:
        try:
            page.close()
        except Exception:
            pass


def baixar_planilha_online(context, url: str, tentativas: int = 3) -> Path:
    """
    Baixa uma cópia da planilha usando o login da Microsoft do navegador da automação.
    A rede da empresa (proxy) às vezes derruba a conexão ("ECONNRESET"): tenta de novo
    algumas vezes e, se não der, baixa pelo próprio navegador.
    """
    url_download = url_planilha(url, "download")
    ultimo = ""
    for tentativa in range(1, tentativas + 1):
        try:
            resposta = context.request.get(url_download, timeout=120_000)
            conteudo = resposta.body()
        except Exception as erro:
            ultimo = resumir_erro(erro)
            print(f"  (download da planilha falhou: {ultimo} — tentativa {tentativa} de {tentativas})")
            time.sleep(2 * tentativa)
            continue
        if resposta.status == 200 and conteudo.startswith(b"PK"):
            return _salvar_planilha_baixada(conteudo)
        if "login" in resposta.url.lower() or b"<html" in conteudo[:500].lower():
            raise SessaoMicrosoftExpirada()
        ultimo = f"HTTP {resposta.status}"
        time.sleep(2 * tentativa)
    print("  (baixando a planilha pelo navegador...)")
    try:
        conteudo = _baixar_pelo_navegador(context, url_download)
    except SessaoMicrosoftExpirada:
        raise
    except Exception as erro:
        raise RuntimeError(f"Não consegui baixar a planilha online — a conexão caiu ({ultimo}; pelo navegador: "
                           f"{resumir_erro(erro)}). Confira a internet/VPN e tente de novo.")
    if not conteudo.startswith(b"PK"):
        raise RuntimeError("Não consegui baixar a planilha online (o arquivo veio incompleto). Tente de novo.")
    return _salvar_planilha_baixada(conteudo)


def baixar_quando_salvar(context, url: str, pronto, notificar=None, parado=None,
                         espera_max: int = 240, intervalo: int = 20):
    """
    O download traz a última versão SALVA da planilha, e o Excel Online leva de alguns
    segundos a ~2 minutos para salvar o que acabou de ser digitado. Baixa de novo, de
    tempos em tempos, até `pronto(caminho)` dar True (ou o tempo acabar).
    Devolve (caminho, ficou_pronto).
    """
    inicio = time.time()
    limite = inicio + espera_max
    while True:
        caminho = baixar_planilha_online(context, url)
        if pronto(caminho):
            return caminho, True
        if time.time() >= limite or (parado and parado()):
            return caminho, False
        if notificar:
            passou = int(time.time() - inicio)
            notificar("forms_etapa", texto=f"Esperando o Excel Online salvar o que foi escrito "
                                           f"({passou // 60}:{passou % 60:02d} de no máximo {espera_max // 60} min)...")
        for _ in range(intervalo):
            if parado and parado():
                return caminho, False
            time.sleep(1)


COLAR_EM_BLOCO = True          # cola as respostas novas em blocos em vez de digitar uma por uma
TAMANHO_BLOCO_COLAR = 100        # 90 respostas = uma colagem só (se der errado, desfaz e digita)


def letra_coluna_status(caminho, aba: str) -> str:
    """Letra da coluna 'Status' na aba (cria logo após a última coluna, se não existir)."""
    import openpyxl
    from openpyxl.utils import get_column_letter
    wb = openpyxl.load_workbook(caminho, read_only=True)
    ws = wb[aba] if aba in wb.sheetnames else wb.active
    ultima = 0
    for linha in ws.iter_rows(min_row=1, max_row=5):
        for c in linha:
            if c.value is None:
                continue
            ultima = max(ultima, c.column)
            if sem_acento(c.value) == "status":
                wb.close()
                return get_column_letter(c.column)
    wb.close()
    return get_column_letter(ultima + 1)


class EscritorStatusOnline:
    """
    Escreve o Status direto na planilha aberta no Excel Online (em outra aba do
    navegador da automação), pela Caixa de Nome: vai até a célula e digita.
    Antes de cada escrita confere se a linha ainda tem o MESMO SGM — se alguém
    inserir/apagar linhas durante a execução, não escreve no lugar errado.
    """
    SELETORES_CAIXA_NOME = ["#FormulaBar-NameBox-input", "input[aria-label='Caixa de Nome']",
                            "input[aria-label='Name Box']", "input[aria-label*='Caixa de nome' i]"]
    SELETORES_BARRA_FORMULA = ["#formulaBarTextDivId", "[aria-label='Barra de fórmulas']",
                               "[aria-label='Formula Bar']", "[role='textbox'][aria-label*='órmula']"]

    def __init__(self, context, url: str, aba: str, coluna_status: str, notificar):
        self.aba, self.coluna, self.notificar = aba, coluna_status, notificar
        self.nao_anotados = []
        self.page = context.new_page()
        self.page.goto(url_planilha(url, "editar"), wait_until="domcontentloaded", timeout=120_000)
        if "login" in self.page.url.lower():
            raise SessaoMicrosoftExpirada()
        self.frame = self.page.frame_locator("#WacFrame_Excel_0")
        self.caixa_nome = self._achar(self.SELETORES_CAIXA_NOME, "a Caixa de Nome", espera=90_000)
        self.barra = self._achar(self.SELETORES_BARRA_FORMULA, "a barra de fórmulas", espera=15_000)

    def _achar(self, seletores, descricao, espera):
        limite = time.time() + espera / 1000
        papeis = {"a Caixa de Nome": [("combobox", r"Caixa de Nome|Name Box"), ("textbox", r"Caixa de Nome|Name Box")],
                  "a barra de fórmulas": [("textbox", r"Barra de f.rmulas|Formula Bar")]}
        while time.time() < limite:
            candidatos = [self.frame.locator(sel).first for sel in seletores]
            candidatos += [self.frame.get_by_role(papel, name=re.compile(nome, re.I)).first
                           for papel, nome in papeis.get(descricao, [])]
            for loc in candidatos:
                try:
                    if loc.count() and loc.is_visible():
                        return loc
                except Exception:
                    pass
            time.sleep(1)
        raise RuntimeError(f"Não encontrei {descricao} do Excel Online — a planilha abriu? "
                           "(se pediu login da Microsoft, use \"Entrar\" e tente de novo)")

    SELETORES_DIALOGO = ["[role='alertdialog']", "[role='dialog']"]

    JS_DIALOGO = r"""() => {
        for (const d of document.querySelectorAll("[role='alertdialog'],[role='dialog']")) {
            const r = d.getBoundingClientRect();
            if (!r.width || !r.height) continue;
            const t = (d.innerText || '').trim();
            if (/f[óo]rmula|problema|erro|error|inv[áa]lid|n[ãa]o (é|e) poss[íi]vel|sintaxe|syntax|verifique se o nome/i.test(t)) return t.slice(0, 200);
        }
        return '';
    }"""

    def _frame_excel(self):
        if getattr(self, "_frame_cache", None) is None:
            try:
                self._frame_cache = self.page.locator("#WacFrame_Excel_0").element_handle(timeout=5_000).content_frame()
            except Exception:
                self._frame_cache = None
        return self._frame_cache

    def _dialogo_aberto(self) -> str:
        """Texto do aviso/diálogo do Excel que estiver aberto na frente da planilha ('' se nenhum)."""
        frame = self._frame_excel()
        if frame is not None:
            try:
                return frame.evaluate(self.JS_DIALOGO) or ""
            except Exception:
                self._frame_cache = None
        if getattr(self, "frame", None) is None:
            return ""
        for sel in self.SELETORES_DIALOGO:
            loc = self.frame.locator(sel)
            try:
                for i in range(min(loc.count(), 5)):
                    d = loc.nth(i)
                    if d.is_visible():
                        texto = (d.inner_text(timeout=2_000) or "").strip()
                        # só avisos de erro (painéis laterais do Excel também usam role=dialog)
                        if re.search(r"f[óo]rmula|problema|erro|error|inv[áa]lid|n[ãa]o (é|e) poss[íi]vel|sintaxe|syntax",
                                     texto, re.I):
                            return texto[:200]
            except Exception:
                pass
        return ""

    def _destravar(self) -> str:
        """Fecha diálogo de erro e cancela edição pendente (Esc). Devolve o texto do diálogo, se havia."""
        aviso = self._dialogo_aberto()
        if aviso:
            for sel in ("button:has-text('OK')", "button:has-text('Ok')", "button[aria-label*='Fechar' i]",
                        "button[aria-label*='Close' i]"):
                try:
                    botao = self.frame.locator(sel).first
                    if botao.count() and botao.is_visible():
                        botao.click(timeout=2_000)
                        break
                except Exception:
                    pass
        for _ in range(2):
            try:
                self.page.keyboard.press("Escape")
            except Exception:
                pass
        if aviso:
            self.page.wait_for_timeout(300)
        return aviso

    def _esperar_barra(self, antes, minimo: float = 0.8) -> None:
        """
        O Excel Online atualiza a barra de fórmulas um pouco DEPOIS de mudar de célula.
        Espera ela mudar em relação a `antes`; se o conteúdo for igual (ex.: duas células
        vazias), espera `minimo` segundos — sem isso, lia o conteúdo da célula anterior.
        """
        limite = time.time() + minimo
        while time.time() < limite:
            agora = self.texto_atual()
            if agora is not None and agora != antes:
                return
            self.page.wait_for_timeout(50)

    def ir_para(self, celula: str, tentativas: int = 3) -> bool:
        """
        Vai até a célula. Devolve True só se a Caixa de Nome confirmar o endereço.
        Tenta de novo algumas vezes: logo depois de abrir, o Excel Online às vezes ainda
        não responde à Caixa de Nome.
        """
        for tentativa in range(tentativas):
            if self._ir_para_uma_vez(celula):
                return True
            if self._dialogo_aberto():
                self._destravar()
            self.page.wait_for_timeout(1500 * (tentativa + 1))
        self.diagnostico = (f"Caixa de Nome mostra {self._caixa_nome_bruto()!r}, posição {self.posicao()!r}, "
                            f"barra {self.texto_atual()!r}, aviso {self._dialogo_aberto()!r}")
        print(f"  (não cheguei em {celula}: {self.diagnostico})")
        self.foto_erro(f"nao_chegou_{celula}")
        return False

    def foto_erro(self, nome: str) -> None:
        """Guarda uma foto da planilha aberta (ajuda a entender o que travou)."""
        if getattr(self, "_fotos", 0) >= 3:
            return
        self._fotos = getattr(self, "_fotos", 0) + 1
        try:
            criar_pastas()
            destino = RESULTADOS_DIR / f"erro_excel_{datetime.now():%Y%m%d_%H%M%S}_{nome}.png"
            self.page.screenshot(path=str(destino), full_page=False)
            print(f"  (foto da tela salva em {destino})")
        except Exception:
            pass

    def _ir_para_uma_vez(self, celula: str) -> bool:
        self._destravar()
        antes = self.texto_atual()
        self.caixa_nome.click()
        self.caixa_nome.fill(f"{self.aba}!{celula}")
        self.caixa_nome.press("Enter")
        alvo = celula.upper()
        limite = time.time() + 3
        while time.time() < limite:
            bruto = self._caixa_nome_bruto()
            # enquanto o Excel não navega, a caixa ainda mostra o que digitamos ("base!B15819")
            if bruto == alvo:
                self._esperar_barra(antes)
                return self.foco_na_planilha()
            self.page.wait_for_timeout(80)
        if self.posicao() == alvo:              # Excel que mantém o nome da aba: aceita, com folga
            self.page.wait_for_timeout(600)
            self._esperar_barra(antes)
            return self.foco_na_planilha()
        return False

    def _caixa_nome_bruto(self) -> str:
        try:
            return self.caixa_nome.input_value(timeout=2_000).strip().upper()
        except Exception:
            return ""

    def texto_estavel(self, segundos: float = 2.0):
        """Lê a barra de fórmulas até ela ficar igual em duas leituras seguidas (≈ 0,3 s)."""
        anterior, limite = self.texto_atual(), time.time() + segundos
        while time.time() < limite:
            self.page.wait_for_timeout(300)
            agora = self.texto_atual()
            if agora is not None and agora == anterior:
                return agora
            anterior = agora
        return anterior

    def ler_esperando(self, celula: str, aceitar, segundos: float = 3.0):
        """
        Vai até a célula e espera o conteúdo esperado aparecer na barra de fórmulas
        (o Excel Online demora a atualizar). Devolve (True, valor) ou (False, último valor lido).
        """
        if not self.ir_para(celula):
            return False, None
        valor, limite = None, time.time() + segundos
        while time.time() < limite:
            valor = self.texto_atual()
            if valor is not None and aceitar(valor):
                return True, valor
            self.page.wait_for_timeout(100)
        return False, valor

    JS_FOCO_NA_CAIXA = r"""() => {
        const a = document.activeElement;
        if (!a) return false;
        const rotulo = (a.getAttribute('aria-label') || '') + ' ' + (a.id || '');
        return /NameBox|Caixa de Nome|Name Box/i.test(rotulo);
    }"""

    def foco_na_planilha(self) -> bool:
        """
        Depois de usar a Caixa de Nome, o Excel Online às vezes deixa o cursor NELA. Digitar
        aí escreve na Caixa de Nome ("A sintaxe deste nome...") em vez da célula. Espera o
        cursor voltar para a planilha; se não voltar, devolve False e nada é digitado.
        """
        frame = self._frame_excel()
        if frame is None:
            return True
        for tentativa in range(30):
            try:
                if not frame.evaluate(self.JS_FOCO_NA_CAIXA):
                    return True
            except Exception:
                return True
            if tentativa == 10:
                # ainda na caixa: confirma de novo o endereço com Enter (o Excel leva o cursor para a célula)
                self.caixa_nome.press("Enter")
            self.page.wait_for_timeout(80)
        return False

    def posicao(self) -> str:
        """Célula onde o Excel está agora (pela Caixa de Nome), ex.: 'B15800'."""
        try:
            return self.caixa_nome.input_value(timeout=2_000).strip().upper().split("!")[-1]
        except Exception:
            return ""

    def texto_atual(self):
        """Conteúdo da célula onde o Excel está (barra de fórmulas); None se não deu para ler."""
        try:
            return self.barra.inner_text(timeout=3_000).strip()
        except Exception:
            return None

    def ler(self, celula: str) -> str:
        if not self.ir_para(celula):
            return ""
        return (self.texto_estavel() or "").strip()

    def confere_linha(self, linha: int, coluna_id: int, id_esperado: str) -> bool:
        """A linha ainda é a mesma resposta? Espera o ID (coluna B) aparecer na barra de fórmulas."""
        from openpyxl.utils import get_column_letter
        if not id_esperado:
            return False
        ok, _ = self.ler_esperando(f"{get_column_letter(coluna_id + 1)}{linha}",
                                   lambda v: re.sub(r"\.0$", "", v.strip()) == id_esperado)
        return ok

    def anotar(self, linha: int, coluna_id: int, id_esperado: str, texto: str) -> bool:
        if not self.confere_linha(linha, coluna_id, id_esperado):
            # alguém inseriu/apagou linhas? procura a mesma resposta (ID) um pouco acima/abaixo
            for desvio in (1, -1, 2, -2, 3, -3, 4, -4, 5, -5):
                if linha + desvio > 1 and self.confere_linha(linha + desvio, coluna_id, id_esperado):
                    self.notificar("aviso", texto=f"A resposta ID {id_esperado} mudou da linha {linha} para "
                                                  f"{linha + desvio} — anotei na linha nova.")
                    linha += desvio
                    break
            else:
                self.nao_anotados.append(linha)
                self.notificar("aviso", texto=f"Linha {linha} não é mais a resposta ID {id_esperado} (a planilha "
                                              "mudou?) — status NÃO anotado, só no relatório.")
                return False
        celula = f"{self.coluna}{linha}"
        if not self.ir_para(celula):
            # trava de segurança: sem a confirmação da Caixa de Nome, não digita nada
            self.nao_anotados.append(linha)
            self.notificar("aviso", texto=f"Não consegui posicionar na célula {celula} — status NÃO anotado.")
            return False
        texto = texto_para_celula(texto)
        for tentativa in (1, 2):
            if tentativa == 2 and not self.ir_para(celula):
                break
            # o apóstrofo na frente diz ao Excel "isto é texto" — nunca vira fórmula; ele não aparece na célula
            self.page.keyboard.type("'" + texto, delay=5)
            self.page.keyboard.press("Delete")      # descarta o "autocompletar" do Excel, se aparecer
            self.page.keyboard.press("Enter")
            self.page.wait_for_timeout(500)
            erro_excel = self._destravar()
            if erro_excel:
                self.notificar("aviso", texto=f"O Excel recusou o texto na célula {celula} "
                                              f"(\"{erro_excel[:80]}\") — tentando de novo.")
                continue
            ok, _ = self.ler_esperando(celula, lambda v: v.lstrip("'").startswith(texto[:20]))
            if ok:
                return True
        self.nao_anotados.append(linha)
        self.notificar("aviso", texto=f"Não consegui confirmar o status na célula {celula} — confira essa linha.")
        return False

    def ler_ou_none(self, celula: str):
        """Como ler(), mas devolve None se não conseguiu chegar na célula (≠ célula vazia)."""
        if not self.ir_para(celula):
            return None
        try:
            valor = self.texto_estavel()
            return valor.strip() if valor is not None else None
        except Exception:
            return None

    def escrever_linha(self, linha: int, valores: list, coluna_inicial: str = "B") -> str:
        """
        Escreve uma linha nova a partir de `coluna_inicial`. `valores` = [(texto, como_texto)].
        Devolve "ok", "ocupada" (a 1ª célula já tem algo) ou "erro".
        Rápido: depois do Enter o Excel volta sozinho para o começo da linha de baixo,
        então normalmente não precisa ir até a célula pela Caixa de Nome.
        """
        celula = f"{coluna_inicial}{linha}"
        self.motivo_erro = ""
        if self._caixa_nome_bruto() != celula.upper() and not self.ir_para(celula):
            self.motivo_erro = f"não consegui chegar na célula {celula}"
            return "erro"
        atual = self.texto_estavel()
        if atual is None or not self.foco_na_planilha():
            self.motivo_erro = "o cursor não voltou para a planilha"
            return "erro"
        if atual.strip():
            return "ocupada"
        antes = ""
        for i, (texto, como_texto) in enumerate(valores):
            texto = texto_para_celula(texto, limite=500)
            if texto:
                alvo = ("'" if como_texto else "") + texto
                for tentativa in range(3):
                    self.page.keyboard.type(alvo)
                    if como_texto:
                        self.page.keyboard.press("Delete")   # descarta o "autocompletar" do Excel
                    if self._barra_mostra(alvo):
                        break
                    # o Excel perdeu alguma tecla: cancela SÓ esta célula (Esc) e digita de novo
                    self.page.keyboard.press("Escape")
                    self.page.wait_for_timeout(400)
                else:
                    self.page.keyboard.press("Escape")
                    self.motivo_erro = f"o Excel não aceitou o valor '{texto[:30]}' (coluna {i + 1} da linha)"
                    return "erro"
            if i == len(valores) - 1:
                antes = self.texto_atual()
            self.page.keyboard.press("Tab" if i < len(valores) - 1 else "Enter")
        aviso = self._dialogo_aberto()
        if aviso:
            self._destravar()
            self.motivo_erro = f"o Excel mostrou um aviso: {aviso[:80]}"
            return "erro"
        # o Enter leva para o começo da linha de baixo; se não foi, confere a linha escrita
        proxima = f"{coluna_inicial}{linha + 1}"
        for _ in range(10):
            if self.posicao() == proxima.upper():
                self._esperar_barra(antes)      # a próxima linha lê a barra: precisa estar atualizada
                return "ok"
            self.page.wait_for_timeout(60)
        lido = self.ler_ou_none(celula)
        if lido is not None and re.sub(r"\.0$", "", lido.lstrip("'")) == valores[0][0]:
            return "ok"
        self.motivo_erro = f"depois de escrever, a célula {celula} mostrou {lido!r}"
        return "erro"

    def ids_ao_vivo(self, primeira_linha: int, limite: int = 400, coluna: str = "B") -> list:
        """
        Lê na planilha ABERTA (não no download, que pode estar atrasado) os IDs que já existem
        a partir de `primeira_linha`, até achar uma célula vazia. Devolve [(linha, id)].
        """
        achados = []
        for linha in range(primeira_linha, primeira_linha + limite):
            valor = self.ler_ou_none(f"{coluna}{linha}")
            if valor is None:
                raise RuntimeError(f"não consegui ler a célula {coluna}{linha} na planilha aberta "
                                   f"({getattr(self, 'diagnostico', '')})")
            valor = re.sub(r"\.0$", "", valor.strip().lstrip("'"))
            if not valor:
                break
            achados.append((linha, valor))
        return achados

    def fechar(self) -> None:
        """Fecha a planilha: ao fechar, o Excel Online termina de salvar o que foi digitado."""
        try:
            self.page.close()
        except Exception:
            pass

    def limpar_linha_incompleta(self, linha: int, ident: str, coluna_inicial: str = "B",
                                coluna_final: str = "N") -> bool:
        """
        Apaga uma linha que o próprio programa deixou pela metade (confere o ID antes).
        Devolve True se a linha ficou vazia.
        """
        limpo = lambda v: re.sub(r"\.0$", "", (v or "").strip().lstrip("'"))
        ok, _ = self.ler_esperando(f"{coluna_inicial}{linha}", lambda v: limpo(v) == ident)
        if not ok:
            return False
        self._destravar()
        self.caixa_nome.click()
        self.caixa_nome.fill(f"{self.aba}!{coluna_inicial}{linha}:{coluna_final}{linha}")
        self.caixa_nome.press("Enter")
        self.page.wait_for_timeout(800)
        if not self.foco_na_planilha():
            return False
        self.page.keyboard.press("Delete")
        self.page.wait_for_timeout(500)
        ok, _ = self.ler_esperando(f"{coluna_inicial}{linha}", lambda v: not limpo(v))
        return ok

    def _por_na_area_de_transferencia(self, texto: str):
        """
        Põe `texto` na área de transferência. Devolve (ok, texto_que_estava_antes, motivo).
        No Windows usa a área de transferência do sistema; fora dele, a do navegador.
        """
        try:
            import win32clipboard
            import win32con
        except ImportError:
            win32clipboard = None
        if win32clipboard is not None:
            for tentativa in range(10):                 # outro programa pode estar usando: tenta de novo
                try:
                    win32clipboard.OpenClipboard()
                except Exception as erro:
                    ultimo = erro
                    time.sleep(0.2)
                    continue
                try:
                    try:
                        anterior = win32clipboard.GetClipboardData(win32con.CF_UNICODETEXT)
                    except Exception:
                        anterior = None
                    win32clipboard.EmptyClipboard()
                    win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, texto)
                    return True, anterior, ""
                except Exception as erro:
                    return False, None, f"não consegui usar a área de transferência ({resumir_erro(erro)})"
                finally:
                    try:
                        win32clipboard.CloseClipboard()
                    except Exception:
                        pass
            return False, None, f"a área de transferência estava ocupada ({resumir_erro(ultimo)})"
        try:
            self.page.context.grant_permissions(["clipboard-read", "clipboard-write"])
            self.page.evaluate("t => navigator.clipboard.writeText(t)", texto)
            return True, None, ""
        except Exception as erro:
            return False, None, f"não consegui usar a área de transferência ({resumir_erro(erro)})"

    def _devolver_area_de_transferencia(self, anterior) -> None:
        """Devolve o que a pessoa tinha copiado antes (só texto)."""
        if anterior is None:
            return
        try:
            import win32clipboard
            import win32con
            win32clipboard.OpenClipboard()
            try:
                win32clipboard.EmptyClipboard()
                win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, anterior)
            finally:
                win32clipboard.CloseClipboard()
        except Exception:
            pass

    def colar_linhas(self, linha: int, linhas_valores: list, coluna_inicial: str = "B") -> str:
        """
        Cola várias linhas de uma vez a partir de `coluna_inicial``linha` (muito mais rápido que
        digitar). Antes confere que a primeira e a última linha estão vazias; depois confere
        ID, SGM, horários e última coluna da 1ª e da última linha. Se algo não bater, desfaz
        (Ctrl+Z) e devolve "erro" — aí o programa digita linha por linha, como antes.
        """
        from openpyxl.utils import column_index_from_string, get_column_letter
        self.motivo_erro = ""
        limpo = lambda v: re.sub(r"\.0$", "", (v or "").strip().lstrip("'"))
        ultima_linha = linha + len(linhas_valores) - 1
        for conferir in (ultima_linha, linha):          # termina parado na 1ª linha
            ok, valor = self.ler_esperando(f"{coluna_inicial}{conferir}", lambda v: not limpo(v))
            if not ok:
                self.motivo_erro = f"a linha {conferir} não está vazia" if valor is not None else \
                    f"não consegui ler a linha {conferir}"
                return "ocupada" if valor else "erro"
        if not self.foco_na_planilha():
            self.motivo_erro = "o cursor não voltou para a planilha"
            return "erro"

        def celula(texto, como_texto):
            texto = texto_para_celula(texto, limite=500).replace("\t", " ").replace("\n", " ")
            return (("'" if como_texto else "") + texto) if texto else ""
        tsv = "\r\n".join("\t".join(celula(t, c) for t, c in valores) for valores in linhas_valores)
        # O Excel Online só aceita colagem que vem do teclado de verdade (um "colar" criado pela
        # página é ignorado). Então: põe o bloco na área de transferência e aperta Ctrl+V.
        ok, anterior, motivo = self._por_na_area_de_transferencia(tsv)
        if not ok:
            self.motivo_erro = motivo
            return "erro"
        try:
            if not self.foco_na_planilha():
                self.motivo_erro = "o cursor não voltou para a planilha"
                return "erro"
            self.page.keyboard.press("Control+V")
            self.page.wait_for_timeout(1500)
        finally:
            self._devolver_area_de_transferencia(anterior)
        if self._dialogo_aberto():
            self._destravar()
        primeiro = texto_para_celula(linhas_valores[0][0][0], limite=500).strip()
        ok, lido = self.ler_esperando(f"{coluna_inicial}{linha}", lambda v: limpo(v) == primeiro, segundos=6.0)
        if not ok:
            if self._area_vazia(linha, coluna_inicial):
                # nada foi colado: NÃO usa Ctrl+Z (desfaria o bloco anterior, que já estava certo)
                self.motivo_erro = "o Excel não colou nada"
                return "erro"
            self.motivo_erro = f"depois de colar, {coluna_inicial}{linha} ficou {lido!r} (esperado {primeiro!r})"
            self._desfazer_colagem(linha, coluna_inicial)
            return "erro"
        inicio = column_index_from_string(coluna_inicial)
        # confere 1ª e última linha: ID (B), SGM (E), início (J), fim (K) e a última coluna preenchida
        for n_linha, valores in ((linha, linhas_valores[0]), (ultima_linha, linhas_valores[-1])):
            colunas = [0, 3, 8, 9, len(valores) - 1]
            for i in colunas:
                if i >= len(valores):
                    continue
                esperado = texto_para_celula(valores[i][0], limite=500).replace("\t", " ").replace("\n", " ").strip()
                if not esperado:
                    continue
                ok, lido = self.ler_esperando(f"{get_column_letter(inicio + i)}{n_linha}",
                                              lambda v: limpo(v) == esperado)
                if not ok:
                    self.motivo_erro = (f"depois de colar, {get_column_letter(inicio + i)}{n_linha} ficou "
                                        f"{lido!r} (esperado {esperado!r})")
                    self._desfazer_colagem(linha, coluna_inicial)
                    return "erro"
        return "ok"

    def _area_vazia(self, linha: int, coluna_inicial: str) -> bool:
        """
        A célula da colagem, a da direita e a de baixo estão vazias? (se a colagem saiu
        deslocada, alguma delas tem conteúdo). None (não deu para ler) conta como "não vazia".
        """
        from openpyxl.utils import column_index_from_string, get_column_letter
        direita = get_column_letter(column_index_from_string(coluna_inicial) + 1)
        for celula in (f"{coluna_inicial}{linha}", f"{direita}{linha}", f"{coluna_inicial}{linha + 1}"):
            ok, _ = self.ler_esperando(celula, lambda v: not (v or "").strip(), segundos=1.5)
            if not ok:
                return False
        return True

    def _desfazer_colagem(self, linha: int, coluna_inicial: str) -> None:
        """Ctrl+Z da colagem e confere que a área voltou a ficar vazia."""
        try:
            self.ir_para(f"{coluna_inicial}{linha}")
            self.page.keyboard.press("Control+Z")
            self.page.wait_for_timeout(1500)
            ok = self._area_vazia(linha, coluna_inicial)
            if not ok:
                self.motivo_erro += " — e não consegui desfazer: confira essas linhas na planilha"
                self.colagem_ficou = True
        except Exception:
            self.colagem_ficou = True

    def _barra_mostra(self, alvo: str, segundos: float = 1.5) -> bool:
        """Durante a digitação, a barra de fórmulas mostra o que está na célula: confere o texto."""
        limite = time.time() + segundos
        while time.time() < limite:
            atual = self.texto_atual()
            if atual is not None and atual.strip() == alvo.strip():
                return True
            self.page.wait_for_timeout(60)
        return False

    def conferir_linha_escrita(self, linha: int, valores: list, coluna_inicial: str = "B") -> str:
        """
        Depois de um "erro" ao copiar: o que ficou na linha?
        "vazia" (nada foi escrito: dá para tentar de novo), "completa" (foi escrita inteira —
        só a conferência rápida falhou), "parcial" (escreveu só uma parte) ou "outra" (tem outra coisa).
        """
        from openpyxl.utils import column_index_from_string, get_column_letter
        limpo = lambda v: re.sub(r"\.0$", "", (v or "").strip().lstrip("'"))
        # a barra de fórmulas do Excel Online demora a mostrar o conteúdo: espera o valor esperado
        ok, primeira = self.ler_esperando(f"{coluna_inicial}{linha}", lambda v: limpo(v) == valores[0][0])
        if not ok:
            if primeira is None:
                return "outra"
            return "vazia" if not limpo(primeira) else "outra"
        inicio = column_index_from_string(coluna_inicial)
        ultima = max(i for i, (t, _) in enumerate(valores) if texto_para_celula(t, limite=500))
        for i in (3, ultima):                       # SGM (coluna E) e a última coluna preenchida
            if i >= len(valores) or not texto_para_celula(valores[i][0], limite=500):
                continue
            esperado = texto_para_celula(valores[i][0], limite=500).strip()
            ok, _ = self.ler_esperando(f"{get_column_letter(inicio + i)}{linha}", lambda v: limpo(v) == esperado)
            if not ok:
                return "parcial"
        return "completa"

    def corrigir_datas(self, linha: int, ident: str, trocar: list) -> bool:
        """
        Confere o ID (coluna B) e reescreve só as datas indicadas [(coluna, texto)], andando
        com Tab a partir da coluna B — uma única ida pela Caixa de Nome por linha.
        """
        from openpyxl.utils import column_index_from_string
        ok, _ = self.ler_esperando(f"B{linha}", lambda v: re.sub(r"\.0$", "", v.strip()) == ident)
        if not ok:
            return False
        atual = column_index_from_string("B")
        for coluna, texto in sorted(trocar, key=lambda c: column_index_from_string(c[0])):
            alvo = column_index_from_string(coluna)
            for _ in range(alvo - atual):
                self.page.keyboard.press("Tab")          # Tab sem digitar não altera a célula
            self.page.keyboard.type(texto_para_celula(texto))
            atual = alvo
        self.page.keyboard.press("Enter")
        if self._dialogo_aberto():
            self._destravar()
            return False
        return True

    def escrever_celula(self, celula: str, texto: str, como_texto: bool = True) -> bool:
        if not self.ir_para(celula):
            return False
        texto = texto_para_celula(texto)
        self.page.keyboard.type(("'" if como_texto else "") + texto, delay=3)
        self.page.keyboard.press("Delete")
        self.page.keyboard.press("Enter")
        self.page.wait_for_timeout(400)
        if self._destravar():
            return False
        lido = self.ler_ou_none(celula)
        if lido is None:
            return False
        lido = lido.lstrip("'")
        if como_texto:
            return lido.startswith(texto[:10])
        # data: o Excel pode mostrar diferente do que foi digitado (11/7 -> 11/07); confere os números
        numeros = lambda s: [int(x) for x in re.findall(r"\d+", s)[:3]]
        return sorted(numeros(lido)) == sorted(numeros(texto))

    def anotar_rapido(self, linha: int, coluna_id: int, id_esperado: str, texto: str) -> str:
        """
        Uma ida por linha: confere o ID na coluna B e anda com Tab até a coluna Status.
        Devolve "ok", "linha_mudou" (o ID não está mais nessa linha) ou "erro".
        A conferência do que ficou escrito é feita no fim, baixando a planilha.
        """
        from openpyxl.utils import get_column_letter, column_index_from_string
        col_id = get_column_letter(coluna_id + 1)
        ok, _ = self.ler_esperando(f"{col_id}{linha}", lambda v: re.sub(r"\.0$", "", v.strip()) == id_esperado)
        if not ok:
            return "linha_mudou"
        destino = f"{self.coluna}{linha}"
        for _ in range(column_index_from_string(self.coluna) - column_index_from_string(col_id)):
            self.page.keyboard.press("Tab")                 # Tab sem digitar não altera a célula
        # coluna escondida no meio muda a conta dos Tabs: na dúvida, vai direto pela Caixa de Nome
        if self._caixa_nome_bruto() != destino.upper() and not self.ir_para(destino):
            return "erro"
        if not self.foco_na_planilha():
            return "erro"
        texto = texto_para_celula(texto)
        self.page.keyboard.type("'" + texto)
        self.page.keyboard.press("Delete")                  # descarta o "autocompletar" do Excel
        self.page.keyboard.press("Enter")
        erro_excel = self._dialogo_aberto()
        if erro_excel:
            self._destravar()
            return "erro"
        return "ok"

    def conferir_acesso(self, item: dict) -> None:
        """Teste só de leitura: navega até a linha e confere o ID (nada é escrito)."""
        if not self.confere_linha(item["linha"], item["coluna_id"], item["id"]):
            raise RuntimeError(f"Abri a planilha online, mas a linha {item['linha']} não mostrou a resposta "
                               f"ID {item['id']} — não vou escrever nada para não errar de linha.")


def obter_alvo_servicenow(page):
    frame = page.frame(name="gsft_main")
    return frame if frame else page


def montar_url_busca_por_sgm(sgm: str) -> str:
    """Lista de tarefas filtrada pelo SGM, pelo mesmo caminho de SERVICENOW_TASK_LIST_URL."""
    from urllib.parse import quote, urlsplit
    filtro = f"parent.numberSTARTSWITH{sgm}"
    if "nav_to.do" in SERVICENOW_TASK_LIST_URL:
        partes = urlsplit(SERVICENOW_TASK_LIST_URL)
        interna = f"/wm_task_list.do?sysparm_query={filtro}&sysparm_first_row=1&sysparm_view="
        return f"{partes.scheme}://{partes.netloc}/nav_to.do?uri={quote(interna, safe='')}"
    base = SERVICENOW_TASK_LIST_URL.split("?")[0]
    return f"{base}?sysparm_query={filtro}"


def esperar_alvo(page, seletor: str, timeout: int = 30_000, estado: str = "visible"):
    """
    Espera o `seletor` aparecer na página OU no quadro interno do ServiceNow (gsft_main,
    usado pelo caminho nav_to) e devolve onde ele está. Antes olhava uma vez só: o quadro
    ainda não existia logo depois de abrir a página.
    """
    limite = time.time() + timeout / 1000
    while time.time() < limite:
        if sessao_expirou(page):
            raise SessaoExpirada()
        for alvo in (page.frame(name="gsft_main"), page):
            if alvo is None:
                continue
            try:
                alvo.locator(seletor).first.wait_for(state=estado, timeout=700)
                return alvo
            except Exception:
                continue
    raise RuntimeError(f"O ServiceNow não carregou a tela a tempo (esperando: {seletor})")


def escolher_conta_empresa(page) -> bool:
    """Tela "Escolha uma conta" da Microsoft: clica na conta do DOMINIO_CONTA (não digita senha)."""
    if not DOMINIO_CONTA:
        return False
    try:
        if not page.get_by_text(re.compile(r"Escolha uma conta|Escolher uma conta|Pick an account", re.I)).count():
            return False
        conta = page.get_by_text(re.compile("@" + re.escape(DOMINIO_CONTA), re.I)).first
        if conta.count() and conta.is_visible():
            conta.click(timeout=5_000)
            print("  (a Microsoft pediu para escolher a conta: escolhi a da empresa)")
            return True
    except Exception:
        pass
    return False


def entrar_no_servicenow(page, notificar=None, segundos: int = 120) -> bool:
    """
    Abre o ServiceNow e espera ele carregar de verdade. O login da empresa passa pela
    Microsoft e volta sozinho — antes, olhar a página nesse meio-tempo dava "sessão expirou".
    Devolve False só se, no fim do prazo, ainda estiver numa tela de login.
    """
    page.goto(SERVICENOW_URL, wait_until="domcontentloaded")
    limite, avisou = time.time() + segundos, False
    while time.time() < limite:
        url = page.url.lower()
        if "service-now.com" in url and not sessao_expirou(page):
            try:
                page.locator("sn-polaris-layout, iframe#gsft_main, #gsft_main, table.data_list_table"
                             ).first.wait_for(state="attached", timeout=3_000)
                return True
            except Exception:
                continue
        if escolher_conta_empresa(page):
            continue
        if not avisou and time.time() > limite - segundos + 15:
            avisou = True
            if notificar:
                notificar("aviso", texto="O ServiceNow está pedindo login. Se aparecer a tela da Microsoft no "
                                         "navegador da automação, entre com a conta da empresa — o programa espera.")
        page.wait_for_timeout(1_000)
    return False


def sessao_expirou(page) -> bool:
    url = page.url.lower()
    return "login" in url or "microsoftonline" in url or "saml" in url


def consultar_estados_servicenow(page, sgms: list) -> dict:
    """
    Pergunta ao ServiceNow, em poucas consultas, o estado das tarefas MAN de
    todos os SGMs — só leitura, com o mesmo login do navegador. Devolve
    {sgm: {"ativos": n, "encerrados": n, "estados": [...]}}, ou {} se a consulta
    não for permitida (aí o programa segue pelo caminho normal, abrindo cada um).
    """
    estados = {}
    sgms = sorted({s for s in sgms if s.startswith("SGM")})
    for i in range(0, len(sgms), 40):
        lote = sgms[i:i + 40]
        query = "parent.numberIN" + ",".join(lote)
        resposta = page.evaluate(
            """async (query) => {
                const token = window.g_ck || (window.NOW && window.NOW.g_ck) || '';
                const url = '/api/now/table/wm_task?sysparm_display_value=true&sysparm_limit=1000'
                          + '&sysparm_fields=number,active,state,parent.number&sysparm_query=' + encodeURIComponent(query);
                try {
                    const r = await fetch(url, {headers: {'Accept': 'application/json', 'X-UserToken': token},
                                                credentials: 'same-origin'});
                    if (!r.ok) return {erro: 'HTTP ' + r.status};
                    return await r.json();
                } catch (e) { return {erro: String(e)}; }
            }""", query)
        if not isinstance(resposta, dict) or "result" not in resposta:
            print(f"  (consulta rápida indisponível: {resposta.get('erro') if isinstance(resposta, dict) else resposta}"
                  " — seguindo pelo caminho normal)")
            return {}
        for sgm in lote:
            estados.setdefault(sgm, {"ativos": 0, "encerrados": 0, "estados": [], "abertas": []})
        for tarefa in resposta["result"]:
            pai = tarefa.get("parent.number") or ""
            pai = pai.get("display_value", "") if isinstance(pai, dict) else str(pai)
            if pai not in estados:
                continue
            ativo = tarefa.get("active")
            ativo = ativo.get("value", ativo) if isinstance(ativo, dict) else ativo
            estado = tarefa.get("state")
            estado = estado.get("display_value", "") if isinstance(estado, dict) else str(estado or "")
            numero = tarefa.get("number") or ""
            numero = numero.get("display_value", "") if isinstance(numero, dict) else str(numero)
            # decide pelo ESTADO escrito (o campo "ativo" já veio errado: "Atribuído" como inativo)
            if estado_e_encerrado(estado):
                estados[pai]["encerrados"] += 1
            else:
                estados[pai]["ativos"] += 1
                if numero:
                    estados[pai]["abertas"].append(numero)
            estados[pai]["estados"].append(estado)
    return estados


def listar_mans_do_sgm(page, sgm: str) -> list:
    """Números das tarefas MAN que aparecem na lista do SGM (na ordem da tela)."""
    if sessao_expirou(page):
        raise SessaoExpirada()
    page.goto(montar_url_busca_por_sgm(sgm), wait_until="domcontentloaded")
    if sessao_expirou(page):
        raise SessaoExpirada()
    alvo = esperar_alvo(page, SELETOR_LISTA_CARREGADA)
    numeros = []
    links = alvo.get_by_text(re.compile(r"^MAN\d+$"))
    for i in range(links.count()):
        try:
            n = links.nth(i).inner_text(timeout=2_000).strip()
        except Exception:
            continue
        if n not in numeros:
            numeros.append(n)
    return numeros


def buscar_chamado_e_clicar_man(page, sgm: str, man: str = None):
    if sessao_expirou(page):
        raise SessaoExpirada()

    page.goto(montar_url_busca_por_sgm(sgm), wait_until="domcontentloaded")
    if sessao_expirou(page):
        raise SessaoExpirada()
    alvo = esperar_alvo(page, SELETOR_LISTA_CARREGADA)

    link_man = alvo.get_by_text(re.compile(rf"^{re.escape(man)}$") if man else re.compile(r"^MAN\d+"))
    if link_man.count() == 0:
        raise RuntimeError(f"SGM {sgm} não encontrado no ServiceNow" if not man
                           else f"A tarefa {man} do SGM {sgm} não apareceu na lista do ServiceNow")

    link_man.first.click(timeout=5000)
    # "attached": num chamado já encerrado o campo existe mas fica OCULTO (somente
    # leitura). Esperar "visible" ali estourava 30s e virava falha sem motivo claro.
    alvo = esperar_alvo(page, SELETOR_FORM_MAN, estado="attached")
    print(f"  entrou no registro MAN")

    # recarrega o registro: pelo caminho nav_to ele está no quadro interno — recarregar a
    # página inteira voltaria para a lista
    if alvo is not page:
        alvo.goto(alvo.url, wait_until="domcontentloaded")
    else:
        page.reload(wait_until="domcontentloaded")
    alvo = esperar_alvo(page, SELETOR_FORM_MAN, estado="attached")
    fechar_popup_chamados_pausados(page)
    return alvo


def fechar_popup_chamados_pausados(page) -> bool:
    """Fecha o popup "chamados em andamento" na página e em todos os iframes."""
    fechou = False
    for frame in page.frames:
        try:
            botao_ok = frame.locator("#ok_button")
            if botao_ok.count() > 0 and botao_ok.first.is_visible():
                botao_ok.first.click(timeout=2000)
                print("  (popup 'chamados em andamento' fechado automaticamente)")
                fechou = True
        except Exception:
            pass
    return fechou


def ler_mensagens_erro_servicenow(alvo) -> str:
    try:
        textos = alvo.locator(
            ".outputmsg_error, .outputmsg_warning, .fieldmsg.notification-error, "
            "div.notification-error, .alert-danger"
        ).all_inner_texts()
        return " | ".join(t.strip() for t in textos if t.strip())
    except Exception:
        return ""


def clicar_se_existir(alvo, localizador, descricao: str, page=None) -> bool:
    if localizador.count() == 0:
        print(f"  (pulando \"{descricao}\": não está na tela — provavelmente já foi feito)")
        return False
    if page is not None:
        fechar_popup_chamados_pausados(page)
    try:
        localizador.first.click(timeout=5000)
    except Exception as erro:
        print(f"  ⚠️  Clique normal em \"{descricao}\" falhou ({resumir_erro(erro)}); tentando clique forçado...")
        if page is not None:
            fechar_popup_chamados_pausados(page)
        localizador.first.click(timeout=5000, force=True)
    if page is not None:
        for _ in range(8):                      # ~2 s: o aviso costuma aparecer logo depois do clique
            if fechar_popup_chamados_pausados(page):
                break
            alvo.wait_for_timeout(250)
    else:
        alvo.wait_for_timeout(500)
    aguardar_pagina(alvo, SELETOR_FORM_MAN)
    if page is not None:
        fechar_popup_chamados_pausados(page)
    return True


def clicar_esperando(alvo, localizador, descricao: str, segundos: int = 8, page=None) -> bool:
    try:
        localizador.first.wait_for(state="visible", timeout=segundos * 1000)
    except Exception:
        print(f"  (pulando \"{descricao}\": não apareceu após {segundos}s — provavelmente não se aplica)")
        return False
    if page is not None:
        fechar_popup_chamados_pausados(page)
    try:
        localizador.first.click(timeout=5000)
    except Exception as erro:
        # mesmo plano B do clicar_se_existir: popup por cima do botão
        print(f"  ⚠️  Clique em \"{descricao}\" falhou ({resumir_erro(erro)}); tentando clique forçado...")
        if page is not None:
            fechar_popup_chamados_pausados(page)
        localizador.first.click(timeout=5000, force=True)
    if page is not None:
        for _ in range(8):                      # ~2 s: o aviso costuma aparecer logo depois do clique
            if fechar_popup_chamados_pausados(page):
                break
            alvo.wait_for_timeout(250)
    else:
        alvo.wait_for_timeout(500)
    aguardar_pagina(alvo, SELETOR_FORM_MAN)
    if page is not None:
        fechar_popup_chamados_pausados(page)
    return True


def preencher_campo_oculto_servicenow(alvo, seletor: str, valor: str) -> None:
    """Preenche um <input type="hidden"> do ServiceNow via JS e dispara o 'change'."""
    alvo.locator(seletor).evaluate(
        """(el, valor) => {
            el.value = valor;
            el.dispatchEvent(new Event('change', { bubbles: true }));
        }""",
        valor,
    )
    alvo.wait_for_timeout(300)


def validar_tecnico_assignado(alvo, tecnico_planilha: str) -> None:
    if not tecnico_planilha:
        return
    valor_servicenow = alvo.input_value(SELETOR_FORM_MAN).strip()
    if not valor_servicenow:
        raise RuntimeError(f"Chamado sem técnico no campo 'Atribuído a' do ServiceNow "
                           f"(planilha diz '{tecnico_planilha}')")
    if not nomes_conferem(tecnico_planilha, valor_servicenow):
        raise RuntimeError(f"Técnico não confere: planilha diz '{tecnico_planilha}', "
                           f"ServiceNow diz '{valor_servicenow}'")


def aguardar_transicao_de_estado(alvo, localizador_botao_clicado, descricao: str,
                                 segundos: int = 10, page=None, obrigatorio: bool = False) -> bool:
    """
    Depois de clicar num botão que muda o ESTADO do chamado, espera o próprio
    botão sumir (= ServiceNow confirmou). Se não sumir, fecha popups, lê as
    mensagens de erro e tenta de novo UMA vez.
    """
    # espera o botão sumir, fechando na hora o aviso "chamados em andamento" se ele aparecer
    # (antes: só olhava o aviso depois de esperar os 10 s inteiros)
    popup_fechado = False
    limite = time.time() + segundos
    while time.time() < limite:
        try:
            if localizador_botao_clicado.count() == 0 or not localizador_botao_clicado.first.is_visible():
                return True
        except Exception:
            pass
        if page is not None and fechar_popup_chamados_pausados(page):
            popup_fechado = True
        alvo.wait_for_timeout(300)

    popup_fechado = (fechar_popup_chamados_pausados(page) if page is not None else False) or popup_fechado
    msg = ler_mensagens_erro_servicenow(alvo)
    print(f"  ⚠️  \"{descricao}\" não surtiu efeito em {segundos}s"
          + (" (havia um popup aberto, já fechado)" if popup_fechado else "")
          + (f". Mensagem do ServiceNow: {msg}" if msg else "")
          + ". Tentando clicar de novo...")
    try:
        if localizador_botao_clicado.count() > 0 and localizador_botao_clicado.first.is_visible():
            localizador_botao_clicado.first.click(timeout=5000)
            alvo.wait_for_timeout(500)
            if page is not None:
                fechar_popup_chamados_pausados(page)
        localizador_botao_clicado.first.wait_for(state="hidden", timeout=segundos * 1000)
        print(f"  ✅ \"{descricao}\" confirmado na 2ª tentativa.")
        return True
    except Exception:
        pass

    msg = ler_mensagens_erro_servicenow(alvo)
    texto = (f"\"{descricao}\" não mudou o estado do chamado após 2 tentativas"
             + (f" — ServiceNow diz: {msg}" if msg else ""))
    if obrigatorio:
        raise RuntimeError(texto)
    print(f"  ⚠️  {texto}. Seguindo mesmo assim.")
    return False


def preencher_etapas_man(page, alvo, item: dict) -> None:
    """
    Aceitar -> Start Work -> Retomar Trabalho -> Não aplicar material ->
    aba "Real" (Início/Término real) -> Informações de Fechamento -> Encerrado Concluído.
    Etapas iniciais são opcionais (pula as que já foram feitas).
    """
    # 🔧 AJUSTE AQUI — Aceitar / Start Work / Retomar Trabalho / Não aplicar material
    loc_aceitar = alvo.get_by_text("Aceitar", exact=True).or_(alvo.locator("button#accept, button#accept_task"))
    loc_start_work = alvo.locator("//*[@id='start_work']")
    loc_retomar = alvo.locator("//*[@id='resume_work']")
    loc_nao_aplicar = alvo.get_by_text(re.compile(r"^Não Aplicar Material$", re.IGNORECASE))

    def alguma_etapa() -> bool:
        try:
            return any(loc.count() > 0 for loc in (loc_aceitar, loc_start_work, loc_retomar, loc_nao_aplicar))
        except Exception:
            return False

    # os botões do topo do chamado aparecem DEPOIS do formulário (às vezes alguns segundos,
    # com o ServiceNow lento): espera até 15 s antes de concluir que não há nenhuma etapa
    limite = time.time() + 15
    while not alguma_etapa() and time.time() < limite:
        if page is not None:
            fechar_popup_chamados_pausados(page)
        alvo.wait_for_timeout(500)
    sem_etapas = not alguma_etapa()
    if sem_etapas:
        somente_leitura = not alvo.locator(SELETOR_FORM_MAN).first.is_visible()
        if somente_leitura and alvo.locator("#close_complete").count() == 0:
            raise ChamadoJaEncerrado()
        raise RuntimeError("Nenhuma das etapas iniciais (Aceitar / Start Work / Retomar "
                           "Trabalho / Não aplicar material) foi encontrada no chamado")

    validar_tecnico_assignado(alvo, item["tecnico"])

    if clicar_se_existir(alvo, loc_aceitar, "Aceitar", page=page):
        # o Aceitar recarrega a tela: espera o botão sumir (ServiceNow confirmou) e o Start Work /
        # Retomar aparecer — antes o programa olhava a tela velha, não via o Start Work e pulava
        aguardar_transicao_de_estado(alvo, loc_aceitar, "Aceitar", page=page)
        for _ in range(40):                    # até ~10 s
            if loc_start_work.count() or loc_retomar.count() or loc_nao_aplicar.count():
                break
            alvo.wait_for_timeout(250)
        fechar_popup_chamados_pausados(page)
        print("  Aceitar confirmado.")

    if clicar_se_existir(alvo, loc_start_work, "Start Work", page=page):
        aguardar_transicao_de_estado(alvo, loc_start_work, "Start Work", page=page, obrigatorio=True)

    if clicar_se_existir(alvo, loc_retomar, "Retomar Trabalho", page=page):
        aguardar_transicao_de_estado(alvo, loc_retomar, "Retomar Trabalho", page=page, obrigatorio=True)

    clicar_esperando(alvo, loc_nao_aplicar, "Não aplicar material", segundos=8, page=page)

    # --- Aba "Real" ---
    fechar_popup_chamados_pausados(page)
    alvo.locator("span.tab_caption_text:text-is('Real')").first.click()
    aguardar_pagina(alvo, SELETOR_CAMPO_INICIO_REAL, estado="attached")
    preencher_campo_oculto_servicenow(alvo, "input[id='wm_task.work_start']", item["inicio_real"])
    termino_real = termino_para_servicenow(item["inicio_real"], item["termino_real"])
    preencher_campo_oculto_servicenow(alvo, "input[id='wm_task.work_end']", termino_real)

    # --- Aba "Informações de Fechamento" ---
    fechar_popup_chamados_pausados(page)
    alvo.locator("span.tab_caption_text:text-is('Informações de Fechamento')").first.click()
    aguardar_pagina(alvo, SELETOR_CODIGO_FECHAMENTO)
    alvo.select_option("select[id='wm_task.u_fsm_close_code']", "Outros")
    alvo.fill("input[id='wm_task.u_validated_by']", item["validador"])
    alvo.fill("input[id='wm_task.u_validated_id_by']", item["matricula"])
    fechar_popup_chamados_pausados(page)

    loc_close_complete = alvo.locator("#close_complete")
    try:
        loc_close_complete.wait_for(state="visible", timeout=15000)
    except Exception:
        raise RuntimeError("O botão 'Encerrado Concluído' não apareceu depois de preencher os "
                           "campos — alguma etapa anterior não foi confirmada pelo ServiceNow "
                           "(veja o print do erro)")
    loc_close_complete.click()
    aguardar_transicao_de_estado(alvo, loc_close_complete, "Encerrado Concluído", segundos=15)
    aguardar_pagina(alvo)
    print(f"  Início real: {item['inicio_real']} | Término real: {termino_real}"
          + (f" (atendimento terminou {item['termino_real']})" if termino_real != item["termino_real"] else "")
          + " preenchidos e encerrado.")


# ============================================================================
# MENSAGENS DE ERRO EM LINGUAGEM SIMPLES
# ============================================================================
def texto_para_celula(texto: str, limite: int = 230) -> str:
    """
    Uma linha só, sem caracteres de controle. No Excel, Enter no meio do texto
    pula para a célula de baixo, e texto começando com = + - @ vira fórmula
    (é o "erro de sintaxe" que travava a escrita).
    """
    texto = re.sub(r"[\x00-\x1f\x7f]+", " ", str(texto or ""))
    texto = re.sub(r"\s{2,}", " ", texto).strip()
    return texto[:limite]


def resumir_erro(erro) -> str:
    """Primeira linha do erro, sem o 'Call log' gigante do Playwright."""
    return str(erro).strip().split("\n")[0][:220]


def motivo_amigavel(erro) -> str:
    if isinstance(erro, SessaoExpirada):
        return "A sessão do ServiceNow expirou — faça o login de novo"
    if re.search(r"ECONNRESET|ETIMEDOUT|ECONNREFUSED|socket hang up|ERR_CONNECTION|ERR_NETWORK|ERR_TIMED_OUT",
                 str(erro)):
        return "A conexão caiu por um instante (internet/VPN/proxy da empresa) — clique em rodar de novo"
    if isinstance(erro, FormsLoginNecessario):
        return ("O Forms pediu login — clique em \"Entrar\" e faça o login na janela do Forms "
                "(sua conta pessoal da Microsoft). Agora o Forms tem um navegador só dele.")
    if isinstance(erro, SessaoMicrosoftExpirada):
        return "O login da Microsoft (planilha online) expirou — clique em \"Entrar\" e faça o login de novo"
    texto = str(erro)
    if "assigned_to" in texto and "Timeout" in texto:
        return "O chamado demorou demais para abrir no ServiceNow"
    m = re.search(r"get_by_text\(re\.compile\(r\"\^?(.+?)\$?\"", texto)
    if "Locator.click: Timeout" in texto:
        alvo = m.group(1).replace("\\d+", "") if m else "um botão"
        return f"O ServiceNow não respondeu ao clique em '{alvo}'"
    if "Timeout" in texto:
        return "O ServiceNow demorou demais para responder"
    if "Target page, context or browser has been closed" in texto or "has been closed" in texto:
        return "O navegador foi fechado durante a execução"
    return resumir_erro(texto)


# ============================================================================
# PLANILHA: ESCREVER O STATUS DE VOLTA
# ============================================================================
class EscritorStatus:
    """Anota o status de cada linha na coluna 'Status' da planilha (cria se não existir)."""

    def __init__(self, caminho, notificar):
        import openpyxl
        self.caminho = Path(caminho)
        self.notificar = notificar
        self.avisou_aberta = False
        self.pendente = False
        self.wb = openpyxl.load_workbook(self.caminho)
        self.ws = self.wb.active
        _, linha_cab, _ = localizar_colunas(self.ws)
        self.linha_cab = linha_cab
        self.coluna = None
        for c in self.ws[linha_cab]:
            if sem_acento(c.value or "") == "status":
                self.coluna = c.column
        if self.coluna is None:
            self.coluna = self.ws.max_column + 1
            self.ws.cell(row=linha_cab, column=self.coluna, value="Status")
        self.salvar()

    def anotar(self, linha, texto):
        celula = self.ws.cell(row=linha, column=self.coluna, value=texto_para_celula(texto))
        celula.data_type = "s"                      # sempre texto, mesmo se começar com "="
        self.salvar()

    def salvar(self):
        try:
            self.wb.save(self.caminho)
            self.pendente = False
        except PermissionError:
            self.pendente = True
            if not self.avisou_aberta:
                self.avisou_aberta = True
                self.notificar("aviso", texto="A planilha está aberta no Excel — vou anotar o status "
                                              "quando ela for fechada (o relatório sai normalmente).")


def gerar_relatorio(resultados) -> Path:
    """Relatório colorido em Excel + lista só dos SGMs que falharam."""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill

    agora = datetime.now().strftime("%Y%m%d_%H%M%S")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Relatório"
    cab = ["Linha", "SGM", "Técnico", "Resultado", "Motivo"]
    ws.append(cab)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2F6FEB")
    cores = {"ok": "C6EFCE", "ja_encerrado": "E7EBF0", "erro": "FFC7CE", "invalido": "FFEB9C",
             "repetido": "F2F2F2"}
    nomes = {"repetido": "Repetido (não enviado)", "ok": "Encerrado", "ja_encerrado": "Já estava encerrado",
             "erro": "Falhou no ServiceNow", "invalido": "Corrigir na planilha"}
    for r in resultados:
        ws.append([r["linha"], r["sgm"], r["tecnico"], nomes[r["resultado"]], r["motivo"]])
        for c in ws[ws.max_row]:
            c.fill = PatternFill("solid", fgColor=cores[r["resultado"]])
            c.alignment = Alignment(vertical="top", wrap_text=(c.column == 5))
    for col, largura in zip("ABCDE", (8, 14, 26, 22, 80)):
        ws.column_dimensions[col].width = largura
    ws.freeze_panes = "A2"

    caminho = RESULTADOS_DIR / f"relatorio_{agora}.xlsx"
    wb.save(caminho)
    with open(RESULTADOS_DIR / f"sgms_com_falha_{agora}.txt", "w", encoding="utf-8") as f:
        for r in resultados:
            if r["resultado"] in ("erro", "invalido"):
                f.write(r["sgm"] + "\n")
    return caminho


# ============================================================================
# NAVEGADOR
# ============================================================================
def criar_pastas():
    for pasta in (DOWNLOAD_DIR, USER_DATA_DIR, ERROS_DIR, RESULTADOS_DIR):
        pasta.mkdir(parents=True, exist_ok=True)


def abrir_navegador(p, headless: bool = False, perfil=None):
    criar_pastas()
    perfil = perfil or USER_DATA_DIR
    try:
        context = p.chromium.launch_persistent_context(
            user_data_dir=str(perfil), channel="msedge", headless=headless,
            accept_downloads=True, no_viewport=True,
            # sem "economia" do Edge em segundo plano (janela atrás de outras ou tela bloqueada)
            args=["--start-maximized", "--disable-background-timer-throttling",
                  "--disable-backgrounding-occluded-windows", "--disable-renderer-backgrounding"])
        if Path(perfil) == Path(USER_DATA_DIR):
            # tira deste navegador o login da conta Microsoft PESSOAL (o Forms agora tem o dele)
            try:
                context.clear_cookies(domain=re.compile(r"(^|\.)live\.com$"))
            except Exception:
                pass
        return context
    except Exception as erro:
        if "user data directory is already in use" in str(erro).lower() or "lock" in str(erro).lower():
            raise RuntimeError("O navegador da automação já está aberto em outra janela — "
                               "feche-o e tente de novo.")
        raise


def baixar_planilha_para_conferir(url: str = None) -> Path:
    """Só baixa a planilha online (navegador invisível, mesmo login) — usado pela tela para conferir."""
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        context = abrir_navegador(p, headless=True)
        try:
            return baixar_planilha_online(context, url or PLANILHA_ONLINE_URL)
        finally:
            context.close()


def fazer_login(esperar_confirmacao=None) -> None:
    """Abre o ServiceNow (e o Excel Online, se configurado) para login manual."""
    from playwright.sync_api import sync_playwright
    esperar_confirmacao = esperar_confirmacao or (lambda: input(
        "\nDepois de logar, volte aqui e aperte Enter para salvar a sessão..."))
    with sync_playwright() as p:
        context = abrir_navegador(p)
        page = context.pages[0] if context.pages else context.new_page()
        page.goto(SERVICENOW_URL)
        if PLANILHA_ONLINE_URL:
            context.new_page().goto(url_planilha(PLANILHA_ONLINE_URL, "editar"))
        contexto_forms = None
        if FORMS_URL:
            try:
                contexto_forms = abrir_navegador(p, perfil=FORMS_USER_DATA_DIR)
                pagina_forms = contexto_forms.pages[0] if contexto_forms.pages else contexto_forms.new_page()
                pagina_forms.goto(FORMS_URL, timeout=60_000)
            except Exception:
                pass
        print(">>> Faça o login no ServiceNow e na Microsoft da empresa (planilha) numa janela, "
              "e no Forms (conta pessoal) na outra janela.")
        esperar_confirmacao()
        if contexto_forms:
            contexto_forms.close()
        context.close()
    print(f"Sessão salva em: {USER_DATA_DIR}")


# ============================================================================
# FORMS → PLANILHA (puxa respostas novas e libera espaço no Forms)
# ============================================================================
JS_FORMS_API = r"""() => {
  const s = window.OfficeFormServerInfo;
  const nomes = performance.getEntriesByType('resource').map(e => e.name);
  for (const n of nomes) {
    const m = n.match(/(\/formapi\/api\/[^/]+\/users\/[^/]+)\/(?:light\/)?forms\((?:'|%27)([^')%]+)(?:'|%27)\)/);
    if (m && s && s.antiForgeryToken) return [m[1], decodeURIComponent(m[2])];
  }
  return null;
}"""

JS_FORMS_LER = r"""async (base) => {
  const h = {Accept: 'application/json'};
  const rf = await fetch(base + "?$expand=questions", {credentials: 'include', headers: h});
  if (!rf.ok) return {erro: 'perguntas: HTTP ' + rf.status};
  const f = await rf.json();
  let todas = [], skip = 0;
  while (true) {
    const r = await fetch(base + `/responses?$top=500&$skip=${skip}`, {credentials: 'include', headers: h});
    if (!r.ok) return {erro: 'respostas: HTTP ' + r.status};
    const j = await r.json();
    todas = todas.concat(j.value || []);
    if (!j.value || j.value.length < 500) break;
    skip += 500;
  }
  return {perguntas: (f.questions || []).map(q => ({id: q.id, ordem: q.order, titulo: q.title})),
          respostas: todas.map(v => ({id: v.id, inicio: v.startDate, fim: v.submitDate, answers: v.answers}))};
}"""

# apaga só as respostas indicadas (as que já estão conferidas na planilha), uma a uma
JS_FORMS_APAGAR = r"""async ([base, ids]) => {
  const s = window.OfficeFormServerInfo || {};
  const q = new URLSearchParams(location.search);
  const token = q.get('token') || q.get('Token');
  const resultado = {};
  for (const id of ids) {
    const h = {'content-type': 'application/json', accept: 'application/json', 'odata-version': '4.0',
               'odata-maxverion': '4.0', __requestverificationtoken: s.antiForgeryToken || '',
               'x-usersessionid': s.serverSessionId || '', 'x-ms-form-request-ring': (s.ring || '').toLowerCase(),
               'x-ms-form-request-source': 'ms-formweb', 'x-correlationid': crypto.randomUUID()};
    if (token) h.shareinvitationkey = token;
    try {
      const r = await fetch(base + `/responses(${id})`, {method: 'DELETE', credentials: 'include', headers: h});
      resultado[id] = r.status;
      if (!r.ok && r.status !== 404) break;        // recusou: não insiste nas outras
    } catch (e) { resultado[id] = 'erro'; break; }
  }
  return resultado;
}"""


def _data_utc_para_local(texto: str) -> str:
    """'2026-11-09T11:34:54.4142379Z' -> '2026-11-09 08:34:54' (horário de Brasília)."""
    m = re.match(r"(\d{4}-\d{2}-\d{2})T(\d{2}:\d{2}:\d{2})", texto or "")
    if not m:
        return texto or ""
    utc = datetime.fromisoformat(f"{m.group(1)}T{m.group(2)}+00:00")
    return utc.astimezone(FUSO_BRASILIA).strftime("%Y-%m-%d %H:%M:%S")


def _url_respostas_forms(url: str) -> str:
    """Página "Exibir respostas" do Forms (a mesma URL do formulário com analysis=true)."""
    return url if "analysis=true" in url else url + ("&" if "?" in url else "?") + "analysis=true"


def baixar_excel_do_forms(pagina, url_forms: str, destino: Path) -> Path:
    """Exibir respostas -> "Baixar uma cópia em Excel". Salva a base do Forms em `destino`."""
    pagina.goto(_url_respostas_forms(url_forms), wait_until="domcontentloaded", timeout=120_000)
    botao = pagina.get_by_role("button", name=re.compile(r"^\s*(Baixar uma c[oó]pia em Excel|Download a copy)\s*$", re.I)).first
    botao.wait_for(timeout=60_000)
    with pagina.expect_download(timeout=120_000) as baixado:
        botao.click()
    baixado.value.save_as(destino)
    return destino


def ids_do_excel_do_forms(caminho) -> list:
    """IDs (coluna "ID") da base baixada do Forms."""
    import openpyxl
    wb = openpyxl.load_workbook(caminho, read_only=True)
    ws = wb.active
    linhas = ws.iter_rows(values_only=True)
    cab = [sem_acento(texto_limpo(c)) for c in next(linhas, [])]
    if "id" not in cab:
        wb.close()
        raise RuntimeError("a base baixada do Forms não tem a coluna ID")
    col = cab.index("id")
    ids = [texto_limpo(r[col]) for r in linhas if len(r) > col and r[col] not in (None, "")]
    wb.close()
    return [re.sub(r"\.0$", "", i) for i in ids]


def excluir_todas_no_forms(pagina, ainda_pode) -> bool:
    """
    Exibir respostas -> "..." -> "Excluir todas as respostas" -> confirma.
    `ainda_pode()` é chamado com a confirmação já aberta, logo antes de clicar: se chegou
    resposta nova que não está na planilha, cancela (Esc) e devolve False.
    """
    pagina.bring_to_front()
    pagina.locator("[aria-label^='Mais opções para Respostas'], [aria-label^='More options for Responses']").first.click(timeout=30_000)
    pagina.locator("[role='menuitem']").filter(
        has_text=re.compile(r"Excluir todas as respostas|Delete all responses", re.I)).first.click(timeout=15_000)
    dialogo = pagina.locator("[role='dialog'], [role='alertdialog']").filter(
        has_text=re.compile(r"respostas|responses", re.I)).last
    dialogo.wait_for(timeout=15_000)
    if not ainda_pode():
        pagina.keyboard.press("Escape")
        return False
    confirmar = dialogo.get_by_role("button", name=re.compile(r"^\s*(Excluir|Delete|Sim|Yes|OK)\b", re.I)).first
    confirmar.click(timeout=15_000)
    dialogo.wait_for(state="hidden", timeout=60_000)
    return True


def montar_linhas_do_forms(perguntas: list, respostas: list) -> list:
    """Respostas da API do Forms -> linhas no formato da aba (B..N), na ordem do ID."""
    import json as _json
    ordem = sorted(perguntas, key=lambda q: q["ordem"])
    titulos = [sem_acento(q["titulo"]) for q in ordem]
    if len(ordem) != len(FORMS_PERGUNTAS) or any(esperado not in titulo for esperado, titulo
                                                  in zip(FORMS_PERGUNTAS, titulos)):
        raise RuntimeError("As perguntas do Forms não são as esperadas (mudaram de ordem ou de nome?) — "
                           "nada foi copiado. Perguntas encontradas: " + " | ".join(q["titulo"] for q in ordem))
    linhas = []
    for r in sorted(respostas, key=lambda r: r["id"]):
        try:
            resp = {a.get("questionId"): a.get("answer1") for a in _json.loads(r.get("answers") or "[]")}
        except ValueError:
            resp = {}
        valores = [str(resp.get(q["id"]) or "").strip() for q in ordem]
        linhas.append({"id": str(r["id"]), "inicio": _data_utc_para_local(r.get("inicio")),
                       "fim": _data_utc_para_local(r.get("fim")), "valores": valores})
    return linhas


def _formato_forms(texto: str) -> str:
    """'2026-11-09 08:34:54' -> '11/9/2026 08:34:54' · '2026-11-07' -> '11/7/2026' (como no Excel do Forms)."""
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})(?: (\d{2}:\d{2}:\d{2}))?", texto or "")
    if not m:
        return texto or ""
    ano, mes, dia, hora = m.groups()
    return f"{int(mes)}/{int(dia)}/{ano}" + (f" {hora}" if hora else "")


def valores_para_digitar(linha: dict) -> list:
    """
    [(texto, como_texto)] de B a N. As datas vão como AAAA-MM-DD (sem apóstrofo): o
    Excel entende em qualquer idioma e grava a DATA CERTA (ver PRIMEIRO_ID_COPIADO_PELO_PROGRAMA).
    """
    v = linha["valores"]
    numero = lambda s: (s, not s.isdigit())                      # matrícula só com dígitos vai como número
    return [(linha["id"], False), (linha["inicio"], False), (linha["fim"], False),
            (v[0], True), (v[1], True), (v[2], True), numero(v[3]), (v[4], False),
            (v[5], True), (v[6], True), (v[7], True), numero(v[8]), (v[9], True)]


def carregar_backups_forms() -> dict:
    """{id: {"inicio", "fim", "data"}} de todos os backups do Forms guardados neste computador."""
    import openpyxl
    dados = {}
    for arq in sorted(RESULTADOS_DIR.glob("forms_backup_*.xlsx")):
        try:
            wb = openpyxl.load_workbook(arq, read_only=True)
            for linha in wb.active.iter_rows(min_row=2, values_only=True):
                if linha and linha[0] is not None and len(linha) >= 8:
                    dados[texto_limpo(linha[0])] = {"inicio": texto_limpo(linha[1]), "fim": texto_limpo(linha[2]),
                                                    "data": texto_limpo(linha[7])}
            wb.close()
        except Exception:
            continue
    return dados


def _data_do_backup(texto: str):
    try:
        return datetime.fromisoformat(texto)
    except (TypeError, ValueError):
        return None


def mesma_data_em_outro_formato(valor, correta) -> bool:
    """
    A célula tem a MESMA data do Forms, mas gravada errado (texto, ou dia e mês
    trocados)? Data diferente = alguém corrigiu à mão: não é mexida.
    """
    if correta is None or valor is None:
        return False
    alvo = correta.date()
    if isinstance(valor, (datetime, date)):
        d = valor.date() if isinstance(valor, datetime) else valor
        return d != alvo and alvo.day <= 12 and d == date(alvo.year, alvo.day, alvo.month)
    if isinstance(valor, str):
        texto = valor.strip()
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%m/%d/%Y %H:%M:%S", "%m/%d/%Y %H:%M", "%m/%d/%Y",
                    "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y"):
            try:
                return datetime.strptime(texto, fmt).date() == alvo
            except ValueError:
                continue
    return False


def linhas_com_data_a_corrigir(caminho, aba: str, backups: dict) -> list:
    """
    Linhas copiadas do Forms pelo programa com a data gravada errado (texto ou dia/mês
    trocados). Devolve [(linha, id, [(coluna, data_certa_AAAA-MM-DD)])].
    """
    import openpyxl
    if not backups:
        return []
    wb = openpyxl.load_workbook(caminho, read_only=True)
    ws = wb[aba] if aba in wb.sheetnames else wb.active
    achadas = []
    for n, linha in enumerate(ws.iter_rows(min_row=1, max_col=9, values_only=True), 1):
        ident = texto_limpo(linha[1]) if len(linha) > 1 else ""
        b = backups.get(ident)
        if not b:
            continue
        trocar = []
        for indice, coluna, campo in ((2, "C", "inicio"), (3, "D", "fim"), (8, "I", "data")):
            valor = linha[indice] if len(linha) > indice else None
            if b[campo] and mesma_data_em_outro_formato(valor, _data_do_backup(b[campo])):
                trocar.append((coluna, b[campo]))
        if trocar:
            achadas.append((n, ident, trocar))
    wb.close()
    return achadas


def salvar_backup_forms(linhas: list) -> Path:
    import openpyxl
    criar_pastas()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "respostas"
    ws.append(["ID", "Hora de início", "Hora de conclusão", "Número Chamado SGM", "Coordenador (a)", "Técnico",
               "Matrícula do técnico", "Data de atendimento do chamado", "Horário de inicio do atendimento",
               "Horário do fim do atendimento", "Nome do validador", "Matrícula do validador", "Observação"])
    for l in linhas:
        ws.append([l["id"], l["inicio"], l["fim"], *l["valores"]])
    caminho = RESULTADOS_DIR / f"forms_backup_{datetime.now():%Y-%m-%d_%H%M%S}.xlsx"
    wb.save(caminho)
    return caminho


def ler_ids_da_aba(caminho, aba: str) -> tuple:
    """({id: sgm_da_linha}, última linha usada) da aba — ID na coluna B, SGM na E."""
    import openpyxl
    wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
    ws = wb[aba] if aba in wb.sheetnames else wb.active
    ids, ultima = {}, 1
    for n, linha in enumerate(ws.iter_rows(min_row=1, max_col=14, values_only=True), 1):
        if any(v not in (None, "") for v in linha[1:14]):
            ultima = n
        bruto = texto_limpo(linha[1]) if len(linha) > 1 else ""
        if bruto.isdigit():
            ids[bruto] = texto_limpo(linha[4]) if len(linha) > 4 else ""
    wb.close()
    return ids, ultima


CAMPOS_AUDITORIA = ["ID", "Hora de início (envio)", "Hora de conclusão", "Número Chamado SGM", "Coordenador (a)",
                    "Técnico", "Matrícula do técnico", "Data de atendimento", "Horário de início",
                    "Horário do fim", "Nome do validador", "Matrícula do validador", "Observação"]


def _valor_auditoria(valor) -> str:
    """Valor de célula/backup num texto comparável (datas em AAAA-MM-DD [HH:MM:SS])."""
    import datetime as _dt
    if isinstance(valor, _dt.datetime):
        return valor.strftime("%Y-%m-%d %H:%M:%S") if (valor.hour or valor.minute or valor.second) \
            else valor.strftime("%Y-%m-%d")
    if isinstance(valor, _dt.date):
        return valor.strftime("%Y-%m-%d")
    return texto_limpo(valor).lstrip("'")


def auditar_backups(caminho, aba: str, ids_no_forms=()) -> dict:
    """
    Confere TODAS as respostas guardadas nos backups do Forms contra a planilha:
    - faltando: não estão na planilha e também não estão mais no Forms (sumiram);
    - aguardando: não estão na planilha, mas continuam no Forms (serão copiadas);
    - diferentes: estão na planilha com algum campo diferente do que veio do Forms
      (pode ser correção feita pela equipe — só avisa, não mexe);
    - repetidas: o mesmo ID em mais de uma linha.
    Só informa; não altera nada na planilha.
    """
    import openpyxl
    backup = {}
    for arq in sorted(RESULTADOS_DIR.glob("forms_backup_*.xlsx")):
        try:
            wb = openpyxl.load_workbook(arq, read_only=True)
            for r in wb.active.iter_rows(min_row=2, values_only=True):
                if r and r[0] is not None:
                    backup[texto_limpo(r[0])] = (arq.name, [_valor_auditoria(v) for v in r[:13]])
            wb.close()
        except Exception:
            continue
    res = {"total": len(backup), "iguais": 0, "faltando": [], "aguardando": [], "diferentes": [], "repetidas": []}
    if not backup:
        return res
    wb = openpyxl.load_workbook(caminho, read_only=True)
    ws = wb[aba] if aba in wb.sheetnames else wb.active
    na_planilha = {}
    for n, r in enumerate(ws.iter_rows(min_row=1, max_col=14, values_only=True), 1):
        ident = texto_limpo(r[1]) if len(r) > 1 else ""
        if ident in backup:
            na_planilha.setdefault(ident, []).append((n, [_valor_auditoria(v) for v in r[1:14]]))
    wb.close()
    # linhas depois da 1ª resposta copiada que NÃO estão em nenhum backup (ID digitado errado, linha torta)
    res["estranhas"] = []
    if na_planilha:
        primeira = min(n for v in na_planilha.values() for n, _ in v)
        wb = openpyxl.load_workbook(caminho, read_only=True)
        ws = wb[aba] if aba in wb.sheetnames else wb.active
        for n, r in enumerate(ws.iter_rows(min_row=primeira, max_col=14, values_only=True), primeira):
            ident = texto_limpo(r[1]) if len(r) > 1 else ""
            if any(v not in (None, "") for v in r[1:14]) and ident not in backup:
                res["estranhas"].append({"linha": n, "id": ident,
                                         "detalhe": " | ".join(_valor_auditoria(v) for v in r[1:6])})
        wb.close()
    no_forms = {texto_limpo(i) for i in ids_no_forms}
    for ident, (arq, esperado) in sorted(backup.items(), key=lambda x: (len(x[0]), x[0])):
        if ident not in na_planilha:
            (res["aguardando"] if ident in no_forms else res["faltando"]).append(
                {"id": ident, "sgm": esperado[3], "backup": arq})
            continue
        if len(na_planilha[ident]) > 1:
            res["repetidas"].append({"id": ident, "linhas": [n for n, _ in na_planilha[ident]]})
        n, atual = na_planilha[ident][0]
        dif = []
        for k in range(1, 13):
            a, b = esperado[k], atual[k] if k < len(atual) else ""
            if k == 3:
                igual = _mesmo_sgm(a, b)
            else:
                igual = a == b or (a.isdigit() and b.isdigit() and int(a) == int(b))
            if not igual:
                dif.append(f"{CAMPOS_AUDITORIA[k]}: Forms '{a}' / planilha '{b}'")
        if dif:
            res["diferentes"].append({"id": ident, "linha": n, "campos": dif})
        else:
            res["iguais"] += 1
    return res


def salvar_auditoria(res: dict) -> Path:
    import openpyxl
    criar_pastas()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "conferência"
    ws.append(["Situação", "ID", "Linha", "Detalhe"])
    for f in res["faltando"]:
        ws.append(["NÃO ESTÁ NA PLANILHA (nem no Forms)", f["id"], None, f"SGM {f['sgm']} — está no backup {f['backup']}"])
    for f in res["repetidas"]:
        ws.append(["ID REPETIDO", f["id"], ", ".join(map(str, f["linhas"])), ""])
    for f in res.get("estranhas", []):
        ws.append(["LINHA QUE NÃO VEIO DO FORMS (ID errado?)", f["id"], f["linha"], f["detalhe"]])
    for f in res["diferentes"]:
        ws.append(["DIFERENTE DO FORMS", f["id"], f["linha"], "; ".join(f["campos"])])
    for f in res["aguardando"]:
        ws.append(["ainda no Forms (será copiada)", f["id"], None, f"SGM {f['sgm']}"])
    for col, larg in zip("ABCD", (34, 10, 10, 120)):
        ws.column_dimensions[col].width = larg
    caminho = RESULTADOS_DIR / f"conferencia_forms_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    wb.save(caminho)
    return caminho


def _avisar_auditoria(final: dict, caminho, aba: str, ids_no_forms, aviso) -> None:
    try:
        res = auditar_backups(caminho, aba, ids_no_forms)
    except Exception as erro:
        print(f"  (não consegui conferir os backups: {resumir_erro(erro)})")
        return
    final["auditoria"] = {k: (v if isinstance(v, int) else len(v)) for k, v in res.items()}
    if not res["total"]:
        return
    problemas = len(res["faltando"]) + len(res["diferentes"]) + len(res["repetidas"]) + len(res.get("estranhas", []))
    if problemas:
        final["auditoria_arquivo"] = str(salvar_auditoria(res))
        partes = []
        if res["faltando"]:
            ids = ", ".join(f["id"] for f in res["faltando"][:10])
            partes.append(f"{len(res['faltando'])} resposta(s) do backup NÃO estão na planilha nem no Forms (IDs {ids})")
        if res["diferentes"]:
            partes.append(f"{len(res['diferentes'])} linha(s) diferentes do que veio do Forms")
        if res["repetidas"]:
            partes.append(f"{len(res['repetidas'])} ID(s) repetido(s) na planilha")
        if res.get("estranhas"):
            linhas_e = ", ".join(str(f["linha"]) for f in res["estranhas"][:10])
            partes.append(f"{len(res['estranhas'])} linha(s) com ID que não veio do Forms (linhas {linhas_e})")
        aviso("Conferência dos backups: " + "; ".join(partes) + f". Detalhes em {final['auditoria_arquivo']}")
    else:
        aviso(f"Conferência dos backups: as {res['iguais']} resposta(s) já copiadas estão na planilha, iguais ao Forms"
              + (f"; {len(res['aguardando'])} ainda no Forms para copiar." if res["aguardando"] else "."))


def _mesmo_sgm(a, b) -> bool:
    return (normalizar_sgm(a)[0] or sem_acento(a)) == (normalizar_sgm(b)[0] or sem_acento(b))


def puxar_do_forms(notificar=notificar_no_terminal, parar=None, url_forms: str = None,
                   url_online: str = None, aba: str = None, apagar: bool = True) -> dict:
    """
    1. Lê todas as respostas do Forms (só leitura) e guarda um backup em Excel.
    2. Copia para o fim da aba as que ainda não estão lá (pelo ID, coluna B).
    3. Baixa a planilha de novo e confere resposta por resposta (ID + SGM).
    4. Apaga do Forms SÓ as respostas conferidas na planilha (libera espaço).
    """
    from playwright.sync_api import sync_playwright
    criar_pastas()
    url_forms, url_online = url_forms or FORMS_URL, url_online or PLANILHA_ONLINE_URL
    aba = aba or ABA_PLANILHA_ONLINE
    final = {"no_forms": 0, "novas": 0, "ja_na_planilha": 0, "escritas": 0, "conferidas": 0,
             "apagadas": 0, "nao_escritas": [], "backup": None, "aviso_apagar": "",
             "datas_corrigidas": 0, "datas_nao_corrigidas": []}
    aviso = lambda texto: (print(f"  {texto}"), notificar("aviso", texto=texto))

    def parado() -> bool:
        """Pedido de parada: para no próximo ponto seguro (entre uma linha e outra). Nada é apagado do Forms."""
        if parar is not None and parar.is_set():
            if not final.get("parado"):
                final["parado"] = True
                aviso("Parado a pedido. O que já foi escrito fica na planilha; nada mais foi apagado do Forms.")
            return True
        return False

    with sync_playwright() as p:
        context = abrir_navegador(p)                                  # conta da empresa: planilha online
        contexto_forms = abrir_navegador(p, perfil=FORMS_USER_DATA_DIR)  # conta pessoal: Forms
        try:
            # 1) Forms
            page = contexto_forms.pages[0] if contexto_forms.pages else contexto_forms.new_page()
            page.goto(url_forms, wait_until="domcontentloaded", timeout=120_000)
            api, limite = None, time.time() + 90
            while time.time() < limite and not api:
                if re.search(r"login\.(live|microsoftonline)\.com", page.url):
                    raise FormsLoginNecessario()
                try:
                    api = page.evaluate(JS_FORMS_API)
                except Exception:
                    pass
                if not api:
                    time.sleep(1)
            if not api:
                raise RuntimeError("O Forms não abriu a tempo (ou o link mudou) — nada foi copiado.")
            base = f"{api[0]}/forms('{api[1]}')"
            dados = page.evaluate(JS_FORMS_LER, base)
            if dados.get("erro"):
                raise RuntimeError(f"O Forms não deixou ler as respostas ({dados['erro']}) — nada foi copiado.")
            linhas = montar_linhas_do_forms(dados["perguntas"], dados["respostas"])
            final["no_forms"] = len(linhas)
            pagina_respostas, base_confere = None, False
            if linhas:
                final["backup"] = str(salvar_backup_forms(linhas))
                aviso(f"Forms: {len(linhas)} resposta(s). Backup salvo em {final['backup']}")
                # a base oficial: Exibir respostas -> Baixar uma cópia em Excel
                notificar("forms_etapa", texto="Baixando a base do Forms em Excel...")
                try:
                    destino = RESULTADOS_DIR / f"forms_base_{datetime.now():%Y-%m-%d_%H%M%S}.xlsx"
                    baixar_excel_do_forms(page, page.url, destino)      # mesma aba: Exibir respostas
                    pagina_respostas = page
                    ids_excel = ids_do_excel_do_forms(destino)
                    base_confere = sorted(ids_excel, key=int) == sorted((l["id"] for l in linhas), key=int)
                    final["base_forms"] = str(destino)
                    aviso(f"Base do Forms baixada em Excel ({len(ids_excel)} resposta(s)): {destino}"
                          + ("" if base_confere else " — ATENÇÃO: não bate com a leitura; não uso 'Excluir todas'."))
                except Exception as erro:
                    aviso(f"Não consegui baixar a base em Excel pelo botão do Forms ({resumir_erro(erro)}). "
                          "Sigo com a leitura direta (mesmos dados) e, no fim, apago uma a uma.")
                    pagina_respostas, base_confere = None, False
                # volta para a página do formulário (e reabre se o navegador do Forms fechou)
                try:
                    if page.is_closed():
                        raise RuntimeError("fechada")
                    page.goto(url_forms, wait_until="domcontentloaded", timeout=120_000)
                except Exception:
                    try:
                        page = contexto_forms.new_page()
                    except Exception:
                        contexto_forms = abrir_navegador(p, perfil=FORMS_USER_DATA_DIR)
                        page = contexto_forms.new_page()
                    page.goto(url_forms, wait_until="domcontentloaded", timeout=120_000)
                    pagina_respostas = None
                for _ in range(60):
                    try:
                        if page.evaluate(JS_FORMS_API):
                            break
                    except Exception:
                        pass
                    time.sleep(1)
            else:
                aviso("Forms: nenhuma resposta nova.")

            # 2) o que já está na planilha?
            caminho = baixar_planilha_online(context, url_online)
            ids, ultima = ler_ids_da_aba(caminho, aba)
            # linhas copiadas antes com a data gravada errado: volta para a data certa
            reparar = linhas_com_data_a_corrigir(caminho, aba, carregar_backups_forms())
            novas = [l for l in linhas if l["id"] not in ids]
            final["novas"], final["ja_na_planilha"] = len(novas), len(linhas) - len(novas)
            escritor = None
            if reparar:
                aviso(f"Corrigindo a data de {len(reparar)} linha(s) copiada(s) antes do Forms...")
                escritor = EscritorStatusOnline(context, url_online, aba, "O", notificar)
                for n_rep, (linha_rep, ident, trocar) in enumerate(reparar, 1):
                    if parado():
                        return final
                    notificar("forms_etapa", texto=f"Corrigindo datas: linha {linha_rep} ({n_rep} de {len(reparar)})")
                    ok = escritor.corrigir_datas(linha_rep, ident, trocar)
                    if ok:
                        final["datas_corrigidas"] += 1
                    else:
                        final["datas_nao_corrigidas"].append(linha_rep)
                        aviso(f"Não consegui corrigir as datas da linha {linha_rep} — confira essa linha.")
            def conferir_reparos(caminho_novo):
                """As datas corrigidas ficaram certas? (confere na planilha baixada de novo)"""
                if not reparar:
                    return
                restantes = {n for n, _, _ in linhas_com_data_a_corrigir(caminho_novo, aba, carregar_backups_forms())}
                falhas = sorted({n for n, _, _ in reparar if n in restantes} | set(final["datas_nao_corrigidas"]))
                final["datas_nao_corrigidas"] = falhas
                final["datas_corrigidas"] = len(reparar) - len(falhas)
                if falhas:
                    aviso(f"As datas destas linhas não ficaram certas — confira: {', '.join(map(str, falhas[:15]))}")

            if parado():
                return final
            if not linhas:
                caminho_fim = caminho
                if reparar:
                    caminho_fim = baixar_planilha_online(context, url_online)
                    conferir_reparos(caminho_fim)
                _avisar_auditoria(final, caminho_fim, aba, [], aviso)
                return final
            if novas:
                escritor = escritor or EscritorStatusOnline(context, url_online, aba, "O", notificar)
                # o download pode estar atrasado (o Excel Online demora a salvar): confere na planilha
                # aberta se já há linhas depois da última que o download mostra — nunca copia duas vezes
                notificar("forms_etapa", texto="Conferindo o fim da planilha aberta...")
                ao_vivo = escritor.ids_ao_vivo(ultima + 1)
                if ao_vivo:
                    ja = {i for _, i in ao_vivo}
                    aviso(f"A planilha aberta já tem {len(ao_vivo)} linha(s) depois da linha {ultima} que o download "
                          "ainda não mostrava (o Excel Online não tinha salvado) — essas não são copiadas de novo.")
                    final.setdefault("ids_escritos", []).extend(i for i in ja if i in {l["id"] for l in linhas})
                    novas = [l for l in novas if l["id"] not in ja]
                    ultima = ao_vivo[-1][0]
                    final["novas"], final["ja_na_planilha"] = len(novas), len(linhas) - len(novas)
            if novas:
                aviso(f"Copiando {len(novas)} resposta(s) nova(s) para a planilha, a partir da linha {ultima + 1}...")
                linha = ultima + 1
                # 1º: cola em blocos (bem mais rápido); se o Excel não aceitar, digita linha por linha
                pendentes, ja_feitas = list(novas), 0
                while pendentes and COLAR_EM_BLOCO:
                    if parado():
                        return final
                    bloco = pendentes[:TAMANHO_BLOCO_COLAR]
                    notificar("forms_etapa", texto=f"Colando do Forms: {ja_feitas + len(bloco)} de {len(novas)} "
                                                   f"(linhas {linha} a {linha + len(bloco) - 1})")
                    resultado = escritor.colar_linhas(linha, [valores_para_digitar(l) for l in bloco])
                    if resultado != "ok":
                        print(f"  (colar em bloco não deu: {escritor.motivo_erro} — sigo digitando linha por linha)")
                        if getattr(escritor, "colagem_ficou", False):
                            aviso(f"ATENÇÃO: a colagem nas linhas {linha} a {linha + len(bloco) - 1} não saiu certa e "
                                  "não consegui desfazer — confira essas linhas. Parei a cópia.")
                            final["nao_escritas"].extend(l["id"] for l in pendentes)
                            pendentes = []
                        break
                    for l in bloco:
                        ja_feitas += 1
                        final["escritas"] += 1
                        final.setdefault("ids_escritos", []).append(l["id"])
                        notificar("forms_linha", n=ja_feitas, total=len(novas), linha=linha, id=l["id"])
                        linha += 1
                    pendentes = pendentes[len(bloco):]
                for n, l in enumerate(pendentes, ja_feitas + 1):
                    if parado():
                        return final
                    notificar("forms_etapa", texto=f"Copiando do Forms: {n} de {len(novas)} (linha {linha})")
                    valores = valores_para_digitar(l)
                    resultado = escritor.escrever_linha(linha, valores)
                    for tentativa in range(30):         # se alguém ocupou a linha, desce
                        if resultado == "ocupada":
                            linha += 1
                            resultado = escritor.escrever_linha(linha, valores)
                            continue
                        if resultado != "erro" or tentativa >= 3:
                            break
                        # falhou: confere o que ficou na linha antes de decidir
                        motivo = getattr(escritor, "motivo_erro", "")
                        estado = escritor.conferir_linha_escrita(linha, valores)
                        print(f"  (linha {linha}, ID {l['id']}: {motivo or 'falha ao escrever'} -> linha {estado})")
                        if estado == "completa":
                            resultado = "ok"
                        elif estado == "vazia":
                            time.sleep(1.5)
                            resultado = escritor.escrever_linha(linha, valores)
                        else:
                            break
                    if resultado == "ok":
                        final["escritas"] += 1
                        final.setdefault("ids_escritos", []).append(l["id"])
                        notificar("forms_linha", n=n, total=len(novas), linha=linha, id=l["id"])
                        linha += 1
                    else:
                        final["nao_escritas"].append(l["id"])
                        if resultado == "erro" and escritor.conferir_linha_escrita(linha, valores) == "parcial":
                            # ficou pela metade: apaga, senão na próxima vez parece "já copiada"
                            if escritor.limpar_linha_incompleta(linha, l["id"]):
                                aviso(f"A linha {linha} tinha ficado incompleta e foi apagada.")
                            else:
                                aviso(f"ATENÇÃO: a linha {linha} (ID {l['id']}) ficou incompleta — apague o conteúdo "
                                      "dela na planilha antes de rodar de novo.")
                        motivo = getattr(escritor, "motivo_erro", "")
                        aviso(f"Não consegui escrever a resposta ID {l['id']} na linha {linha}"
                              + (f" ({motivo})" if motivo else "")
                              + " — parei de copiar para não desalinhar a planilha. Ela e as seguintes "
                              "continuam no Forms; rode de novo para continuar.")
                        break

            # 3) confere tudo na planilha baixada de novo
            if parado():
                return final
            notificar("forms_etapa", texto="Conferindo na planilha o que foi copiado...")
            esperados = final.get("ids_escritos", [])
            if escritor is not None:
                escritor.fechar()          # fechar a planilha faz o Excel Online salvar o que foi digitado
                escritor = None
            # cada célula já foi conferida NA PLANILHA ABERTA na hora de escrever; o download só
            # confirma de novo. Não precisa esperar o SharePoint salvar: espera no máximo 1 minuto.
            caminho_novo, salvou = baixar_quando_salvar(
                context, url_online, lambda c: all(i in ler_ids_da_aba(c, aba)[0] for i in esperados),
                notificar, parado, espera_max=60)
            conferir_reparos(caminho_novo)
            ids, _ = ler_ids_da_aba(caminho_novo, aba)
            vistas_na_tela = set(esperados)          # escritas e conferidas célula por célula na planilha aberta
            conferidas = [l["id"] for l in linhas
                          if ((l["id"] in ids and _mesmo_sgm(ids[l["id"]], l["valores"][0])) or l["id"] in vistas_na_tela)
                          and l["id"] not in final["nao_escritas"]]   # linha que falhou nunca é apagada do Forms
            final["conferidas"] = len(conferidas)
            faltando = [l["id"] for l in linhas if l["id"] not in conferidas]
            aviso(f"Conferência: {len(conferidas)} de {len(linhas)} resposta(s) conferidas na planilha"
                  + (f" — ficam no Forms, sem apagar: {', '.join(faltando[:10])}{'...' if len(faltando) > 10 else ''}." if faltando else "."))
            _avisar_auditoria(final, caminho_novo, aba, faltando, aviso)

            # 4) libera espaço no Forms
            if apagar and conferidas and pagina_respostas is not None and base_confere and not parado():
                conferidas_set = set(conferidas)

                def so_conferidas() -> bool:
                    """Lido de novo na hora: no Forms só pode ter o que já está conferido na planilha."""
                    agora = {str(r["id"]) for r in (page.evaluate(JS_FORMS_LER, base).get("respostas") or [])}
                    return bool(agora) and agora <= conferidas_set

                try:
                    if so_conferidas():
                        notificar("forms_etapa", texto="Zerando o Forms (Excluir todas as respostas)...")
                        page.goto(_url_respostas_forms(url_forms), wait_until="domcontentloaded", timeout=120_000)
                        if excluir_todas_no_forms(page, so_conferidas):
                            restantes = page.evaluate(JS_FORMS_LER, base).get("respostas") or []
                            final["apagadas"] = len(conferidas) - len([r for r in restantes if str(r["id"]) in conferidas_set])
                            aviso(f"Forms zerado com 'Excluir todas as respostas' — todas estavam conferidas na planilha"
                                  f"; ficaram {len(restantes)} (respostas que chegaram depois).")
                            conferidas = []                     # nada mais a apagar
                        else:
                            aviso("Chegou resposta nova no Forms durante a cópia: não uso 'Excluir todas'; "
                                  "apago só as conferidas, uma a uma.")
                    else:
                        aviso("No Forms há respostas que ainda não estão conferidas na planilha: não uso "
                              "'Excluir todas'; apago só as conferidas, uma a uma.")
                except Exception as erro:
                    aviso(f"Não consegui usar 'Excluir todas as respostas' ({resumir_erro(erro)}); apago uma a uma.")
            if apagar and conferidas:
                resultado = {}
                for k in range(0, len(conferidas), 10):          # em lotes: dá para parar no meio
                    if parado():
                        return final
                    notificar("forms_etapa", texto=f"Liberando espaço no Forms: {k} de {len(conferidas)}")
                    parte = page.evaluate(JS_FORMS_APAGAR, [base, [int(i) for i in conferidas[k:k + 10]]])
                    resultado.update(parte)
                    if any(not (isinstance(st, int) and (200 <= st < 300 or st == 404)) for st in parte.values()):
                        break
                ok = [i for i, st in resultado.items() if isinstance(st, int) and 200 <= st < 300]
                final["apagadas"] = len(ok)
                if len(ok) < len(conferidas):
                    recusa = next((st for st in resultado.values() if not (isinstance(st, int) and 200 <= st < 300)), "?")
                    final["aviso_apagar"] = (f"O Forms não deixou apagar (resposta {recusa}). As respostas já estão "
                                             "na planilha; apague pelo Forms, em Respostas, só as já copiadas.")
                    aviso(final["aviso_apagar"])
                restantes = page.evaluate(JS_FORMS_LER, base).get("respostas") or []
                aviso(f"Forms: {len(ok)} resposta(s) apagada(s); ficaram {len(restantes)} no Forms.")
        finally:
            for c in (contexto_forms, context):
                try:
                    c.close()
                except Exception:
                    pass
    return final


# ============================================================================
# EXECUÇÃO
# ============================================================================
def executar(caminho_planilha=None, notificar=notificar_no_terminal, parar=None, online: bool = False,
             url_online: str = None, aba: str = None, linha_inicial: int = None, varredura: bool = False,
             somente_ids=None) -> dict:
    """
    Processa a planilha inteira. `parar` (threading.Event) interrompe ENTRE um
    chamado e outro — nunca deixa um chamado pela metade.
    Devolve o resumo com o caminho do relatório.
    """
    from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError
    criar_pastas()

    with sync_playwright() as p:
        context = abrir_navegador(p)
        page = context.pages[0] if context.pages else context.new_page()
        page.on("dialog", lambda dialog: dialog.accept())
        page.on("load", lambda *_: fechar_popup_chamados_pausados(page))

        escritor = None
        if online:
            url_online = url_online or PLANILHA_ONLINE_URL
            aba = aba or ABA_PLANILHA_ONLINE
            linha_inicial = linha_inicial or LINHA_INICIAL_PADRAO
            print("Baixando a planilha online...")
            local = baixar_planilha_online(context, url_online)
        else:
            if not caminho_planilha:
                print("Baixando a planilha do Excel Online...")
                caminho_planilha = baixar_planilha_excel_online(page)
            local = Path(caminho_planilha)

        itens = ler_itens_da_planilha(local, notificar, aba=aba if online else None,
                                      linha_inicial=linha_inicial if online else None)
        if somente_ids is not None and not varredura:
            # "Encerrar só os puxados nesta rodada": as outras linhas (ERRO/CORRIGIR antigas) ficam como estão
            itens = filtrar_rodada(itens, somente_ids)
            print(f"Só as {len(set(somente_ids))} resposta(s) puxadas do Forms nesta rodada.")
        resumo = resumo_da_planilha(itens, varredura=varredura)
        if varredura:
            print(f"VARREDURA: conferindo na tela todas as linhas a partir da {linha_inicial}.")
        prontos = resumo["prontos"]
        notificar("inicio", total=len(prontos), pulados=len(resumo["pulados"]),
                  invalidos=len(resumo["invalidos"]), repetidos=len(resumo["repetidos"]))

        # Status vão sendo guardados aqui e são escritos na planilha só no FIM
        a_anotar = []
        resultados = []
        for item in resumo["invalidos"]:
            motivo = "; ".join(item["problemas"])
            resultados.append({**item, "resultado": "invalido", "motivo": motivo})
            novo = STATUS_CORRIGIR.format(motivo=motivo)
            # ainda sem correção e com o mesmo motivo: não reescreve a célula à toa;
            # na varredura, quem já está resolvido (OK) não vira CORRIGIR
            if varredura and status_ja_resolvido(item.get("status_atual")):
                continue
            if texto_para_celula(item.get("status_atual", "")) != texto_para_celula(novo):
                a_anotar.append((item, novo))
        for item in resumo["repetidos"]:
            status_rep = STATUS_REPETIDO.format(linha=item["repetido_de"])
            resultados.append({**item, "resultado": "repetido", "motivo": status_rep})
            if texto_para_celula(item.get("status_atual", "")) != texto_para_celula(status_rep):
                a_anotar.append((item, status_rep))

        sessao_caiu = False
        interrompido = False
        nao_anotados = []
        try:
            if prontos:
                print("Acessando o ServiceNow...")
                # até 2 min: dá tempo de concluir SSO/MFA se a sessão tiver expirado
                sessao_caiu = not entrar_no_servicenow(page, notificar)

            # Fluxo normal, chamado por chamado: entra; se tiver o que fazer, faz; se não, vai pro próximo
            for n, item in enumerate(prontos, 1):
                if sessao_caiu:
                    break                                       # sem login não adianta seguir
                if parar is not None and parar.is_set():
                    interrompido = True
                    break
                sgm = item["sgm"]
                notificar("item_inicio", n=n, total=len(prontos), sgm=sgm, linha=item["linha"])
                for aviso in item["avisos"]:
                    print(f"  ⚠️  {aviso}")
                try:
                    candidatas = listar_mans_do_sgm(page, sgm)
                    if not candidatas:
                        raise RuntimeError(f"SGM {sgm} não encontrado no ServiceNow")
                    encerrou = False
                    for man in candidatas:          # SGM com mais de uma MAN: procura a que está aberta
                        alvo = buscar_chamado_e_clicar_man(page, sgm, man)
                        try:
                            preencher_etapas_man(page, alvo, item)
                        except ChamadoJaEncerrado:
                            print(f"  {man}: já estava encerrada")
                            continue
                        print(f"  {man}: encerrada")
                        encerrou = True
                        break
                    if not encerrou:
                        raise ChamadoJaEncerrado()
                    resultado, motivo, status = "ok", "", STATUS_CONCLUIDO
                    if item["ajustes"]:
                        motivo = "Ajustado: " + "; ".join(item["ajustes"])
                        status = f"{STATUS_CONCLUIDO} com ajuste: " + "; ".join(item["ajustes"])
                except ChamadoJaEncerrado:
                    resultado, motivo = "ja_encerrado", ""
                    status = STATUS_JA_ENCERRADO.format(estado=ESTADO_CONFERIDO_NA_TELA)
                except Exception as erro:
                    print(f"  Erro: {resumir_erro(erro) or motivo_amigavel(erro)}")
                    resultado, motivo = "erro", motivo_amigavel(erro)
                    status = STATUS_ERRO.format(motivo=motivo)
                    try:
                        caminho_print = ERROS_DIR / f"erro_{sgm}.png"
                        page.screenshot(path=str(caminho_print))
                        print(f"  Print do erro: {caminho_print}")
                    except Exception:
                        pass
                    if isinstance(erro, SessaoExpirada):
                        sessao_caiu = True
                        status = ""                             # não é problema do chamado: não anota
                if varredura and status and status_ja_resolvido(item.get("status_atual")):
                    if resultado == "ja_encerrado" and not sem_acento(item["status_atual"]).startswith(
                            ("ok - ja estava encerrado", "ja encerrado")):
                        status = ""        # já dizia "OK - encerrado"/"Concluído" e está mesmo encerrado: mantém
                    elif resultado == "erro":
                        status = ""        # erro na conferência não apaga um OK: fica só no relatório
                        motivo = f"{motivo} (na varredura; o Status anterior foi mantido)"
                resultados.append({**item, "resultado": resultado, "motivo": motivo})
                if status:
                    a_anotar.append((item, status))
                notificar("item_fim", n=n, total=len(prontos), sgm=sgm, resultado=resultado, motivo=motivo)
                time.sleep(1)
        finally:
            # mesmo se parou, se a sessão caiu ou deu erro no meio: anota o que já foi feito
            try:
                nao_anotados = anotar_tudo_no_fim(context, a_anotar, online, url_online, aba, local, notificar)
            except Exception as erro:
                print(f"  ⚠️  Não consegui anotar os Status: {resumir_erro(erro)}")
                nao_anotados = [item["linha"] for item, _ in a_anotar]
            try:
                context.close()
            except Exception:
                pass

    caminho_relatorio = gerar_relatorio(resultados) if resultados else None
    contagem = {k: sum(1 for r in resultados if r["resultado"] == k)
                for k in ("ok", "ja_encerrado", "erro", "invalido", "repetido")}
    final = {"contagem": contagem, "relatorio": caminho_relatorio,
             "pulados": len(resumo["pulados"]), "interrompido": interrompido,
             "sessao_expirada": sessao_caiu, "faltaram": len(prontos) - sum(
                 1 for r in resultados if r["resultado"] != "invalido"),
             "status_pendente": False,
             "nao_anotados": nao_anotados}

    if sessao_caiu:
        notificar("aviso", texto="A sessão do ServiceNow expirou — faça o login de novo e rode "
                                 "outra vez (os chamados já encerrados ficam marcados e são pulados).")
    print("\n--- Resumo da execução ---")
    print(f"Encerrados: {contagem['ok']} | Já estavam encerrados: {contagem['ja_encerrado']} | "
          f"Falharam: {contagem['erro']} | Corrigir na planilha: {contagem['invalido']} | "
          f"Repetidos: {contagem['repetido']}"
          + (f" | Pulados (já concluídos): {final['pulados']}" if final["pulados"] else ""))
    if caminho_relatorio:
        print(f"Relatório: {caminho_relatorio}")
    return final


# ============================================================================
# CORREÇÃO DO TÉRMINO REAL DOS CHAMADOS JÁ ENCERRADOS
# ============================================================================
# 🔧 AJUSTE AQUI — só mexe em chamados encerrados a partir deste dia (antes dele, o término já
# ficava no dia do fechamento e está certo)
CORRIGIR_ENCERRADOS_DESDE = datetime(2026, 11, 10)
FUSO_HORAS = -3                     # horário de Brasília (sem horário de verão): a API devolve em UTC
STATUS_TERMINO_CORRIGIDO = "término corrigido"
STATUS_TERMINO_CONFERIDO = "término conferido"     # encerrado desde a data acima e o término já estava certo


def _na_pagina(page, funcao, *args, tentativas: int = 6, **kw):
    """
    Roda `funcao` (page.evaluate / page.wait_for_function...) e, se a página recarregar no meio
    ("Execution context was destroyed" — o ServiceNow recarrega depois do Salvar), espera a
    página nova carregar e tenta de novo.
    """
    for tentativa in range(tentativas):
        try:
            return funcao(*args, **kw)
        except Exception as erro:
            texto = str(erro)
            if tentativa == tentativas - 1 or not ("context was destroyed" in texto or "navigat" in texto
                                                   or "Target closed" in texto or "frame was detached" in texto
                                                   or "ERR_ABORTED" in texto):
                raise
            try:
                page.wait_for_load_state("domcontentloaded", timeout=30000)
            except Exception:
                pass
            page.wait_for_timeout(1000)


def _api_para_local(valor):
    """'2026-11-10 17:37:00' (UTC, como a API devolve) -> datetime no horário de Brasília."""
    if isinstance(valor, dict):
        valor = valor.get("value")
    if not valor:
        return None
    try:
        return datetime.strptime(str(valor)[:19], "%Y-%m-%d %H:%M:%S") + timedelta(hours=FUSO_HORAS)
    except ValueError:
        return None


def _campo(tarefa, nome, chave="display_value"):
    v = tarefa.get(nome)
    return (v.get(chave) or "") if isinstance(v, dict) else str(v or "")


def consultar_tarefas_encerradas(page, sgms: list) -> dict:
    """
    Só leitura: {sgm: [{"man", "sys_id", "estado", "fechado", "inicio", "termino"}]} com as datas já
    no horário de Brasília. Levanta erro se a consulta não for permitida.
    """
    saida = {}
    sgms = sorted({s for s in sgms if s.startswith("SGM")})
    for i in range(0, len(sgms), 40):
        query = "parent.numberIN" + ",".join(sgms[i:i + 40])
        resposta = _na_pagina(page, page.evaluate,
            """async (query) => {
                const token = window.g_ck || (window.NOW && window.NOW.g_ck) || '';
                const url = '/api/now/table/wm_task?sysparm_display_value=all&sysparm_limit=1000'
                          + '&sysparm_fields=number,sys_id,state,parent.number,closed_at,work_start,work_end'
                          + '&sysparm_query=' + encodeURIComponent(query);
                try {
                    const r = await fetch(url, {headers: {'Accept': 'application/json', 'X-UserToken': token},
                                                credentials: 'same-origin'});
                    if (!r.ok) return {erro: 'HTTP ' + r.status};
                    return await r.json();
                } catch (e) { return {erro: String(e)}; }
            }""", query)
        if not isinstance(resposta, dict) or "result" not in resposta:
            raise RuntimeError("o ServiceNow não deixou consultar as datas dos chamados ("
                               + str(resposta.get("erro") if isinstance(resposta, dict) else resposta) + ")")
        for t in resposta["result"]:
            pai = _campo(t, "parent.number")
            saida.setdefault(pai, []).append({
                "man": _campo(t, "number"), "sys_id": _campo(t, "sys_id", "value"),
                "estado": _campo(t, "state"), "fechado": _api_para_local(t.get("closed_at")),
                "inicio": _api_para_local(t.get("work_start")), "termino": _api_para_local(t.get("work_end"))})
    return saida


def ler_termino_atual(page, sys_id: str):
    """Término real gravado agora no ServiceNow (só leitura), no horário de Brasília."""
    resposta = _na_pagina(page, page.evaluate,
        """async (sysId) => {
            const token = window.g_ck || (window.NOW && window.NOW.g_ck) || '';
            const r = await fetch('/api/now/table/wm_task/' + sysId + '?sysparm_fields=work_end',
                                  {headers: {'Accept': 'application/json', 'X-UserToken': token},
                                   credentials: 'same-origin'});
            if (!r.ok) return null;
            return (await r.json()).result.work_end;
        }""", sys_id)
    return _api_para_local(resposta)


def termino_correto(tarefa):
    """Término que a tarefa encerrada deveria ter (mesma regra de agora), ou None se não muda."""
    if not (tarefa["fechado"] and tarefa["termino"]):
        return None
    fmt = "%d/%m/%Y %H:%M:%S"
    inicio = formatar_data_hora_servicenow(tarefa["inicio"]) if tarefa["inicio"] else ""
    atual = formatar_data_hora_servicenow(tarefa["termino"])
    novo = termino_para_servicenow(inicio, atual, agora=tarefa["fechado"])
    return None if novo == atual else datetime.strptime(novo, fmt)


def _esperar_formulario(page) -> bool:
    """Espera o formulário da tarefa montar; devolve se o campo Término real está nele."""
    if sessao_expirou(page):
        raise SessaoExpirada()
    _na_pagina(page, page.wait_for_function,
               "() => window.g_form && g_form.getTableName && g_form.getTableName() === 'wm_task'", timeout=30000)
    return bool(_na_pagina(page, page.evaluate, "() => g_form.hasField('work_end')"))


def abrir_tarefa_na_exibicao_padrao(page, sys_id: str) -> None:
    """
    Abre a tarefa na "Exibição padrão" (a que tem a aba Real). Outras exibições, como a
    "dispatchworkspace", não têm o Término real — e o ServiceNow guarda a última exibição usada.
    """
    base = f"{SERVICENOW_URL}/wm_task.do?sys_id={sys_id}"
    for sufixo in ("&sysparm_view=", "&sysparm_view=default"):
        _na_pagina(page, page.goto, base + sufixo, wait_until="domcontentloaded")
        if _esperar_formulario(page):
            return
    try:                                   # o mesmo que botão direito › Exibição › Exibição padrão
        try:
            page.evaluate("() => switchView('section', 'wm_task', '')")
        except Exception:
            pass                           # a troca de exibição recarrega a página: é esperado
        page.wait_for_timeout(1500)
        page.wait_for_load_state("domcontentloaded", timeout=30000)
        if _esperar_formulario(page):
            return
    except Exception:
        pass
    raise RuntimeError("o Término real não aparece na tela do chamado — no ServiceNow, clique com o botão "
                       "direito em Salvar › Exibição › Exibição padrão e rode a correção de novo")


def gravar_termino(page, tarefa, novo: datetime) -> None:
    """Abre a tarefa, troca SÓ o término real, clica em Salvar e confere pela consulta."""
    abrir_tarefa_na_exibicao_padrao(page, tarefa["sys_id"])
    texto = formatar_data_hora_servicenow(novo)
    resposta = _na_pagina(page, page.evaluate,
        """(valor) => {
            if (!g_form.hasField('work_end')) return 'o campo Término real não está nesta tela (visão: ' +
                ((document.querySelector('input[name=sysparm_view]') || {}).value || 'padrão') + ')';
            // não pergunta ao formulário se o campo está bloqueado (essa resposta veio errada no ServiceNow
            // da equipe); quem decide é a conferência depois de salvar
            g_form.setValue('work_end', valor);
            return g_form.getValue('work_end') ? '' : 'o ServiceNow não aceitou a nova data no campo Término real';
        }""", texto)
    if resposta:
        raise RuntimeError(resposta)
    fechar_popup_chamados_pausados(page)
    botao = page.locator("#sysverb_update_and_stay, button:text-is('Salvar')").first
    if botao.count():
        botao.click(timeout=5000)
    else:
        _na_pagina(page, page.evaluate, "() => gsftSubmit(null, g_form.getFormElement(), 'sysverb_update_and_stay')")
    # o Salvar recarrega a tela: espera a página nova antes de consultar
    page.wait_for_timeout(2000)
    try:
        page.wait_for_load_state("domcontentloaded", timeout=30000)
        _esperar_formulario(page)
    except SessaoExpirada:
        raise
    except Exception:
        pass
    for _ in range(10):                                 # o salvar pode levar uns segundos
        gravado = ler_termino_atual(page, tarefa["sys_id"])
        if gravado and abs((gravado - novo).total_seconds()) < 60:
            return
        page.wait_for_timeout(1000)
    msg = ler_mensagens_erro_servicenow(page)
    raise RuntimeError("o ServiceNow não gravou o novo término"
                       + (f" — diz: {msg}" if msg else f" (continua {gravado:%d/%m/%Y %H:%M})" if gravado else ""))


def corrigir_terminos(notificar=notificar_no_terminal, parar=None, url_online: str = None, aba: str = None,
                      linha_inicial: int = None, confirmar_primeiro=None) -> dict:
    """
    Linhas com "OK - encerrado" a partir de `linha_inicial`: põe o término real no dia em que o
    chamado foi encerrado (mesma regra de termino_para_servicenow, inclusive fim de semana).
    Só mexe em tarefas encerradas desde CORRIGIR_ENCERRADOS_DESDE. Depois do 1º chamado corrigido,
    `confirmar_primeiro(texto)` decide se continua.
    """
    from playwright.sync_api import sync_playwright
    criar_pastas()
    url_online = url_online or PLANILHA_ONLINE_URL
    aba = aba or ABA_PLANILHA_ONLINE
    linha_inicial = linha_inicial or LINHA_INICIAL_PADRAO
    resultados, a_anotar, nao_anotados = [], [], []
    interrompido = sessao_caiu = False
    local = None
    with sync_playwright() as p:
        context = abrir_navegador(p)
        page = context.pages[0] if context.pages else context.new_page()
        page.on("dialog", lambda dialog: dialog.accept())
        try:
            print("Baixando a planilha online...")
            local = baixar_planilha_online(context, url_online)
            itens = ler_itens_da_planilha(local, notificar, aba=aba, linha_inicial=linha_inicial)
            alvo = [i for i in itens
                    if sem_acento(i.get("status_atual") or "").startswith("ok - encerrado")
                    and STATUS_TERMINO_CORRIGIDO not in (i.get("status_atual") or "")
                    and STATUS_TERMINO_CONFERIDO not in (i.get("status_atual") or "")
                    and i["sgm"].startswith("SGM")]
            print(f"{len(alvo)} linha(s) com \"OK - encerrado\" a partir da linha {linha_inicial}.")
            notificar("inicio", total=len(alvo), pulados=0, invalidos=0, repetidos=0)
            if not alvo:
                return {"contagem": {"ok": 0, "ja_encerrado": 0, "erro": 0}, "relatorio": None,
                        "interrompido": False, "sessao_expirada": False, "nao_anotados": []}
            if not entrar_no_servicenow(page, notificar):
                raise SessaoExpirada()
            print("Consultando no ServiceNow quando cada chamado foi encerrado (só leitura)...")
            tarefas = consultar_tarefas_encerradas(page, [i["sgm"] for i in alvo])
            corrigidos = falhas_seguidas = 0
            for n, item in enumerate(alvo, 1):
                if parar is not None and parar.is_set():
                    interrompido = True
                    break
                notificar("item_inicio", n=n, total=len(alvo), sgm=item["sgm"], linha=item["linha"])
                resultado, motivo, texto_log = "ja_encerrado", "", "• já estava certo"
                try:
                    candidatas = [t for t in tarefas.get(item["sgm"], [])
                                  if estado_e_encerrado(t["estado"]) and t["fechado"]
                                  and t["fechado"] >= CORRIGIR_ENCERRADOS_DESDE]
                    if not candidatas:
                        motivo = "nenhuma tarefa encerrada desde " + CORRIGIR_ENCERRADOS_DESDE.strftime("%d/%m")
                        texto_log = f"• {motivo}"
                    feitas = []
                    for t in candidatas:
                        novo = termino_correto(t)
                        if novo is None:
                            continue
                        antes = t["termino"]
                        gravar_termino(page, t, novo)
                        feitas.append(f"{t['man']}: {antes:%d/%m %H:%M} → {novo:%d/%m %H:%M}")
                        print(f"  {t['man']}: término {antes:%d/%m/%Y %H:%M} → {novo:%d/%m/%Y %H:%M} "
                              f"(encerrado em {t['fechado']:%d/%m %H:%M})")
                    status = (item.get("status_atual") or STATUS_CONCLUIDO).strip()
                    if feitas:
                        resultado, motivo = "ok", "; ".join(feitas)
                        texto_log = "✔ término corrigido: " + motivo
                        a_anotar.append((item, f"{status} · {STATUS_TERMINO_CORRIGIDO}"))
                        corrigidos += 1
                    elif candidatas:
                        # encerrado desde a data de corte e já com o término certo (inclusive os corrigidos
                        # numa rodada anterior que não chegou a anotar): marca para não reconferir
                        a_anotar.append((item, f"{status} · {STATUS_TERMINO_CONFERIDO}"))
                    falhas_seguidas = 0
                except SessaoExpirada:
                    sessao_caiu = True
                    resultado, motivo, texto_log = "erro", "a sessão do ServiceNow expirou", "✘ sessão expirou"
                except Exception as erro:
                    resultado, motivo = "erro", motivo_amigavel(erro)
                    texto_log = f"✘ falhou: {motivo}"
                    falhas_seguidas += 1
                    try:
                        page.screenshot(path=str(ERROS_DIR / f"erro_termino_{item['sgm']}.png"))
                    except Exception:
                        pass
                resultados.append({**item, "resultado": resultado, "motivo": motivo})
                notificar("item_fim", n=n, total=len(alvo), sgm=item["sgm"], resultado=resultado,
                          motivo=motivo, texto=texto_log)
                if sessao_caiu:
                    break
                if falhas_seguidas >= 2 and corrigidos == 0:
                    print("  Os dois primeiros falharam: parando para não insistir.")
                    interrompido = True
                    break
                if resultado == "ok" and corrigidos == 1 and confirmar_primeiro is not None:
                    if not confirmar_primeiro(f"{item['sgm']} — {motivo}"):
                        interrompido = True
                        break
        finally:
            try:
                nao_anotados = anotar_tudo_no_fim(context, a_anotar, True, url_online, aba, local, notificar)
            except Exception as erro:
                print(f"  ⚠️  Não consegui anotar os Status: {resumir_erro(erro)}")
                nao_anotados = [item["linha"] for item, _ in a_anotar]
            try:
                context.close()
            except Exception:
                pass
    relatorio = None
    if resultados:
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Correção do término"
        ws.append(["Linha", "SGM", "Técnico", "Resultado", "Detalhe"])
        nomes = {"ok": "Término corrigido", "ja_encerrado": "Já estava certo", "erro": "Falhou"}
        for r in resultados:
            ws.append([r["linha"], r["sgm"], r.get("tecnico", ""), nomes[r["resultado"]], r["motivo"]])
        for col, larg in zip("ABCDE", (8, 13, 22, 18, 80)):
            ws.column_dimensions[col].width = larg
        relatorio = RESULTADOS_DIR / f"correcao_termino_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        wb.save(relatorio)
    contagem = {k: sum(1 for r in resultados if r["resultado"] == k) for k in ("ok", "ja_encerrado", "erro")}
    return {"contagem": contagem, "relatorio": relatorio, "interrompido": interrompido,
            "sessao_expirada": sessao_caiu, "nao_anotados": nao_anotados}


def anotar_tudo_no_fim(context, a_anotar: list, online: bool, url_online, aba, local, notificar) -> list:
    """
    Escreve todos os Status de uma vez, depois de passar por todos os chamados.
    Devolve as linhas que não ficaram anotadas (para conferir à mão).
    """
    if not a_anotar:
        return []
    total = len(a_anotar)
    print(f"\nAnotando o Status de {total} linha(s) na planilha...")
    if not online:
        if local is None or Path(local).parent == DOWNLOAD_DIR:
            return []                     # cópia baixada só para ler: não há onde anotar
        escritor = EscritorStatus(local, notificar)
        for n, (item, texto) in enumerate(a_anotar, 1):
            notificar("anotando", n=n, total=total)
            anotar(escritor, item, texto)
        if escritor.pendente:
            escritor.salvar()
        return list(escritor.nao_anotados) if hasattr(escritor, "nao_anotados") else []

    try:
        escritor = EscritorStatusOnline(context, url_online, aba, letra_coluna_status(local, aba), notificar)
    except Exception as erro:
        notificar("aviso", texto=f"Não consegui abrir a planilha online para anotar o Status "
                                 f"({motivo_amigavel(erro)}). Os resultados estão no relatório.")
        return [item["linha"] for item, _ in a_anotar]
    problemas = []
    for n, (item, texto) in enumerate(a_anotar, 1):
        notificar("anotando", n=n, total=total)
        try:
            r = escritor.anotar_rapido(item["linha"], item["coluna_id"], item["id"], texto)
        except Exception as erro:
            print(f"  ⚠️  linha {item['linha']}: {resumir_erro(erro)}")
            r = "erro"
        if r == "linha_mudou" or r == "erro":
            # linha mudou de lugar (alguém inseriu/apagou linhas) ou falhou: caminho cuidadoso
            anotar(escritor, item, texto)
    # confere tudo baixando a planilha de novo (uma vez só)
    try:
        import openpyxl
        from openpyxl.utils import column_index_from_string
        col_status = column_index_from_string(escritor.coluna) - 1

        def nao_conferem(caminho):
            ws_wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
            ws = ws_wb[aba] if aba in ws_wb.sheetnames else ws_wb.active
            por_id = {}
            for linha in ws.iter_rows(min_row=1, values_only=True):
                ident = texto_limpo(linha[1]) if len(linha) > 1 else ""
                if ident:
                    por_id[ident] = texto_limpo(linha[col_status]) if len(linha) > col_status else ""
            ws_wb.close()
            return [item["linha"] for item, texto in a_anotar
                    if not por_id.get(item["id"], "").lstrip("'").startswith(texto_para_celula(texto)[:20])]

        ultimo = {"problemas": []}

        def tudo_conferido(caminho):
            ultimo["problemas"] = nao_conferem(caminho)
            return not ultimo["problemas"]

        baixar_quando_salvar(context, url_online, tudo_conferido, espera_max=180)
        problemas = ultimo["problemas"]
    except Exception as erro:
        print(f"  (não consegui conferir os Status na planilha: {resumir_erro(erro)})")
        problemas = list(escritor.nao_anotados)
    if problemas:
        notificar("aviso", texto=f"{len(problemas)} Status não conferiram na planilha — confira as linhas: "
                                 f"{', '.join(map(str, sorted(set(problemas))[:20]))}")
    return sorted(set(problemas))


def anotar(escritor, item, texto) -> None:
    """Anota o status na planilha (local ou online); falha ao anotar não derruba a execução."""
    try:
        if isinstance(escritor, EscritorStatusOnline):
            escritor.anotar(item["linha"], item["coluna_id"], item["id"], texto)
        else:
            escritor.anotar(item["linha"], texto)
    except Exception as erro:
        if hasattr(escritor, "nao_anotados"):
            escritor.nao_anotados.append(item["linha"])
        print(f"  ⚠️  Não consegui anotar o status da linha {item['linha']}: {resumir_erro(erro)}")


def main() -> None:
    if "--login" in sys.argv:
        fazer_login()
        return
    if "--online" in sys.argv:
        executar(online=True)
        return
    argumentos = [a for a in sys.argv[1:] if not a.startswith("--")]
    planilha = argumentos[0] if argumentos else (os.getenv("EXCEL_LOCAL_PATH") or "").strip().strip('"')
    if planilha and not Path(planilha).exists():
        sys.exit(f"Planilha não encontrada: {planilha}")
    if not planilha and not EXCEL_ONLINE_URL:
        sys.exit("Informe a planilha: python main.py \"C:\\caminho\\planilha.xlsx\"")
    executar(planilha or None)


if __name__ == "__main__":
    main()
