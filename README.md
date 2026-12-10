# Apontamento de Horas — Encerramento de Chamados no ServiceNow

Aplicativo para Windows (Python + Playwright + CustomTkinter) que encerra no ServiceNow, em lote, os chamados de manutenção registrados numa planilha de controle. Ele também traz para a planilha as respostas novas de um formulário do Microsoft Forms e, no fim, escreve o resultado de cada chamado na própria planilha.

Uso no meu trabalho, no back-office de Manutenção. O encerramento era dividido entre várias pessoas da equipe. Hoje uma pessoa dá conta do lote, e o aplicativo é usado por outros colegas da equipe.

<p align="center">
  <img src="docs/tela_inicial.png" width="430" alt="Tela inicial: planilha conferida e opções">
  &nbsp;
  <img src="docs/encerrando.png" width="430" alt="Encerrando chamados: andamento e contadores">
</p>
<p align="center"><sub>Telas com dados fictícios</sub></p>

---

## Evolução

| Versão | Como era usado |
|---|---|
| 1. Script | `python main.py` no terminal, com a planilha baixada no computador |
| 2. Aplicativo | Interface gráfica, planilha online, Forms integrado, instalador e atualização automática |
| 3. Layout novo | Tela reorganizada para quem não é da área técnica: cabeçalho e botão principal fixos, só o meio rola |
| 4. Colagem em bloco | Respostas do Forms entram na planilha numa colagem só, em vez de digitadas célula por célula |
| 5. Rodada do Forms | Opção de encerrar só os chamados puxados na rodada; término real no dia do fechamento; Aceitar confirmado antes de seguir |

O `main.py` continua funcionando sozinho pela linha de comando; o aplicativo (`app_apontamento.py`) usa ele como motor.

---

## Por que existe

Cada encerramento segue sempre os mesmos passos (aceitar, iniciar, preencher horários, informar o fechamento, encerrar), mas três detalhes impedem uma automação simples:

- **A planilha é preenchida por várias pessoas**: números de chamado com espaço ou sem o zero da frente, datas e horas em formatos diferentes, o mesmo chamado lançado duas vezes
- **Os chamados não estão todos no mesmo estado**: alguns já foram aceitos, outros estão pausados ou já encerrados
- **Os dados chegam por um formulário** que tem limite de respostas: precisava ser copiado para a planilha e zerado com frequência, à mão

O aplicativo trata esses casos em vez de assumir que tudo está no formato e no estado esperados.

---

## Layout

A tela foi reorganizada em três faixas, para que o botão principal esteja sempre à vista, mesmo em notebook com zoom de 125% ou 150%:

```
┌───────────────────────────────────────────────┐
│ Cabeçalho fixo   nome do programa · login      │
├───────────────────────────────────────────────┤
│ Corpo com rolagem                              │
│   Andamento (só aparece enquanto algo roda)    │
│   Planilha de controle                         │
│   Opções (Forms, varredura)                    │
├───────────────────────────────────────────────┤
│ Rodapé fixo      dica do próximo passo · botão │
└───────────────────────────────────────────────┘
```

- **Resumo da planilha em cinco blocos fixos**: prontos, com ajuste, para corrigir, repetidos e já concluídos. Os blocos ficam sempre no mesmo lugar; os zerados aparecem apagados e os que têm itens viram clicáveis (`›`) e abrem a lista
- **Login discreto depois da primeira vez**: sem login salvo, o botão fica em destaque; com login, vira só um link para refazer
- **Dica no rodapé** muda conforme o momento: o que fazer na primeira vez, o que está acontecendo durante a execução
- **Andamento** mostra chamado atual, técnico, horário estimado de término e os contadores de encerrados, já encerrados e falhas
- Espaçamentos e margens centralizados em constantes (`MARGEM`, `PAD`, `ESPACO`) e textos que quebram linha conforme a largura da janela

---

## O que o aplicativo faz

**1. Puxa as respostas do Forms para a planilha** (opcional, antes de encerrar)
- Lê as respostas novas do formulário e baixa a planilha de respostas como backup
- **Cola todas as respostas novas de uma vez** (até 100 linhas por colagem): põe o bloco na área de transferência, aperta Ctrl+V de verdade e devolve depois o que a pessoa tinha copiado
- Confere a primeira e a última linha coladas (ID, chamado, horários e última coluna). Se a colagem saiu deslocada, desfaz com Ctrl+Z e confere que a área ficou limpa; se não colou nada, não desfaz (para não apagar o bloco anterior)
- Se a colagem não der certo, digita linha por linha, conferindo cada célula na barra de fórmulas e redigitando o que o Excel perdeu
- Confirma na própria planilha aberta que cada linha ficou completa. Linha pela metade é limpa e não conta como copiada
- **Só apaga do Forms o que foi confirmado na planilha.** "Excluir todas as respostas" só é usado se todas estiverem confirmadas, e isso é conferido de novo logo antes de confirmar a exclusão; senão apaga uma a uma
- Compara os backups com a planilha e avisa respostas faltando, linhas diferentes do que veio do Forms, IDs repetidos ou linhas estranhas

**2. Confere a planilha**
- Baixa a versão mais nova da planilha online (ou lê o arquivo local) a partir da linha escolhida
- Padroniza o número do chamado (`SGM` + 7 dígitos) e junta data e hora em qualquer formato que o Excel entregue
- Separa o que está pronto do que precisa de correção, marca repetidos e pula os já concluídos

**3. Encerra cada chamado no ServiceNow**
- Busca a tarefa (MAN) do chamado e **confere se o técnico atribuído é o mesmo da planilha**; se não for, não mexe
- Executa só as etapas que faltam: Aceitar → Start Work → Retomar Trabalho → Não aplicar material
- Preenche início e término reais e as informações de fechamento, e clica em **Encerrado Concluído**
- Depois de Aceitar, espera o ServiceNow confirmar e o Start Work / Retomar aparecer antes de seguir (antes olhava a tela velha e pulava o Start Work)
- O término real vai com a data do dia do fechamento e a hora do fim do atendimento (nunca no futuro); atendimento de fim de semana mantém a data dele

**4. Escreve o resultado na planilha**, numa coluna "Status" que começa sempre por uma palavra-chave:

| Status | Significado |
|---|---|
| `OK - encerrado` / `OK - já estava encerrado` | Pronto; pulado nas próximas execuções |
| `CORRIGIR - <motivo>` | Dado da planilha precisa de ajuste (ex.: técnico diferente) |
| `ERRO - <motivo>` | Falhou no ServiceNow; entra de novo na próxima execução |
| `REPETIDO - mesmo SGM da linha N` | Lançamento duplicado |

**Só os puxados nesta rodada** (opcional, com o Forms ligado): encerra apenas os chamados que vieram do Forms agora; os que ficaram com ERRO ou CORRIGIR de rodadas anteriores esperam.

**Varredura** (opcional): reabre todos os chamados a partir da linha inicial, inclusive os que já estão OK, para revisar o que ficou aberto.

---

## Cuidados embutidos

- **Confirma cada mudança de status**: depois de Start Work, Retomar Trabalho e Encerrar, espera o botão sumir da tela, que é o sinal de que o ServiceNow aceitou; se não aceitou, lê a mensagem de erro e tenta mais uma vez
- **Espera a tela do chamado montar** (até 15 s) antes de concluir que não há botão de Aceitar
- **Erro em um chamado não derruba o lote**: o motivo vai para a planilha, para o relatório e para um print da tela
- **"Parar após este chamado"** termina o chamado em andamento antes de parar; clicar em "Encerrar" de novo retoma normalmente
- **Erro na tela não trava o programa**: é registrado em `erros_tela.log` e os botões voltam a funcionar
- **Por que Ctrl+V de verdade**: o Excel Online ignora colagem criada pela própria página (evento sintético); só aceita a que vem do teclado. A primeira versão da colagem caía sempre na digitação por causa disso
- **Não digita senha**: o login é feito uma vez, pela pessoa, e a sessão fica salva no perfil do navegador

---

## Distribuição para a equipe

- **Instalador portátil**: um `.zip` com o Python embutido e um `.bat` de instalação. Não precisa instalar Python, pedir acesso de administrador nem ter internet
- **Atualização automática**: ao abrir, o programa olha uma pasta compartilhada (`PASTA_ATUALIZACAO`). Se houver versão nova completa lá, copia os arquivos e reabre sozinho; sem rede, abre a versão instalada (`atualizador.py`)
- **Dados de cada usuário** (login salvo, relatórios, prints) ficam em `%LOCALAPPDATA%`, fora da pasta do programa, e sobrevivem às atualizações

---

## Instalação (para rodar pelo código)

Requisitos: Windows, Python 3.10+ e Microsoft Edge.

```bash
git clone https://github.com/Neres73/automacao_servicenow_chamados.git
cd automacao_servicenow_chamados

python -m venv .venv
.venv\Scripts\activate

pip install -r requirements.txt
playwright install msedge
```

## Configuração

```bash
copy .env.example .env
```

| Variável | O que é | Padrão |
|---|---|---|
| `SERVICENOW_URL` | URL da sua instância do ServiceNow | obrigatória |
| `SERVICENOW_TASK_LIST_URL` | URL da lista de tarefas usada na busca | derivada de `SERVICENOW_URL` |
| `PLANILHA_ONLINE_URL` | Link de compartilhamento da planilha no Excel Online | — |
| `ABA_PLANILHA_ONLINE` | Aba da planilha com os chamados | `base` |
| `LINHA_INICIAL` | Linha a partir da qual processar | `2` |
| `FORMS_URL` | Link de edição do formulário do Microsoft Forms | — (função do Forms fica desligada) |
| `DOMINIO_CONTA` | Domínio da conta corporativa, para escolher a conta certa na tela "Escolha uma conta" | — |
| `PASTA_ATUALIZACAO` | Pasta compartilhada das atualizações | — (não atualiza) |
| `EXCEL_LOCAL_PATH` | Planilha local, para o modo linha de comando | — |

**Colunas lidas da planilha** (procuradas pelo nome do cabeçalho):

| Coluna | Conteúdo |
|---|---|
| E | Número do chamado SGM |
| G | Técnico (comparado com o técnico atribuído no ServiceNow) |
| I | Data de atendimento |
| J / K | Horário de início / fim do atendimento |
| L / M | Nome / matrícula do validador |

Os seletores que podem variar de uma instância do ServiceNow para outra estão marcados no código com `🔧 AJUSTE AQUI`.

## Uso

```bash
python app_apontamento.py   # aplicativo com interface
```

Pela linha de comando, sem interface:

```bash
python main.py --login               # 1ª vez: login na Microsoft e no ServiceNow; a sessão fica salva
python main.py --online              # usa a planilha online
python main.py caminho\planilha.xlsx # usa um arquivo local
```

---

## Limitações

- Seletores e campos personalizados são os da instância onde o aplicativo foi feito; outra instância exige ajustes
- O código de fechamento é sempre "Outros"
- Roda um chamado por vez, com o navegador visível
- Sem modo de simulação: rodar **encerra os chamados de verdade**
- A escrita na planilha online depende da interface do Excel Online; mudanças nela podem exigir ajustes
- Durante a colagem, a área de transferência do Windows é usada por um instante

## Estrutura

```
├── app_apontamento.py # interface (CustomTkinter): telas, andamento, diálogos
├── main.py            # motor: planilha, Forms, ServiceNow, status e relatórios
├── atualizador.py     # atualização automática pela pasta compartilhada
├── icone.ico
├── docs/              # prints do README (dados fictícios)
├── requirements.txt
├── .env.example       # modelo de configuração
└── .gitignore         # ignora .env, perfil do navegador, planilhas e saídas
```

---

Desenvolvido por [Gustavo Neres](https://github.com/Neres73), com apoio do Claude (IA) para modelar a lógica, escrever e revisar o código. As regras de negócio, os critérios de validação e o layout da tela vêm do uso real e foram verificados em execução. Projeto compartilhado como portfólio: nenhuma URL, credencial ou dado da empresa está no repositório. Licença MIT.
