"""Configuração do Dashboard Studio Fiscal — equipe de vendas (closers)."""
from datetime import date, datetime
from zoneinfo import ZoneInfo
import calendar
import os

# ============= PERÍODO (mês corrente) =============
# DASHBOARD_MONTH (env var, formato 'AAAA-MM') força o mês pra gerar uma página
# congelada de um mês já fechado (ex: arquivar julho antes de virar pra agosto),
# sem depender da data real do sistema. Uso normal (automação) não define isso.
_month_override = os.environ.get('DASHBOARD_MONTH')
if _month_override:
    _override_year, _override_month = map(int, _month_override.split('-'))
    _today = date(_override_year, _override_month, 1)
else:
    # Data de hoje no horário de Brasília. O GitHub Actions roda em UTC: com date.today()
    # o mês virava às 21h do último dia (00h UTC) e o mês que fechava perdia as últimas
    # 3 horas. Assim dezembro congela com o ciclo das 23h30 e janeiro começa à meia-noite.
    _today = datetime.now(ZoneInfo('America/Sao_Paulo')).date()
MONTH_START = date(_today.year, _today.month, 1)
TODAY = datetime.now(ZoneInfo('America/Sao_Paulo')).date()  # hoje de verdade (Brasília), mesmo com DASHBOARD_MONTH
MONTH_END = date(_today.year, _today.month, calendar.monthrange(_today.year, _today.month)[1])
MONTH_LABEL = {
    1: 'Janeiro', 2: 'Fevereiro', 3: 'Março', 4: 'Abril', 5: 'Maio', 6: 'Junho',
    7: 'Julho', 8: 'Agosto', 9: 'Setembro', 10: 'Outubro', 11: 'Novembro', 12: 'Dezembro',
}[_today.month] + f' {_today.year}'

# Janela ampla de fetch de atividades (pega due_date futuro além do fim do mês,
# pra "para acontecer" continuar aparecendo mesmo perto da virada do mês)
FETCH_START = date(_today.year, _today.month, 1)
FETCH_END = date(_today.year, _today.month, 28) if _today.month == 12 else date(_today.year, _today.month + 1, 28)

# ============= CLOSERS =============
# Adalberto Neto saiu em 03/11/2026 — passou a integrar o time da Studio Agro,
# não conta mais aqui.
CLOSERS = [
    {
        'id': 22760768,
        'nome': 'Leonardo Ribeiro',
        'email': 'leonardo.ribeiro@grupostudio.com.br',
        'foto': 'https://usericons.pipedrive.com/profile_120x120_22760768_5329c507a3b64e959d03f5aea84e92a7.jpg',
        'apelidos_planilha': {'leo', 'leonardo'},
    },
    {
        # Entrou em 16/11/2026, novo closer de Outbound (usuário Pipedrive
        # criado no mesmo dia). Configurou foto de perfil no Pipedrive em
        # 07/12/2026 — antes disso ficava None, caindo no fallback de avatar
        # genérico do template (onerror do <img>, dashboard_template.html).
        'id': 27575273,
        'nome': 'João Pedro Severo',
        'email': 'joao.severo@grupostudio.com.br',
        'foto': 'https://usericons.pipedrive.com/profile_120x120_27575273_2f5a2da7edd2aa6e731abc246ec6c9a5.jpg',
        'apelidos_planilha': {'joão', 'joao', 'joão severo', 'joao severo', 'severo'},
    },
    {
        'id': 23882023,
        'nome': 'Fred Garcia',
        'email': 'frederico.garcia@grupostudio.com.br',
        'foto': 'https://usericons.pipedrive.com/profile_120x120_23882023_7a0d02ab9e79475246f7e835ffbcd52a.jpg',
        'apelidos_planilha': {'fred', 'fred garcia', 'frederico'},
    },
    {
        'id': 25500365,
        'nome': 'Luciana Issler',
        'email': 'luciana.issler@grupostudio.com.br',
        'foto': 'https://usericons.pipedrive.com/profile_120x120_25500365_d2313a12bf3bfa0b46a219c8371cb14e.jpg',
        'apelidos_planilha': {'luciana', 'luciana issler', 'luciana krewer issler'},
    },
    {
        # Acumula as duas funções desde sempre: agendador (ver AGENDADORES
        # abaixo) E closer do funil Rebarba (reativação) — achado 07/12/2026
        # quando um contrato de parceria fechado por ele (dono no Pipedrive)
        # não aparecia em nenhum "Contratos fechados" do painel, porque até
        # então só estava na lista de AGENDADORES, nunca em CLOSERS.
        'id': 24560514,
        'nome': 'Jonatans Junior',
        'email': 'jonatans.junior@grupostudio.com.br',
        'foto': 'https://usericons.pipedrive.com/profile_120x120_24560514_fa51b2dfd5e321ced50ab6857beeba69.jpg',
        'apelidos_planilha': {'jonatans', 'jonatans junior'},
    },
]
CLOSER_IDS = [c['id'] for c in CLOSERS]

# ============= AGENDADORES (equipe de agendamento, a partir de 11/08/2026) =============
# SDRs dedicados a agendar CC1 só pro time da Studio Fiscal a partir de 11/08/2026
# (antes atendiam vários times — ver histórico de chat). Não são closers: não têm
# negócio como "dono" no sentido de fechamento, o painel só mostra a produtividade
# deles (leads recebidos / agendamentos / realizadas).
AGENDADORES = [
    {
        'id': 24560514,
        'nome': 'Jonatans Junior',
        'email': 'jonatans.junior@grupostudio.com.br',
    },
    # Jailson Ribas (id 27556903) entrou em 03/11/2026 no lugar de Leonardo
    # Soares, mas trabalhou só 1 dia e saiu do time — removido em 07/12/2026.
    {
        # Novo SDR, entrou 11/12/2026. Usuário do Pipedrive criado no mesmo dia,
        # ainda sem foto (icon_url None) — cai no fallback de avatar genérico do
        # painel, igual o João Pedro Severo quando entrou.
        'id': 27613443,
        'nome': 'Nicolas Fraga',
        'email': 'nicolas.fraga@grupostudio.com.br',
    },
]
AGENDADOR_IDS = [a['id'] for a in AGENDADORES]

# Metas do time de agendamento (confirmado com o time, 11/08/2026):
# - % agendamento = agendamentos / leads recebidos
# - % realizada = CC1s realizadas / agendamentos
META_AGENDAMENTO_PCT = 0.30
META_AGENDADOR_REALIZADA_PCT = 0.65

# ============= PIPEDRIVE: tipos de atividade =============
ACT_CC1 = 'meeting'             # id 2  — CC1 Realizada (done=true) / CC1 Para Acontecer (done=false)
ACT_FPQ = 'fpq_recebida'        # id 13 — FPQ Recebida
ACT_CC2 = 'cc2_realizada1'      # id 10 — CC2 Realizada (done=true) / CC2 Para Acontecer (done=false)
ACT_CC3 = 'cc3_realizada'       # id 32 — CC3 Realizada

# "Leads qualificados" (Consolidado do time, antes da CC1) — existem DUAS chaves de
# atividade chamadas "Qualificação Realizada" na conta ('qualificacao_realizada' e
# 'qualificacao_realizada1'); confirmado em 31/08/2026 que só a com "1" no fim tem
# uso real (a outra tem zero atividades em toda a história da conta).
ACT_QUALIFICACAO_REALIZADA = 'qualificacao_realizada1'

# Atividades do agendador: "Leads recebidos" = 1ª tentativa de contato criada pra ele
# (task que nasce quando o lead é roteado pra ele); "Agendamento" = CC1 marcada como
# agendada por ele (manual ou pelo bot) — a CC1 em si (config.ACT_CC1) fica na agenda
# do CLOSER, não do agendador, então "Realizada" é calculada cruzando o negocio_id do
# agendamento com os CC1 Realizada já buscados pros closers (ver build_dashboard.py).
ACT_TENTATIVA_1 = '1o_tentativa_de_contato'
ACT_AGENDAMENTO_CC1 = 'agendamento_de_cc1'
ACT_AGENDAMENTO_CC1_BOT = 'agendamento_cc1___bot'

# No-show: o time passou a usar essas duas tarefas a partir de 29/08/2026 (antes,
# 0 registros em toda a conta). O "responsável" (user_id) da tarefa é o CLOSER, não
# o agendador — assim dá pra ver de quem foi o no-show pelo lado do closer (dono da
# tarefa) e, cruzando o negocio_id com os agendamentos, também de qual agendador
# (ver build_dashboard.py — mesmo cruzamento já usado pra achar "Realizada").
ACT_NO_SHOW_IMPREVISTO = 'no_show_imprevisto'
ACT_NO_SHOW_DESINTERESSE = 'no_show_desinteresse'

PIPELINE_STUDIO_FISCAL_FRANQUIA = 62

# Funil novo de outbound (pipeline própria, dashboard separado — ver publish/outbound.html)
# — mesma estrutura de 11 etapas do funil 62, com PROSPECT/ABORDAGEM INICIAL/EM
# ATENDIMENTO/REUNIÃO AGENDADA no lugar de LEAD/PRÉ-QUALIFICAÇÃO/EM ATENDIMENTO/MQL
# FRANQUIA; de AGUARDANDO FPQ em diante os nomes e a ordem são idênticos. Cada closer
# cria/adiciona os próprios leads ali (import inicial foi só pontual, sob o Mauricio).
# Ainda sem meta, só produtividade.
PIPELINE_OUTBOUND_STUDIO_FISCAL = 66

# Etapas do pipeline 62, pra referência (IDs reais, confirmados com o time):
# 593 LEAD, 594 PRÉ-QUALIFICAÇÃO, 595 EM ATENDIMENTO, 596 MQL FRANQUIA (qualificação,
# CC1 pode ou não estar agendada) -> 597 AGUARDANDO FPQ (CC1 realizada, 1ª etapa do
# closer), 598 OPORTUNIDADE (FPQ recebida), 599 OPORTUNIDADE QUENTE (CC2 agendada),
# 600 PROPOSTA (CC2 realizada), 601 NEGOCIAÇÃO, 602 ADITIVO JURIDICO, 603 CONTRATO
# ENVIADO. Repasse não é definido pela etapa (o closer às vezes faz a CC1 e já marca
# como perdido ainda em MQL FRANQUIA) — quem perdeu o negócio (owner_id) é que decide
# se foi a Qualificadora (SDR) ou a Expansão (um dos 4 closers). Ver build_dashboard.py.

# "Contrato enviado" é contado pela etapa do negócio (chegou em CONTRATO ENVIADO),
# não por uma atividade separada — o time não estava registrando essa atividade de
# forma confiável, então a etapa do funil é a fonte de verdade (usa stage_change_time
# pra saber quando entrou; só pega negócios que estão *atualmente* nessa etapa).
PIPELINE_STAGE_CONTRATO_ENVIADO = 603

# Etapa "CONTRATO ENVIADO" equivalente no funil Outbound (pipeline 66) — mesma
# lógica, offset consistente de +92 confirmado nas 7 últimas etapas dos dois funis.
PIPELINE_STAGE_CONTRATO_ENVIADO_OUTBOUND = 695

# ============= NOVOS FUNIS (confirmado com o time, 29/08/2026) =============
# "REBARBA STUDIO FISCAL FRANQUIA" — reativação de negócios perdidos do funil 62
# (etapas: PERDIDO -> REATIVAÇÃO -> EM ATENDIMENTO -> REUNIÃO AGENDADA -> AGUARDANDO
# FPQ -> ... -> CONTRATO ENVIADO, de "REUNIÃO AGENDADA" em diante é o mesmo desenho
# do 62). Página própria (publish/rebarba.html), como o Outbound: ainda sem meta, só
# produtividade (CC1/FPQ/CC2/CC3/Contrato enviado/Contratos).
PIPELINE_REBARBA_STUDIO_FISCAL = 65
PIPELINE_STAGE_CONTRATO_ENVIADO_REBARBA = 633

# A 1ª etapa do funil Rebarba é literalmente "PERDIDO" (o negócio cai ali de
# volta quando entra pra reativação) — por isso um negócio da Rebarba só entra
# na planilha de Previsão automaticamente (sync_previsao_auto_add.py) se já
# tiver avançado até "OPORTUNIDADE (FPQ RECEBIDA)" ou depois; antes disso o
# valor/data esperada podem ser resquício do negócio antigo perdido, não um
# closer de fato trabalhando a reativação (pedido do time, 09/09/2026 — caso
# real: Nilza Bernardes ainda na 1ª etapa "PERDIDO", 623, não devia ter entrado).
PIPELINE_STAGE_OPORTUNIDADE_REBARBA = 628

# "OUTBOUND - EVENTOS" — outro motor de outbound (convite/parceria em eventos), sem
# etiqueta de marca nenhuma (diferente do 62/65, que usam LABEL_STUDIO_FISCAL) — o
# time confirmou que esse pipeline é 100% da Fiscal, conta tudo sem filtrar por dono
# nem etiqueta. Reportado JUNTO com o Outbound (mesma página, publish/outbound.html)
# — pro time ele é "outbound", não um funil separado.
PIPELINE_OUTBOUND_EVENTOS = 69
PIPELINE_STAGE_CONTRATO_ENVIADO_EVENTOS = 721

# Funil "Fenalaw 2026" (pipeline 72, criado 19/10/2026) — leads captados no estande
# da feira, compartilhado entre Fiscal e Agro, ainda sem dono de closer (owner_id
# vazio pra quase todo mundo). Sem etiqueta de marca — conta pro painel de quem
# acabar assumindo o negócio como closer (pedido do time, 30/10/2026); enquanto não
# tem dono de nenhum dos dois times, não aparece em nenhum painel.
PIPELINE_FENALAW_2026 = 72
PIPELINE_STAGE_CONTRATO_ENVIADO_FENALAW = 748

# ============= HISTÓRICO DE MESES (menu "Histórico", 01/09/2026) =============
# O link de "mês anterior" só dá pra andar um mês de cada vez — uma vez que um mês
# congela, ele fica preso com o link que tinha quando era o mês atual (ex:
# agosto-2026.html aponta "← Ver mês atual", nunca ganhou um link pra trás porque só
# apontava pra frente enquanto era o mês corrente). O time pediu pra sempre ter TODO
# o histórico à mão, não só o mês anterior — por isso um índice completo (mês inicial
# de cada funil até o mês atual), gerado em build_dashboard.py e mostrado num menu
# "Histórico" em todas as páginas (atuais e futuras). Datas de início diferentes
# porque Rebarba só passou a existir como página em 29/08/2026 — Inbound/Outbound são
# rastreados desde julho.
HISTORICO_INICIO_INBOUND = (2026, 7)
HISTORICO_INICIO_OUTBOUND = (2026, 7)
HISTORICO_INICIO_REBARBA = (2026, 8)

# Domínio Pipedrive da conta — usado pra montar link direto pro negócio (ex: nas FPQs recebidas)
PIPEDRIVE_DOMAIN = 'grupostudioexp.pipedrive.com'

# Campo customizado de negócio: Valor de Caixa (Entrada + Taxa)
CF_CAIXA = 'a11287b4a40b38a06e050e24b1bbc78e91a6da53'

# Campos customizados de negócio: origem UTM (campanha/criativo de marketing)
CF_UTM_CAMPAIGN = 'ee93fbc62c1804b82721486630058f3467651cec'
CF_UTM_TERM = '1f0cdcf753543bcca8b7a39baf0805c12db7f3bb'  # criativo (UTM term); o UTM content é o conjunto/público

# Etiqueta (campo "label" nativo do Pipedrive, multi-select) que a Qualificadora usa
# pra marcar um negócio como sendo da Studio Fiscal — id 97 "Lead Studio Fiscal"
# (conferido em 11/08/2026: 162 dos 170 negócios adicionados no funil 62 em agosto
# tinham essa etiqueta; a "Studio Fiscal" sem "Lead" na frente, id 69, é usada 1x só,
# não é essa). "Negócios iniciados" (Ritmo/Metas do mês) usa essa etiqueta pra contar
# todo lead gerado pra Studio Fiscal no mês, independente de já ter dono entre os
# closers (SDR/Qualificadora inclusos) — diferente do "Negócios iniciados" por closer
# no Relatório, que continua sendo CC1 realizada OU adicionado já com o closer como dono.
LABEL_STUDIO_FISCAL = '97'

# ============= META TREINAMENTO DE DEZEMBRO (Porto Alegre) =============
# Meta do time (27/11/2026): cada closer traz 5 parceiros para o treinamento de
# franqueados de dezembro em Porto Alegre (parceria cobrando só o treinamento,
# R$ 800). O closer marca o negócio com a etiqueta "Treinamento Dez" (id 179,
# criada em 27/11/2026) quando o parceiro confirma presença; o placar no topo do
# painel e o resumo das 19h contam essa etiqueta, em qualquer funil.
LABEL_TREINAMENTO_DEZ = '179'
META_TREINAMENTO_DEZ_POR_CLOSER = 5
TREINAMENTO_DEZ_ATIVO_ATE = '2026-12-18'  # treinamento de 14 a 18/12  # depois disso o placar some do painel
# Jonatans Junior entrou em CLOSERS em 07/12/2026 (fechamentos dele agora contam
# nos números gerais), mas continua fora da meta do Treinamento Dez — o que ele
# traz é "bônus", não meta oficial dele (ele é SDR, não tem a mesma cobrança dos
# outros 4 closers). Se outro closer futuramente também não tiver essa meta,
# acrescenta o id aqui.
TREINAMENTO_DEZ_SEM_META = {24560514}

# ============= MOTIVOS DE PERDA (lista oficial do dropdown do Pipedrive) =============
# Usada só pra normalizar no painel (achado 10/12/2026: alguém fechando negócio
# perdido via API com texto livre em vez de escolher da lista — ex. "Sem retorno
# - última mensagem 26/11, sem resposta" — em vez do "Sem Retorno" oficial,
# inflando "Perdidos por motivo" com uma entrada nova por variação). O dado no
# Pipedrive continua como está; só a agregação do painel agrupa pelo prefixo.
MOTIVOS_PERDA_OFICIAIS = [
    'Parceiro de franqueado', 'Ja é parceiro', 'Sem carteira e sem dinheiro',
    'Curiosidade', 'Sem Carteira', 'Duplicidade', 'Teste',
    'Mudança de Prioridades', 'Postergou decisão', 'Concorrência escolhida',
    'Perfil Fake', 'Sem interesse', 'Sem dinheiro', 'Não esta pronto para comprar',
    'Sem perfil', 'Sem Contato', 'Sem Retorno', 'Procurando emprego',
    'Sem tempo', 'Buscando Parceria',
]

# ============= NEGÓCIOS EXCLUÍDOS =============
# deal_id que aparece com um dos 4 closers como "owner" no Pipedrive, mas que o time
# confirmou não ser fechamento real. Excluído de leads/contratos por closer e do
# consolidado.
# - 57206: negócio do Émerson, de outra equipe, mal atribuído no Pipedrive.
# - 84764, 92183: marcados "Ganho" (valor R$0) ainda em estágio inicial da
#   Qualificadora (LEAD/PRÉ-QUALIFICAÇÃO), no mesmo minuto — parece marcação em
#   massa/erro de dados, não fechamento real, confirmado com o time (03/07/2026).
# - 95176 (Nelson/Leonardo): fechado de verdade em julho (won_time 31/07), o
#   Pipedrive reabriu sozinho em 05/08 e o Leonardo deu Ganho de novo no mesmo dia
#   — já contado no arquivo congelado de julho (julho-2026.html), excluído aqui
#   pra não contar de novo como fechamento de agosto (confirmado com o time,
#   05/08/2026).
DEALS_EXCLUIDOS = {57206, 84764, 92183, 95176}

# deal_id Ganho no Pipedrive com o Mauricio (admin) como "owner", não um dos 4
# closers — fica fora do deals.xlsx (fetch por closer) e por isso não contava no
# Placar/Ganhos. Buscado à parte e somado ao deals.xlsx, sem closer_nome (não é
# fechamento de nenhum closer específico, mas entra no Ganho do time).
# - 136403 (Pedro Rovaris): licenciamento Studio Law de 2023, virado Partner pelo
#   Mauricio direto — confirmado que deve contar como Ganho do time (20/10/2026).
DEALS_GANHO_MANUAL = {136403}

# deal_id da planilha de Previsão pra desconsiderar do Placar do mês (e da própria
# tabela de Previsão) — não mexe na planilha em si, só filtra na leitura.
# - 90987 (Sandro/Émerson): venda da Studio Fiscal, mas Émerson já é da Studio Agro
#   agora — o time pediu pra não contar mais aqui na Fiscal (21/07/2026).
PREVISAO_EXCLUIDOS = {90987}

# ============= CONVERSÃO DE REFERÊNCIA (quadro do time, "conta pra cada contrato") =============
# Usado pra estimar as metas de CC1/FPQ/CC2/CC3 em cascata a partir da meta de leads,
# em vez da conversão real do mês corrente (que fica instável/ruidosa no início do mês,
# com poucos dados). Contrato enviado não está no quadro — continua sendo estimado pela
# conversão real do mês (CC3 -> Contrato enviado).
# Leads -> CC1 realizada = a mesma taxa oficial da Circular 002/2026 (Política de
# Remuneração Variável - OTE, Equipe de Expansão, vigência 01/09/2026): o SDR só valida
# 1 UP com os dois indicadores batidos ao mesmo tempo (30% leads->CC1 Agendada E 65%
# CC1 Agendada->CC1 Realizada) — mesma conta de META_AGENDAMENTO_PCT/
# META_AGENDADOR_REALIZADA_PCT acima, pra Ritmo e tabela de SDR nunca ficarem
# dessincronizados (04/10/2026, antes era um 15% solto, sem vínculo com a circular).
BENCHMARK_LEADS_PARA_CC1 = META_AGENDAMENTO_PCT * META_AGENDADOR_REALIZADA_PCT
# CC1 -> FPQ -> CC2 -> CC3: a circular não define esses indicadores (só cobre
# Qualificador/Closer/Gerente/Gestor por UP de Franquia+Caixa) — mantém o quadro
# histórico do time: 8 FPQ -> 4 CC2 -> 2 CC3 (a partir de 15 CC1 realizada).
BENCHMARK_CC1_PARA_FPQ = 8 / 15
BENCHMARK_FPQ_PARA_CC2 = 4 / 8
BENCHMARK_CC2_PARA_CC3 = 2 / 4
# CC3 -> Contrato enviado: antes era uma razão AO VIVO do mês corrente
# (contrato_enviado atual / cc3_realizada do mês), que ficava instável no início
# do mês (poucas CC3 ainda) e piorou quando Contrato enviado passou a somar os 4
# funis da Fiscal (21/10/2026) contra uma CC3 que só existe no Inbound (pipeline
# 62) — trocado por uma taxa fixa acumulada de jul+ago+set/2026, só pipeline 62
# (Contrato enviado 7+6+8=21 / CC3 Realizada 17+14+5=36), pedido do time
# (21/10/2026: "suponto que eu faça 60 CC1 esse mês e 60 mês passado, no máximo
# 30 chegariam a proposta neste mês" — a defasagem entre meses se equilibra
# acumulando vários meses em vez de olhar um mês isolado).
BENCHMARK_CC3_PARA_CONTRATO_ENVIADO = 21 / 36

# ============= META =============
# Um arquivo de metas por mês (mesmo padrão do projeto Qualificadora) — criar um novo
# metas_AAAA_MM.json todo mês com a meta de contratos daquele mês.
METAS_FILE = f'metas_{_today.year}_{_today.month:02d}.json'

# ============= PLANILHA DE PREVISÃO (Google Sheets) =============
PREVISAO_SHEET_ID = '1PJrFhbCAEkcLYeWH0MvRujkWQqpUl9AM0Nwrc2cgYcM'
PREVISAO_CSV_URL = f'https://docs.google.com/spreadsheets/d/{PREVISAO_SHEET_ID}/export?format=csv&gid=0'

# ============= SYNC AUTOMÁTICO DA PREVISÃO (grava direto na planilha, 09/09/2026) =============
# Pedido do time: quando um negócio ganha Produto + Valor + Data de fechamento
# esperada no Pipedrive, ele entra sozinho na planilha de Previsão (ver
# sync_previsao_auto_add.py) em vez de depender de alguém digitar à mão.
# Credencial: JSON de conta de serviço do Google, com permissão de Editor na
# planilha acima — local em .google_service_account.json (git-ignorado) ou via
# env var GOOGLE_SERVICE_ACCOUNT_JSON (GitHub Actions). Ver
# GOOGLE_SERVICE_ACCOUNT_SETUP.md pra como criar.
GOOGLE_SERVICE_ACCOUNT_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), '.google_service_account.json')

# Qual FUNIL (mesma coluna da planilha) cada pipeline representa — os 4
# pipelines da Fiscal que já alimentam Placar/Previsão do Inbound (ver
# build_dashboard.py, scoreboard_pipeline_ids).
FUNIL_POR_PIPELINE = {
    PIPELINE_STUDIO_FISCAL_FRANQUIA: 'INBOUND',
    PIPELINE_REBARBA_STUDIO_FISCAL: 'REBARBA',
    PIPELINE_OUTBOUND_STUDIO_FISCAL: 'OUTBOUND',
    PIPELINE_OUTBOUND_EVENTOS: 'OUTBOUND',
    PIPELINE_FENALAW_2026: 'FENALAW',
}

# ============= META OUTBOUND (definida com Adalberto, 05/10/2026) =============
# Meta inicial do time de Outbound: 10 contratos Partner + 1 Franquia por mês.
# Só alimenta o card "Contratos fechados" do Ritmo na página Outbound (a página
# continua sem "Metas do mês" geral, tem_meta=False, por não ter meta de leads).
META_CONTRATOS_OUTBOUND_FRANQUIA = 1
META_CONTRATOS_OUTBOUND_PARTNER = 10
