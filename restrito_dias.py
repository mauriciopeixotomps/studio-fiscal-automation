"""
Números do 1-1 por pessoa e por dia (2026), para a página restrita do painel.

Usado por restrito.py, que grava o resultado no Cloudflare KV (chave "dias"),
nunca no GitHub. Mesmas regras da densidade comercial (densidade.py): horário de
Brasília pela hora em que a atividade foi concluída, e 10 ou mais tarefas da mesma
pessoa concluídas no mesmo minuto contam como conclusão em lote (fora dos contatos).

Para não reler o ano inteiro a cada 30 minutos, recalcula só os últimos JANELA dias
e mantém os dias anteriores que já estavam guardados.
"""
import collections
import datetime
import json
import re
import time
import urllib.error
import urllib.parse
import urllib.request

import config

BRT = datetime.timedelta(hours=3)
INICIO_ANO = datetime.date(2026, 1, 1)
JANELA = 45
TOQUE = {'whatsapp', 'call', 'ligacao', 'ligar', 'follow_up'}
AGENDAMENTO = {'agendamento_de_cc1', 'agendamento_cc1___bot'}
NOSHOW_CC1 = {'no_show_imprevisto', 'no_show_desinteresse', 'cc1_nao_realizada'}
CONTA_TIPO = {
    'confirmar_reuniao': 'confirmacoes', 'qualificacao_realizada1': 'qualificacoes', 'meeting': 'cc1_realizada',
    'preencher_fpq': 'fpq_enviada', 'cc2_realizada1': 'cc2_realizada', 'cof_enviada': 'cof_enviada',
    'cc3_realizada': 'cc3_realizada', 'contrato_enviado': 'contrato_enviado',
}
FERIADOS = {'2026-01-01', '2026-02-16', '2026-02-17', '2026-04-03', '2026-04-21', '2026-05-01', '2026-06-04',
            '2026-09-07', '2026-10-12', '2026-11-02', '2026-11-20', '2026-12-25', '2027-01-01'}
CAMPOS = ['leads_trabalhados', 'contatos', 'tentativas', 'em_lote', 'ligacoes', 'atendidas', 'conversas', 'leads_novos',
          'cc1_agendadas', 'confirmacoes', 'qualificacoes', 'agend_maduros', 'agend_realizados', 'agend_noshow',
          'cc1_realizada', 'no_show', 'fpq_enviada', 'fpq_recebida', 'cc2_realizada', 'cof_enviada', 'cc3_realizada',
          'contrato_enviado', 'contratos_franquia', 'valor_franquia', 'outros_ganhos']


def pessoas():
    sdr = set(config.AGENDADOR_IDS)
    outbound = {27575273}  # João Pedro Severo, closer de outbound
    out = {}
    for p in list(config.AGENDADORES) + list(config.CLOSERS):
        if p['id'] in out:
            continue
        if p['id'] in sdr:
            funcao, grupo = 'SDR', 'SDR'
        else:
            funcao, grupo = ('Closer outbound' if p['id'] in outbound else 'Closer inbound'), 'Closers'
        out[p['id']] = {'id': p['id'], 'pessoa': p['nome'], 'funcao': funcao, 'grupo': grupo}
    return out


def _get(url):
    for tentativa in range(10):
        try:
            with urllib.request.urlopen(url, timeout=120) as r:
                return json.loads(r.read())
        except urllib.error.HTTPError as e:
            if e.code == 429:
                time.sleep(15 * (tentativa + 1))
            elif tentativa == 9:
                raise
            else:
                time.sleep(3)
        except Exception:
            if tentativa == 9:
                raise
            time.sleep(3)
    raise RuntimeError('Pipedrive não respondeu')


def atividades(owner_id, desde_utc, token):
    params = {'owner_id': owner_id, 'done': 'true', 'limit': 500,
              'updated_since': desde_utc.strftime('%Y-%m-%dT%H:%M:%SZ'), 'api_token': token}
    out = []
    while True:
        body = _get('https://api.pipedrive.com/api/v2/activities?' + urllib.parse.urlencode(params))
        out.extend(body.get('data') or [])
        cursor = (body.get('additional_data') or {}).get('next_cursor')
        if not cursor:
            return out
        params['cursor'] = cursor


def _brt(ts):
    ts = ts.replace('Z', '').replace('T', ' ')[:19]
    return datetime.datetime.strptime(ts, '%Y-%m-%d %H:%M:%S') - BRT


def calcula(acts, time_, ganhos, inicio, hoje):
    """Linhas pessoa × dia de inicio até hoje (datas de Brasília)."""
    vistos = {}
    for a in acts:
        if a.get('owner_id') in time_ and a.get('done') and a.get('marked_as_done_time'):
            vistos[a['id']] = a
    linhas = [(a, _brt(a['marked_as_done_time'])) for a in vistos.values()]
    por_minuto = collections.Counter((a['owner_id'], t.strftime('%Y-%m-%d %H:%M')) for a, t in linhas)
    # reuniões e no-shows por negócio, de qualquer pessoa do time, para ver o que virou CC1
    cc1_por_deal = collections.defaultdict(list)
    ns_por_deal = collections.defaultdict(list)
    for a, t in linhas:
        if a.get('deal_id') and a.get('type') == 'meeting':
            cc1_por_deal[a['deal_id']].append(t.date())
        if a.get('deal_id') and a.get('type') in NOSHOW_CC1:
            ns_por_deal[a['deal_id']].append(t.date())
    C = collections.defaultdict(collections.Counter)
    leads = collections.defaultdict(set)
    novos = collections.defaultdict(set)
    fpq = collections.defaultdict(set)
    ativo = set()
    for a, t in linhas:
        d = t.date()
        if d < inicio or d > hoje:
            continue
        k = (a['owner_id'], d.isoformat())
        c, ty = C[k], a.get('type') or ''
        lote = por_minuto[(a['owner_id'], t.strftime('%Y-%m-%d %H:%M'))] >= 10
        if lote:
            c['em_lote'] += 1
        if ty == '1o_tentativa_de_contato' and a.get('deal_id'):
            novos[k].add(a['deal_id'])
        if 'tentativa' in ty or ty in TOQUE:
            if lote:
                continue
            c['contatos'] += 1
            ativo.add(k)
            if 'tentativa' in ty:
                c['tentativas'] += 1
            if a.get('deal_id'):
                leads[k].add(a['deal_id'])
            if ty in TOQUE and ty != 'whatsapp' and ty != 'follow_up':
                c['ligacoes'] += 1
                if 'atendida às' in (a.get('subject') or ''):
                    c['atendidas'] += 1
                m = re.search(r'duração: (\d+):(\d+):(\d+)', a.get('note') or '')
                if m and int(m[1]) * 3600 + int(m[2]) * 60 + int(m[3]) >= 60:
                    c['conversas'] += 1
        elif ty in AGENDAMENTO:
            c['cc1_agendadas'] += 1
            ativo.add(k)
            if a.get('deal_id') and d <= hoje - datetime.timedelta(days=14):
                c['agend_maduros'] += 1
                ate = d + datetime.timedelta(days=30)
                if any(d <= x <= ate for x in cc1_por_deal.get(a['deal_id'], [])):
                    c['agend_realizados'] += 1
                elif any(d <= x <= ate for x in ns_por_deal.get(a['deal_id'], [])):
                    c['agend_noshow'] += 1
        elif ty in NOSHOW_CC1:
            c['no_show'] += 1
        elif ty == 'fpq_recebida':
            if a.get('deal_id'):
                fpq[k].add(a['deal_id'])
            ativo.add(k)
        elif ty in CONTA_TIPO:
            c[CONTA_TIPO[ty]] += 1
            ativo.add(k)
    min_franquia = 10000
    for g in ganhos:
        if g['closer_id'] not in time_ or not (inicio.isoformat() <= g['ganho'] <= hoje.isoformat()):
            continue
        k = (g['closer_id'], g['ganho'])
        if g['valor'] >= min_franquia and not re.search('parceria', g['titulo'], re.I):
            C[k]['contratos_franquia'] += 1
            C[k]['valor_franquia'] += g['valor']
        else:
            C[k]['outros_ganhos'] += 1
    out = []
    d = inicio
    while d <= hoje:
        ds = d.isoformat()
        util = d.weekday() < 5 and ds not in FERIADOS
        for oid, p in time_.items():
            k = (oid, ds)
            c = C[k]
            r = {'pessoa': p['pessoa'], 'data': ds, 'dia_util': util, 'ativo': k in ativo}
            for f in CAMPOS:
                r[f] = c.get(f, 0)
            r['leads_trabalhados'] = len(leads[k])
            r['leads_novos'] = len(novos[k])
            r['fpq_recebida'] = len(fpq[k])
            out.append(r)
        d += datetime.timedelta(days=1)
    return out


def gera(token, ganhos, anterior):
    """Devolve {'pessoas': [...], 'linhas': [...]} juntando o que já estava guardado com os últimos dias."""
    agora = datetime.datetime.now(datetime.timezone.utc).replace(tzinfo=None) - BRT
    hoje = agora.date()
    time_ = pessoas()
    linhas_antigas = (anterior or {}).get('linhas') or []
    nomes = {p['pessoa'] for p in time_.values()}
    tem_historico = any(r.get('data') == INICIO_ANO.isoformat() for r in linhas_antigas)
    inicio = max(INICIO_ANO, hoje - datetime.timedelta(days=JANELA)) if tem_historico else INICIO_ANO
    # lê a partir de 30 dias antes, para achar as CC1 de agendamentos do começo da janela
    desde_utc = datetime.datetime.combine(max(INICIO_ANO, inicio) - datetime.timedelta(days=30), datetime.time(0)) + BRT
    acts = []
    for oid in time_:
        acts.extend(atividades(oid, desde_utc, token))
    novas = calcula(acts, time_, ganhos, inicio, hoje)
    corte = inicio.isoformat()
    linhas = [r for r in linhas_antigas if r.get('data', '') < corte and r.get('pessoa') in nomes] + novas
    linhas.sort(key=lambda r: (r['data'], r['pessoa']))
    primeiro = {}
    for r in linhas:
        if r['ativo'] and r['pessoa'] not in primeiro:
            primeiro[r['pessoa']] = r['data']
    pessoas_ = []
    for p in time_.values():
        pessoas_.append({'pessoa': p['pessoa'], 'funcao': p['funcao'], 'grupo': p['grupo'], 'desde': primeiro.get(p['pessoa'])})
    return {'gerado_em': agora.strftime('%Y-%m-%dT%H:%M'), 'hoje': hoje.isoformat(), 'pessoas': pessoas_, 'linhas': linhas}
