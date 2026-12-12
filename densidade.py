"""Densidade comercial do time — gera publish/densidade.html.

Lê no Pipedrive as atividades concluídas de cada pessoa do time (CLOSERS e
AGENDADORES do config.py) nos últimos JANELA_DIAS dias e conta, por pessoa e
por dia (horário de Brasília):

- leads trabalhados: negócios diferentes que receberam um toque ou uma tarefa
  de cadência (1ª a 11ª tentativa) concluída naquele dia;
- toques efetivos: WhatsApp, ligação e follow-up concluídos;
- avanços de funil: CC1 agendada, qualificação, CC1 realizada, FPQ, CC2, COF,
  CC3/CC4 e contrato; no-show à parte;
- encerradas em lote: 10 ou mais tarefas da mesma pessoa marcadas como feitas
  no mesmo minuto. É limpeza de agenda, não contato com o lead, então não conta
  como toque nem como lead trabalhado.

Roda no GitHub Actions antes do "Build + deploy" (ver .github/workflows), que
copia publish/densidade.html para o Dash-studio-fiscal. Uma falha aqui não
trava o resto do ciclo: o passo é continue-on-error e a página anterior fica.

Teste local sem Pipedrive: python densidade.py --raw <pasta com páginas JSON da
API v2 de activities>.
"""
import base64
import collections
import datetime
import glob
import json
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request

import config

WORKDIR = os.path.dirname(os.path.abspath(__file__))
PUBLISH_DIR = os.path.join(WORKDIR, 'publish')
JANELA_DIAS = 30
BRT = datetime.timedelta(hours=3)

TOQUE = {'whatsapp', 'call', 'ligacao', 'ligar', 'follow_up'}
AVANCO = {
    'agendamento_de_cc1': 'cc1_agendada', 'agendamento_cc1___bot': 'cc1_agendada',
    'qualificacao_realizada1': 'qualificacao', 'meeting': 'cc1_realizada',
    'preencher_fpq': 'fpq_enviada', 'fpq_recebida': 'fpq_recebida',
    'cc2_realizada': 'cc2_agendada', 'cc2_realizada1': 'cc2_realizada',
    'cof_enviada': 'cof_enviada', 'agendamento_de_cc3': 'cc3', 'cc3_realizada': 'cc3',
    'agendamento_cc4': 'cc3', 'contrato_enviado': 'contrato', 'aguardando_assinatura': 'contrato',
}
NOSHOW = {'no_show_imprevisto', 'no_show_desinteresse', 'cc2_nao_realizada', 'cc4_nao_realizada'}
CAMPOS = ['leads', 'toques', 'whatsapp', 'ligacoes', 'ligacoes_atendidas', 'conversas_60s',
          'cadencia', 'lote', 'total_concluido', 'avancos', 'cc1_agendada', 'qualificacao',
          'cc1_realizada', 'fpq_enviada', 'fpq_recebida', 'cc2_agendada', 'cc2_realizada',
          'cof_enviada', 'cc3', 'contrato', 'noshow']
# Feriados nacionais em dia de semana (somem dos gráficos, como os fins de semana).
FERIADOS = {
    '2026-11-20', '2026-12-25', '2027-01-01', '2027-02-08', '2027-02-09', '2027-03-26',
    '2027-04-21', '2027-05-27', '2027-09-07', '2027-10-12', '2027-11-02', '2027-11-15',
}


def pessoas():
    """Time = closers + SDRs do config.py, sem repetir quem acumula as duas funções."""
    sdr = set(config.AGENDADOR_IDS)
    out = {}
    for p in list(config.CLOSERS) + list(config.AGENDADORES):
        if p['id'] in out:
            continue
        out[p['id']] = {'id': p['id'], 'nome': p['nome'], 'papel': 'SDR' if p['id'] in sdr else 'Closer'}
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


def busca_atividades(owner_id, desde_utc, token):
    """Todas as atividades concluídas da pessoa atualizadas desde a data (API v2, cursor)."""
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


def calcula(atividades, time_, inicio, fim):
    """Linhas pessoa × dia entre inicio (inclusive) e fim (exclusive), datas em horário de Brasília."""
    vistos = {}
    for a in atividades:
        if a.get('owner_id') in time_ and a.get('done') and a.get('marked_as_done_time'):
            vistos[a['id']] = a
    linhas = [(a, _brt(a['marked_as_done_time'])) for a in vistos.values()]
    linhas = [(a, t) for a, t in linhas if inicio <= t < fim]
    por_minuto = collections.Counter((a['owner_id'], t.strftime('%Y-%m-%d %H:%M')) for a, t in linhas)
    C = collections.defaultdict(collections.Counter)
    L = collections.defaultdict(set)
    for a, t in linhas:
        k = (a['owner_id'], t.strftime('%Y-%m-%d'))
        c, ty = C[k], a.get('type') or ''
        lote = por_minuto[(a['owner_id'], t.strftime('%Y-%m-%d %H:%M'))] >= 10
        c['total_concluido'] += 1
        if lote:
            c['lote'] += 1
        if 'tentativa' in ty:
            if not lote:
                c['cadencia'] += 1
                if a.get('deal_id'):
                    L[k].add(a['deal_id'])
        elif ty in TOQUE:
            if lote:
                continue
            c['toques'] += 1
            if a.get('deal_id'):
                L[k].add(a['deal_id'])
            if ty == 'whatsapp':
                c['whatsapp'] += 1
            else:
                c['ligacoes'] += 1
                if 'atendida às' in (a.get('subject') or ''):
                    c['ligacoes_atendidas'] += 1
                m = re.search(r'duração: (\d+):(\d+):(\d+)', a.get('note') or '')
                if m and int(m[1]) * 3600 + int(m[2]) * 60 + int(m[3]) >= 60:
                    c['conversas_60s'] += 1
        elif ty in AVANCO:
            c['avancos'] += 1
            c[AVANCO[ty]] += 1
        elif ty in NOSHOW:
            c['noshow'] += 1
    out = []
    d = inicio.date()
    while d < fim.date() or (d == fim.date() and fim.time() != datetime.time(0)):
        ds = d.isoformat()
        util = d.weekday() < 5 and ds not in FERIADOS
        for oid, p in time_.items():
            c = C[(oid, ds)]
            r = {'data': ds, 'pessoa': p['nome'], 'papel': p['papel'], 'dia_util': util}
            for f in CAMPOS:
                r[f] = c.get(f, 0)
            r['leads'] = len(L[(oid, ds)])
            out.append(r)
        d += datetime.timedelta(days=1)
    return out, len(linhas)


def render(dados):
    with open(os.path.join(WORKDIR, 'densidade_template.html'), encoding='utf-8') as f:
        html = f.read()
    js = json.dumps(dados, ensure_ascii=False).replace('</', '<\\/')
    html = html.replace('__DATA_PLACEHOLDER__', js)
    with open(os.path.join(WORKDIR, 'logo_studio_fiscal.png'), 'rb') as f:
        html = html.replace('__LOGO_DATA_URI__', 'data:image/png;base64,' + base64.b64encode(f.read()).decode('ascii'))
    os.makedirs(PUBLISH_DIR, exist_ok=True)
    caminho = os.path.join(PUBLISH_DIR, 'densidade.html')
    with open(caminho, 'w', encoding='utf-8') as f:
        f.write(html)
    return caminho


def _janela(fim):
    """Início da janela e último dia incluído (fim é exclusivo; meia-noite = dia anterior)."""
    ultimo = fim.date() if fim.time() != datetime.time(0) else fim.date() - datetime.timedelta(days=1)
    inicio = datetime.datetime.combine(ultimo - datetime.timedelta(days=JANELA_DIAS - 1), datetime.time(0))
    return inicio, ultimo


def main():
    agora = datetime.datetime.now(datetime.timezone.utc).replace(tzinfo=None) - BRT   # agora em Brasília
    fim = agora.replace(second=0, microsecond=0)
    time_ = pessoas()
    if '--raw' in sys.argv:                                        # teste local
        pasta = sys.argv[sys.argv.index('--raw') + 1]
        atividades = []
        for f in sorted(glob.glob(os.path.join(pasta, '*.json'))):
            atividades.extend(json.load(open(f, encoding='utf-8')).get('data') or [])
        if '--ate' in sys.argv:
            fim = datetime.datetime.fromisoformat(sys.argv[sys.argv.index('--ate') + 1])
        inicio, ultimo = _janela(fim)
    else:
        token = os.environ.get('PIPEDRIVE_TOKEN')
        if not token:
            raise RuntimeError('PIPEDRIVE_TOKEN não encontrado')
        inicio, ultimo = _janela(fim)
        desde = inicio + BRT - datetime.timedelta(hours=1)
        atividades = []
        for oid in time_:
            atividades.extend(busca_atividades(oid, desde, token))
    linhas, n = calcula(atividades, time_, inicio, fim)
    dados = {
        'gerado_em': fim.strftime('%Y-%m-%dT%H:%M'),
        'periodo_inicio': inicio.date().isoformat(),
        'periodo_fim': ultimo.isoformat(),
        'hoje': fim.date().isoformat(),
        'pessoas': [{'nome': p['nome'], 'papel': p['papel']} for p in time_.values()],
        'atividades_lidas': n,
        'linhas': linhas,
    }
    print(f'Densidade: {n} atividades, {len(linhas)} linhas -> {render(dados)}')


if __name__ == '__main__':
    main()
