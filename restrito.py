"""
Dados restritos do painel (escada de OTE, parceiros e 1-1), guardados só no Cloudflare.

Lê no Pipedrive os negócios ganhos em 2026 pelos closers e grava o resultado na
área de dados fechada do site (Cloudflare KV, chave "ganhos"). Nada disso vai para
o GitHub: o repositório é público. A página equipe.html do painel só entrega esses
dados depois de conferir a senha do Resumo executivo (functions/_middleware.js no
Dash-studio-fiscal), e é ela que aplica as regras da escada, também guardadas só lá.

Grava pela porta do robô no próprio site (functions/api/robo no Dash-studio-fiscal), que
confere o token OIDC que o GitHub emite para esta execução: nenhuma senha ou token fica
guardado. Precisa de "permissions: id-token: write" no workflow. Não imprime nenhum dado de
negócio no log (o log do Actions é público).
"""
import json, os, sys, time, urllib.error, urllib.parse, urllib.request
from datetime import datetime, timezone

import config
import restrito_dias

PD_TOKEN = os.environ.get('PIPEDRIVE_TOKEN')
SITE = 'https://dash-studio-fiscal.pages.dev/api/robo/'
PUBLICO = 'dash-studio-fiscal-restrito'
# O Cloudflare recusa (403) o agente padrão do urllib; um nome próprio passa.
UA = 'studio-fiscal-automation/1.0 (+github actions)'
DESDE = '2026-01-01'


def pd_get(endpoint, params):
    params = dict(params, api_token=PD_TOKEN, limit=500)
    out, start = [], 0
    while True:
        params['start'] = start
        url = f'https://api.pipedrive.com/v1/{endpoint}?{urllib.parse.urlencode(params)}'
        for tentativa in range(8):
            try:
                with urllib.request.urlopen(url, timeout=120) as r:
                    corpo = json.loads(r.read())
                break
            except urllib.error.HTTPError as e:
                if e.code == 429 and tentativa < 7:
                    time.sleep(15 * (tentativa + 1))
                    continue
                raise
        out.extend(corpo.get('data') or [])
        pag = (corpo.get('additional_data') or {}).get('pagination') or {}
        if not pag.get('more_items_in_collection'):
            return out
        start = pag.get('next_start', start + 500)


def dia_local(won_time):
    # won_time vem em UTC; o dia que conta é o de Brasília (UTC-3)
    if not won_time:
        return None
    t = datetime.strptime(won_time[:19], '%Y-%m-%d %H:%M:%S').replace(tzinfo=timezone.utc)
    return datetime.fromtimestamp(t.timestamp() - 3 * 3600, tz=timezone.utc).strftime('%Y-%m-%d')


def _num(v):
    try:
        return float(v or 0)
    except (TypeError, ValueError):
        return 0.0


def main():
    if not (PD_TOKEN and os.environ.get('ACTIONS_ID_TOKEN_REQUEST_URL')):
        print('Dados restritos: sem token do Pipedrive ou sem permissão id-token, nada a fazer.')
        return
    ganhos = []
    for c in config.CLOSERS:
        for d in pd_get('deals', {'user_id': c['id'], 'status': 'won'}):
            dia = dia_local(d.get('won_time'))
            if not dia or dia < DESDE:
                continue
            owner = d.get('user_id') or {}
            owner_id = owner.get('id') if isinstance(owner, dict) else owner
            if owner_id != c['id']:
                continue
            labels = [int(x) for x in str(d.get('label') or '').split(',') if x.strip().isdigit()]
            ganhos.append({
                'id': d['id'], 'titulo': d.get('title') or '', 'pessoa': d.get('person_name') or '',
                'closer_id': c['id'], 'valor': float(d.get('value') or 0), 'ganho': dia,
                'caixa': _num(d.get(config.CF_CAIXA)),
                'pipeline_id': d.get('pipeline_id'), 'labels': labels,
            })
    dados = {
        'gerado_em': datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ'),
        'closers': [{'id': c['id'], 'nome': c['nome']} for c in config.CLOSERS],
        'pipeline_parceiros': config.PIPELINE_STUDIO_FISCAL_FRANQUIA,
        'ganhos': ganhos,
    }
    if not kv_put('ganhos', dados):
        sys.exit(1)
    print('Escada e parceiros gravados na área restrita.')
    # 1-1: números por pessoa e dia (recalcula os últimos dias e mantém o resto)
    try:
        dias = restrito_dias.gera(PD_TOKEN, ganhos, kv_get('dias'))
    except Exception as e:
        print(f'1-1: não foi possível calcular agora ({type(e).__name__}).')
        sys.exit(1)
    if not kv_put('dias', dias):
        sys.exit(1)
    print('1-1 gravado na área restrita.')


def _oidc():
    url = os.environ['ACTIONS_ID_TOKEN_REQUEST_URL'] + '&audience=' + PUBLICO
    req = urllib.request.Request(url, headers={'Authorization': 'bearer ' + os.environ['ACTIONS_ID_TOKEN_REQUEST_TOKEN']})
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.loads(r.read())['value']


def _erro(e, acao, chave):
    if e.code == 503:
        print('Dados restritos: a área de dados ainda não foi ligada ao site no Cloudflare.')
    else:
        try:
            corpo = e.read()[:80].decode('utf-8', 'replace').replace('\n', ' ')
        except Exception:
            corpo = ''
        print(f'Dados restritos: o site recusou a {acao} de {chave} (HTTP {e.code}). {corpo}')


def kv_get(chave):
    req = urllib.request.Request(SITE + 'ler?chave=' + chave, headers={'Authorization': 'Bearer ' + _oidc(), 'User-Agent': UA})
    try:
        with urllib.request.urlopen(req, timeout=120) as r:
            return json.loads(r.read())
    except urllib.error.HTTPError as e:
        _erro(e, 'leitura', chave)
        return None
    except Exception:
        return None


def kv_put(chave, valor):
    corpo = json.dumps({'chave': chave, 'valor': valor}, ensure_ascii=False).encode('utf-8')
    req = urllib.request.Request(SITE + 'gravar', data=corpo, method='POST',
                                 headers={'Authorization': 'Bearer ' + _oidc(), 'Content-Type': 'application/json', 'User-Agent': UA})
    try:
        with urllib.request.urlopen(req, timeout=120) as r:
            ok = json.loads(r.read()).get('ok')
    except urllib.error.HTTPError as e:
        _erro(e, 'gravação', chave)
        return False
    except Exception as e:
        print(f'Dados restritos: não foi possível falar com o site ({type(e).__name__}).')
        return False
    return bool(ok)


if __name__ == '__main__':
    main()
