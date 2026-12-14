"""
Dados restritos do painel (escada de OTE, parceiros e 1-1), guardados só no Cloudflare.

Lê no Pipedrive os negócios ganhos em 2026 pelos closers e grava o resultado na
área de dados fechada do site (Cloudflare KV, chave "ganhos"). Nada disso vai para
o GitHub: o repositório é público. A página equipe.html do painel só entrega esses
dados depois de conferir a senha do Resumo executivo (functions/_middleware.js no
Dash-studio-fiscal), e é ela que aplica as regras da escada, também guardadas só lá.

Precisa dos secrets CF_KV_TOKEN, CF_ACCOUNT_ID e CF_KV_NAMESPACE_ID. Sem eles, sai
sem fazer nada. Não imprime nenhum dado de negócio no log (o log do Actions é público).
"""
import json, os, sys, time, urllib.error, urllib.parse, urllib.request
from datetime import datetime, timezone

import config
import restrito_dias

PD_TOKEN = os.environ.get('PIPEDRIVE_TOKEN')
CF_TOKEN = os.environ.get('CF_KV_TOKEN')
CF_CONTA = os.environ.get('CF_ACCOUNT_ID')
CF_NS = os.environ.get('CF_KV_NAMESPACE_ID')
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


def main():
    if not (PD_TOKEN and CF_TOKEN and CF_CONTA and CF_NS):
        print('Dados restritos: secrets do Cloudflare ainda não configurados, nada a fazer.')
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
    print('Escada e parceiros gravados no Cloudflare.')
    # 1-1: números por pessoa e dia (recalcula os últimos dias e mantém o resto)
    try:
        dias = restrito_dias.gera(PD_TOKEN, ganhos, kv_get('dias'))
    except Exception as e:
        print(f'1-1: não foi possível calcular agora ({type(e).__name__}).')
        sys.exit(1)
    if not kv_put('dias', dias):
        sys.exit(1)
    print('1-1 gravado no Cloudflare.')


def _kv_url(chave):
    return f'https://api.cloudflare.com/client/v4/accounts/{CF_CONTA}/storage/kv/namespaces/{CF_NS}/values/{chave}'


def kv_get(chave):
    req = urllib.request.Request(_kv_url(chave), headers={'Authorization': f'Bearer {CF_TOKEN}'})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            return json.loads(r.read())
    except urllib.error.HTTPError as e:
        if e.code == 404:
            return None
        print(f'Dados restritos: o Cloudflare recusou a leitura de {chave} (HTTP {e.code}).')
        return None
    except Exception:
        return None


def kv_put(chave, valor):
    req = urllib.request.Request(_kv_url(chave), data=json.dumps(valor, ensure_ascii=False).encode('utf-8'), method='PUT',
                                 headers={'Authorization': f'Bearer {CF_TOKEN}', 'Content-Type': 'application/json'})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            ok = json.loads(r.read()).get('success')
    except urllib.error.HTTPError as e:
        print(f'Dados restritos: o Cloudflare recusou a gravação de {chave} (HTTP {e.code}).')
        return False
    if not ok:
        print(f'Dados restritos: o Cloudflare não confirmou a gravação de {chave}.')
    return bool(ok)


if __name__ == '__main__':
    main()
