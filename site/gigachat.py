# -*- coding: utf-8 -*-
"""GigaChat-4 / OpenAI-совместимый LLM-судья для стенда (site/gigachat.py).

Порядок конфигурации (первый непустой выигрывает):
  1) env GIGACHAT_BASE_URL / GIGACHAT_API_KEY / GIGACHAT_MODEL
  2) env LLM_BASE_URL / LLM_API_KEY / LLM_MODEL          (обратная совместимость)
  3) site/llm_config.json  {base_url|base, api_key|key, model, enabled}

Транспорт: OpenAI-совместимый POST {base}/v1/chat/completions
(периметр GigaChat говорит именно этим путём; Bearer-токен).
Заголовки: Authorization: Bearer <key>, Content-Type; опционально RqUUID (uuid4)
для периметров, которые требуют X-Request-ID/RqUID.
Никаких внешних зависимостей кроме urllib (в app.py уже есть)."""
import os, json, uuid, urllib.request, urllib.error, ssl

HERE = os.path.dirname(os.path.abspath(__file__))
CFG_PATH = os.path.join(HERE, 'llm_config.json')

ENV_MAP = (('GIGACHAT_BASE_URL', 'GIGACHAT_API_KEY', 'GIGACHAT_MODEL'),
           ('LLM_BASE_URL', 'LLM_API_KEY', 'LLM_MODEL'))


def _cfg_from_env():
    for base_k, key_k, model_k in ENV_MAP:
        base = os.environ.get(base_k, '').strip()
        if base and os.environ.get(key_k, '').strip():
            return {'base': base.rstrip('/'), 'key': os.environ[key_k].strip(),
                    'model': os.environ.get(model_k, '').strip() or 'GigaChat',
                    'enabled': True, 'source': 'env:' + base_k.split('_')[0].lower()}
    return {}


def _cfg_from_file():
    try:
        if os.path.exists(CFG_PATH):
            d = json.load(open(CFG_PATH, encoding='utf-8'))
            base = (d.get('base_url') or d.get('base') or '').strip()
            key = (d.get('api_key') or d.get('key') or '').strip()
            if base and key:
                return {'base': base.rstrip('/'), 'key': key,
                        'model': (d.get('model') or 'GigaChat').strip(),
                        'enabled': bool(d.get('enabled', True)),
                        'source': 'json'}
    except Exception:
        pass
    return {}


def resolve_config():
    c = _cfg_from_env() or _cfg_from_file()
    c.setdefault('base', ''); c.setdefault('key', ''); c.setdefault('model', 'GigaChat')
    c.setdefault('enabled', bool(c.get('base') and c.get('key')))
    c.setdefault('source', 'none')
    return c


def headers_for(cfg, rq_uuid=True):
    h = {'Authorization': 'Bearer ' + cfg.get('key', ''), 'Content-Type': 'application/json'}
    if rq_uuid:
        h['X-Request-ID'] = str(uuid.uuid4())
    return h


def chat_completions(messages, timeout=70, temperature=0.1, max_tokens=900, model=None):
    """OpenAI-совместимый вызов /v1/chat/completions (путь GigaChat). Возвращает
    content строки или None при любой ошибке (фолбэк). Без внешних зависимостей."""
    cfg = resolve_config()
    base = (cfg.get('base') or '').rstrip('/')
    if not base or not cfg.get('key') or not cfg.get('enabled'):
        return None
    model = model or cfg.get('model') or 'GigaChat'
    url = base.rstrip('/') + '/v1/chat/completions'
    body = {'model': model, 'messages': messages, 'temperature': temperature, 'max_tokens': max_tokens}
    try:
        data = json.dumps(body).encode('utf-8')
        req = urllib.request.Request(url, data=data, headers=headers_for(cfg),
                                     method='POST')
        with urllib.request.urlopen(req, timeout=timeout) as r:
            d = json.loads(r.read().decode('utf-8', 'replace'))
        msg = (d.get('choices') or [{}])[0].get('message') or {}
        return msg.get('content') if isinstance(msg, dict) else None
    except Exception as e:
        print('GIGACHAT_ERR:', base, model, type(e).__name__, str(e)[:200])
        return None


def configured():
    cfg = resolve_config()
    return {'configured': bool(cfg.get('base') and cfg.get('key') and cfg.get('enabled')),
            'base': bool(cfg.get('base')), 'model': cfg.get('model') or None,
            'transport': 'openai-chatcompletions', 'source': cfg.get('source', 'none')}