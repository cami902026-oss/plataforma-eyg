# -*- coding: utf-8 -*-
"""Copia de las facturas de venta de Siigo para el botón «🧾 Siigo» de Cartera (v399, 21-dic-2026).

Pedido de Andrea: que la plataforma traiga de Siigo las facturas y las relacione con Cartera, la cotización y la remisión.
La plataforma es una página estática y no puede guardar la clave de Siigo, así que este robot (GitHub Actions, cada
15 minutos en horario de oficina) LEE Siigo y deja un resumen en Supabase: cartera_config, clave «siigo_facturas».
La plataforma solo lee ese resumen. Este robot NO escribe nada en Siigo ni toca facturas, clientes o notas de Cartera.

Secretos: SIIGO_USERNAME y SIIGO_ACCESS_KEY (Siigo Nube > credenciales de API). Opcionales: SIIGO_DIAS (60), SUPABASE_URL, SUPABASE_KEY.
El repositorio es público: aquí NO se imprime ningún dato de facturas ni de clientes, solo conteos.
Uso local: python scripts/siigo_sync.py [--seco]   (--seco no escribe en Supabase)
"""
import os, sys, json, time, datetime, urllib.request, urllib.error

SB_URL = (os.environ.get('SUPABASE_URL', '') or 'https://juprjevxkcitqpsnemto.supabase.co').rstrip('/')
SB_KEY = os.environ.get('SUPABASE_KEY', '') or 'sb_publishable_zZrmpmvqbz4AJCGHRHQ8Xw_8tnf5ObM'
DIAS = int(os.environ.get('SIIGO_DIAS', '60') or 60)
API = 'https://api.siigo.com'
PARTNER = 'EnergyPlataforma'
CLAVE = 'siigo_facturas'
SECO = '--seco' in sys.argv[1:]


def _http(url, body=None, headers=None, method=None, intentos=3):
    data = json.dumps(body, ensure_ascii=False).encode('utf-8') if body is not None else None
    for i in range(intentos):
        req = urllib.request.Request(url, data=data, headers=headers or {}, method=method or ('POST' if data is not None else 'GET'))
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                t = r.read().decode('utf-8')
                return r.status, (json.loads(t) if t else None)
        except urllib.error.HTTPError as e:
            if e.code in (429, 500, 502, 503, 504) and i < intentos - 1:
                time.sleep(5 * (i + 1)); continue
            # Sin cuerpo en el mensaje: puede traer datos y el log es público.
            raise SystemExit('HTTP %s en %s' % (e.code, url.split('?')[0]))
        except (urllib.error.URLError, TimeoutError):
            if i < intentos - 1:
                time.sleep(5 * (i + 1)); continue
            raise SystemExit('Sin conexión con %s' % url.split('?')[0])


def siigo_token():
    u0, k0 = os.environ.get('SIIGO_USERNAME', ''), os.environ.get('SIIGO_ACCESS_KEY', '')
    # Al pegar un secreto es fácil dejarle comillas, una coma o un salto de línea: se limpian.
    u, k = u0.strip().strip('"\',').strip(), k0.strip().strip('"\',').strip()
    # Solo la FORMA de lo recibido (nunca el contenido), para saber qué secreto quedó mal pegado.
    print('Secretos: usuario de %d caracteres (%s arroba%s) · clave de %d caracteres (%s en =%s)' % (
        len(u), 'con' if '@' in u else 'SIN', ', venía con comillas o espacios' if u != u0 else '',
        len(k), 'termina' if k.endswith('=') else 'NO termina', ', venía con comillas o espacios' if k != k0 else ''))
    if not u or not k:
        raise SystemExit('Faltan los secretos SIIGO_USERNAME y SIIGO_ACCESS_KEY')
    try:
        st, r = _http(API + '/auth', {'username': u, 'access_key': k}, {'Content-Type': 'application/json', 'Partner-Id': PARTNER})
    except SystemExit as e:
        raise SystemExit('%s · usuario de %d caracteres (%s arroba) · clave de %d caracteres (%s en =)' % (
            e.code, len(u), 'con' if '@' in u else 'SIN', len(k), 'termina' if k.endswith('=') else 'NO termina'))
    if not r or not r.get('access_token'):
        raise SystemExit('Siigo no entregó token')
    return r['access_token']


def siigo_facturas(tok, desde, hasta):
    out, pag = [], 1
    while True:
        st, r = _http('%s/v1/invoices?created_start=%s&created_end=%s&page=%d&page_size=100' % (API, desde, hasta, pag),
                      headers={'Authorization': 'Bearer ' + tok, 'Partner-Id': PARTNER, 'Content-Type': 'application/json'})
        res = (r or {}).get('results') or []
        out.extend(res)
        total = ((r or {}).get('pagination') or {}).get('total_results') or 0
        # Sin total en la respuesta se sigue hasta una página incompleta (no cortar en 100 a ciegas).
        if not res or (total and len(out) >= total) or (not total and len(res) < 100) or pag >= 50:
            return out
        pag += 1


def r2(n):
    return round(float(n or 0) + 0.0, 2)


def resumir(f):
    """Una factura de Siigo en pocas letras. base = total del renglón − IVA + retenciones (aguanta descuentos)."""
    base = iva = rf = 0.0
    otros = {}
    for it in f.get('items') or []:
        t = float(it.get('total') or 0)
        for tx in it.get('taxes') or []:
            tipo, v = str(tx.get('type') or ''), float(tx.get('value') or 0)
            if tipo == 'IVA':
                iva += v; t -= v
            elif tipo == 'Retefuente':
                rf += v; t += v
            else:                                   # ReteIVA, ReteICA, impoconsumo…: se informan aparte
                otros[tipo or 'Otro'] = r2(otros.get(tipo or 'Otro', 0) + v)
                t += v if tipo.lower().startswith('rete') else -v
        base += t
    pagos = f.get('payments') or []
    venc = max([str(p.get('due_date') or '') for p in pagos] or [''])
    return {
        'n': f.get('number'), 'pre': f.get('prefix') or '', 'nom': f.get('name') or '', 'f': str(f.get('date') or '')[:10],
        'nit': str((f.get('customer') or {}).get('identification') or ''), 'tot': r2(f.get('total')), 'bal': r2(f.get('balance')),
        'base': r2(base), 'iva': r2(iva), 'rf': r2(rf), 'otros': otros, 'venc': venc[:10],
        'fp': ', '.join(sorted({str(p.get('name') or '') for p in pagos if p.get('name')})),
        'obs': str(f.get('observations') or '')[:300], 'ni': len(f.get('items') or []),
        'dian': str((f.get('stamp') or {}).get('status') or ''), 'mail': str((f.get('mail') or {}).get('status') or ''),
        'creada': str((f.get('metadata') or {}).get('created') or '')[:19],
    }


def sb(method, path, body=None):
    h = {'apikey': SB_KEY, 'Authorization': 'Bearer ' + SB_KEY, 'Content-Type': 'application/json', 'Prefer': 'return=representation'}
    return _http(SB_URL + '/rest/v1/' + path, body, h, method)[1]


def main():
    hoy = datetime.datetime.now(datetime.timezone.utc).date()
    desde, hasta = (hoy - datetime.timedelta(days=DIAS)).isoformat(), (hoy + datetime.timedelta(days=2)).isoformat()
    fs = [resumir(f) for f in siigo_facturas(siigo_token(), desde, hasta)]
    fs = [f for f in fs if isinstance(f['n'], int) and f['n'] > 0]
    fs.sort(key=lambda f: (f['f'], f['n']), reverse=True)
    if not fs:
        # Sesenta días sin una sola factura no es normal: no se pisa la copia buena con una vacía.
        raise SystemExit('Siigo devolvió 0 facturas: no se actualiza la copia')
    valor = {'at': datetime.datetime.now(datetime.timezone.utc).isoformat(), 'desde': desde, 'hasta': hasta, 'n': len(fs), 'facturas': fs}
    peso = len(json.dumps(valor, ensure_ascii=False).encode('utf-8'))
    print('Siigo: %d facturas entre %s y %s · copia de %d KB' % (len(fs), desde, hasta, peso // 1024))
    if SECO:
        print('Modo seco: no se escribió en Supabase.'); return
    ya = sb('GET', 'cartera_config?clave=eq.%s&select=clave' % CLAVE)
    if ya:
        r = sb('PATCH', 'cartera_config?clave=eq.%s' % CLAVE, {'valor': valor, 'actualizado_en': valor['at']})
    else:
        r = sb('POST', 'cartera_config', [{'clave': CLAVE, 'valor': valor}])
    if not r:
        raise SystemExit('Supabase no confirmó la escritura de la copia')
    print('Copia guardada en cartera_config/%s' % CLAVE)


if __name__ == '__main__':
    try:
        main()
    except SystemExit as e:
        # El motivo queda como anotación de la corrida (visible sin abrir el log). Los mensajes de este
        # script solo llevan el código HTTP y la ruta, nunca datos ni claves.
        if e.code not in (None, 0):
            print('::error title=Copia de Siigo::%s' % str(e.code).replace('\n', ' ')[:200])
        raise
