"""
VIGILANTE DE LA PLATAFORMA — E&G Energy Group
==============================================
Revisa la base todos los días a las 7 a. m. y le escribe a Andrea SOLO si
encuentra algo que hay que corregir. Si no hay nada, no manda nada.

POR QUÉ EXISTE (27-sep-2026)
Cada regla sale de un error real que se descubrió tarde, cuando ya dolía:
  · OP-2026-0112: la tubería de 4" tenía el código de producto "60", que no
    existe → al despachar no descontó nada del inventario.
  · CC-OP-2026-0112: el plan de compras desapareció de la base sin que nadie
    lo borrara a propósito.
  · OP-2026-0107 / LM2145: 31 ítems adjudicados con precio de venta $0 → el
    centro de costos mostraba $3 M vendidos contra $50 M de costo.
  · OP-2026-0054: el valor de la OP decía $298.000 y sus ítems sumaban $6,1 M.
  · OP-2026-0112: 60 m despachados y la línea quedó «pendiente».

CÓMO NO SE VUELVE PAISAJE
  · Sin hallazgos → no hay correo.
  · Lo que ya se avisó no se repite a diario: se recuerda en una sola línea
    («siguen abiertos N») y el detalle solo va para lo NUEVO. El estado vive en
    el caché de GitHub Actions (vigilante_estado.json), no en el repositorio.
  · No usa Claude: son reglas fijas contra la base. Cuesta $0.

Solo LEE la base (key publicable). No corrige nada: dice qué, dónde y qué hacer.

Prueba local sin enviar:
    TEST_OUT=1 PYTHONIOENCODING=utf-8 python scripts/vigilante.py
"""

import os
import json
import hashlib
import datetime
import urllib.request
import urllib.parse

SB_URL = os.environ.get('SUPABASE_URL', 'https://juprjevxkcitqpsnemto.supabase.co').rstrip('/')
SB_KEY = os.environ.get('SUPABASE_KEY', '') or 'sb_publishable_zZrmpmvqbz4AJCGHRHQ8Xw_8tnf5ObM'
PARA = ['andrea.bernal@eygenergygroup.com']
REMITENTE = os.environ.get('REMITENTE', 'info@eygenergygroup.com')
ESTADO = os.environ.get('VIGILANTE_ESTADO', 'vigilante_estado.json')
PLATAFORMA = 'https://cami902026-oss.github.io/plataforma-eyg/Index.html'
OP_CERRADAS = ('anulada', 'cerrada')


def sb(path):
    h = {'apikey': SB_KEY, 'Authorization': 'Bearer ' + SB_KEY, 'User-Agent': 'energy-vigilante'}
    r = urllib.request.Request(SB_URL + '/rest/v1/' + path, headers=h)
    with urllib.request.urlopen(r, timeout=60) as resp:
        t = resp.read().decode()
        return json.loads(t) if t.strip() else []


def todo(path):
    """PostgREST corta en 1.000 filas: se pagina siempre."""
    out, off = [], 0
    sep = '&' if '?' in path else '?'
    while True:
        d = sb(path + sep + 'limit=1000&offset=' + str(off)) or []
        out.extend(d)
        if len(d) < 1000 or off > 100000:
            return out
        off += 1000


def money(n):
    try:
        return '$' + format(int(round(float(n or 0))), ',d').replace(',', '.')
    except Exception:
        return '$0'


def corto(t, n=70):
    t = ' '.join(str(t or '').split())
    return t if len(t) <= n else t[:n - 1] + '…'


# ─── Reglas ──────────────────────────────────────────────────────────────────
# Cada hallazgo: (clave estable, título de la regla, texto, qué hacer)

def revisar():
    ops = todo('ops?select=id,numero,cotizacion_id,cliente,estado,valor_venta,created_at,factura,deleted&order=id')
    vivas = {o['id']: o for o in ops if (o.get('estado') or '') not in OP_CERRADAS}
    items = todo('op_items?select=id,op_id,item,descripcion,cantidad,v_unit,v_total,origen,'
                 'producto_codigo,estado,despachada,costo_unit&order=id')
    prods = {p['codigo'] for p in todo('productos?select=codigo')}
    plan = todo('plan_compras?select=cc,op_numero,costo_unit,proveedor,descripcion,cantidad')
    eventos = todo('op_eventos?select=op_id,evento,detalle,at&evento=in.(plan_generado,plan_eliminado,plan_restaurado,plan_completado)&order=id')

    H = []
    por_op = {}
    for it in items:
        por_op.setdefault(it['op_id'], []).append(it)

    for oid, o in vivas.items():
        num, its = o['numero'], por_op.get(oid, [])
        cli = corto(o.get('cliente'), 30)

        # 1) Código de producto que no existe (el caso del "60")
        for it in its:
            c = str(it.get('producto_codigo') or '').strip()
            if it.get('origen') == 'BODEGA' and c and not c.startswith('OP-') and c not in prods:
                H.append(('codigo|%s|%s' % (it['id'], c), 'Código de producto que no existe',
                          '%s (%s) · ítem %s «%s»: código «%s» no está en el inventario'
                          % (num, cli, it.get('item'), corto(it.get('descripcion'), 50), c),
                          'Al despachar NO va a descontar. Poner el código correcto en la OP.'))

        # 2) Sale de bodega pero sin producto
        for it in its:
            if it.get('origen') == 'BODEGA' and not str(it.get('producto_codigo') or '').strip() \
                    and it.get('estado') not in ('despachado',):
                H.append(('sincodigo|%s' % it['id'], 'Sale de bodega sin producto amarrado',
                          '%s (%s) · ítem %s «%s»' % (num, cli, it.get('item'), corto(it.get('descripcion'), 50)),
                          'Decir de qué código sale antes de despachar.'))

        # 3) Ítems con precio de venta $0 (lo adjudicado sin precio)
        ceros = [it for it in its if not float(it.get('v_unit') or 0) and float(it.get('cantidad') or 0) > 0]
        if ceros:
            H.append(('venta0|%s|%d' % (num, len(ceros)), 'Ítems vendidos en $0',
                      '%s (%s, %s): %d de %d ítems sin precio de venta'
                      % (num, cli, o.get('cotizacion_id') or '—', len(ceros), len(its)),
                      'El centro de costos y el margen salen falsos. Revisar la cotización / O.C. del cliente.'))

        # 4) El valor de la OP no cuadra con sus ítems
        suma = sum(float(it.get('v_total') or 0) for it in its)
        vv = float(o.get('valor_venta') or 0)
        if its and suma > 0 and abs(vv - suma) > max(1000, suma * 0.01):
            H.append(('valor|%s|%d|%d' % (num, round(vv), round(suma)), 'Valor de la OP no cuadra',
                      '%s (%s): la OP dice %s y sus ítems suman %s' % (num, cli, money(vv), money(suma)),
                      'Corregir el valor de la OP (no se recalcula solo).'))

        # 5) Despacho a medias: entregado completo pero sigue «pendiente»/«comprado».
        #    Una línea por OP (renglón por renglón era ruido).
        abiertos = [it for it in its
                    if float(it.get('cantidad') or 0) > 0
                    and float(it.get('despachada') or 0) >= float(it.get('cantidad') or 0)
                    and it.get('estado') != 'despachado']
        if abiertos:
            H.append(('desp|%s|%d' % (num, len(abiertos)), 'Ítems entregados completos pero sin cerrar',
                      '%s (%s, estado de la OP: %s): %d ítem(s) ya salieron completos y siguen «%s»'
                      % (num, cli, o.get('estado'), len(abiertos),
                         '/'.join(sorted({str(it.get('estado')) for it in abiertos}))),
                      'Marcarlos despachados: con eso la OP puede cerrar.'))
        elif o.get('estado') == 'despachada' and any(it.get('estado') != 'despachado' for it in its):
            n = sum(1 for it in its if it.get('estado') != 'despachado')
            H.append(('opdesp|%s|%d' % (num, n), 'OP «despachada» con ítems pendientes',
                      '%s (%s): %d ítem(s) no están despachados' % (num, cli, n),
                      'Ligar la remisión que falta o corregir el estado.'))

        # 6) Costo mayor que la venta (el patrón de LM1945-1)
        for it in its:
            v, c = float(it.get('v_unit') or 0), float(it.get('costo_unit') or 0)
            if v > 0 and c > v * 1.02:
                H.append(('costo|%s|%d|%d' % (it['id'], round(c), round(v)), 'Costo mayor que la venta',
                          '%s (%s) · ítem %s «%s»: costo %s vs venta %s'
                          % (num, cli, it.get('item'), corto(it.get('descripcion'), 40), money(c), money(v)),
                          'Revisar el costo del proveedor o el precio (pierde plata).'))

    # 7) Planes de compra que desaparecieron (el caso CC-OP-2026-0112)
    ccs = {r.get('cc') for r in plan}
    ult = {}
    for e in eventos:
        cc = str(e.get('detalle') or '').split(' ')[0]
        if cc.startswith('CC-'):
            ult[cc] = e
    ops_por_id = {o['id']: o for o in ops}
    for cc, e in ult.items():
        o = ops_por_id.get(e.get('op_id')) or {}
        if e.get('evento') != 'plan_eliminado' and cc not in ccs and (o.get('estado') or '') not in OP_CERRADAS:
            H.append(('plan|%s' % cc, 'Plan de compras desaparecido',
                      '%s (%s): se generó el %s y hoy no tiene ninguna línea en la base'
                      % (cc, corto(o.get('cliente'), 30), str(e.get('at') or '')[:10]),
                      'Restaurarlo desde el respaldo diario (backups/plan_compras.json).'))

    # 8) Plan de OP viva con costos de relleno o sin proveedor
    for r in plan:
        num = r.get('op_numero')
        o = next((x for x in vivas.values() if x['numero'] == num), None) if num else None
        if not o:
            continue
        c = r.get('costo_unit')
        prov = str(r.get('proveedor') or '').strip().upper()
        if (c is not None and 0 < float(c) < 200) or (not prov) or prov == 'POR DEFINIR':
            H.append(('plancosto|%s|%s|%s' % (r.get('cc'), corto(r.get('descripcion'), 40), c), 'Plan con costo o proveedor sin definir',
                      '%s · «%s» x%s: costo %s, proveedor %s'
                      % (r.get('cc'), corto(r.get('descripcion'), 45), r.get('cantidad'),
                         money(c) if c is not None else 'vacío', prov or 'vacío'),
                      'El margen del centro de costos no es real hasta corregirlo.'))

    try:
        H.extend(revisar_facturas(ops))     # si algo falla aquí, las reglas de arriba siguen saliendo
    except Exception as e:
        print('facturas: error inesperado', e)
    return H


# ─── Facturas (pedido 9-nov-2026) ────────────────────────────────────────────
# Por qué: la 729 (HIDROCASANARE) y la 731 (SKF) se facturaron el 5 y 6-nov y
# nadie las registró en Cartera ni las anotó en la cotización/OP; se notó días
# después, por casualidad. Estas reglas lo preguntan al día siguiente.
# Solo LEE cartera_facturas (nunca escribe en Cartera).
FACT_DESDE = 655          # primer número de la resolución DIAN vigente (26-sep-2026)
FACT_VENTANA = 60         # cuántos números hacia atrás desde el último se revisan huecos


def _nums_factura(texto):
    """'723' → ['723'] · '725, 726' → ['725','726'] · 'FV-2-729' → ['729'] · '' → []."""
    import re
    out = []
    for parte in re.split(r'[,;/]+', str(texto or '')):
        m = re.findall(r'\d{3,}', parte)
        if m:
            out.append(m[-1].lstrip('0') or '0')
    return out


def revisar_facturas(ops):
    H = []
    try:
        cartera = todo('cartera_facturas?select=id,numero,cliente_id,cliente_nombre,oc,fecha_facturacion,monto_antes_iva,cotizacion_id,estado&order=id')
        cots = todo('cotizaciones?select=id,cliente,estado,factura,valor_adjudicado&factura=not.is.null&deleted=eq.false&order=id')
    except Exception as e:                      # Cartera no legible → no se inventa nada
        print('facturas: no se pudo leer', e)
        return H
    if not cartera:                             # Cartera vacía (p. ej. RLS cerrada) → no marcar todo como «sin Cartera»
        print('facturas: Cartera llegó vacía, no se revisa')
        return H
    por_num = {}
    for f in cartera:
        for n in _nums_factura(f.get('numero')):
            por_num.setdefault(n, []).append(f)

    # 9) Un mismo número de factura dos veces en Cartera
    for n, fs in sorted(por_num.items(), key=lambda x: int(x[0])):
        if len(fs) > 1 and int(n) >= FACT_DESDE:
            H.append(('factdup|%s|%d' % (n, len(fs)), 'Factura repetida en Cartera',
                      'Factura %s está %d veces: %s' % (n, len(fs), ' · '.join(
                          '%s %s (%s)' % (corto(f.get('cliente_nombre'), 28), money(f.get('monto_antes_iva')), str(f.get('fecha_facturacion') or '')[:10]) for f in fs)),
                      '¿Es la misma factura dos veces o son dos facturas con el número cambiado? Dejar una sola o corregir el número.'))

    # 10) Huecos en el consecutivo: números que no están en Cartera
    #     El «último» es el mayor número que tiene vecinos (3 de los 5 anteriores existen):
    #     así un número mal digitado (p. ej. 2364) no corre la ventana ni inventa 1.600 huecos.
    numeros = sorted({int(n) for n in por_num if int(n) >= FACT_DESDE})
    tiene = set(numeros)
    ultimo = next((n for n in reversed(numeros) if sum(1 for k in range(1, 6) if n - k in tiene) >= 3), None)
    if ultimo:
        desde = max(FACT_DESDE, ultimo - FACT_VENTANA)
        for n in [n for n in range(desde, ultimo) if n not in tiene]:
            H.append(('facthueco|%d' % n, 'Factura que falta en Cartera (hueco en el consecutivo)',
                      'La factura %d no está en Cartera (hay hasta la %d)' % (n, ultimo),
                      '¿Qué pasó con esa factura? Si se anuló, anotarlo; si se hizo, registrarla en Cartera y anotarla en la cotización / OP.'))
        # 10b) Número fuera del consecutivo (casi seguro mal digitado)
        for n in numeros:
            if n > ultimo + FACT_VENTANA:
                for f in por_num[str(n)]:
                    H.append(('factfuera|%d|%s' % (n, f.get('id')), 'Número de factura fuera del consecutivo',
                              'Factura «%s» de %s (%s, %s): la última real es la %d' % (f.get('numero'), corto(f.get('cliente_nombre'), 28), str(f.get('fecha_facturacion') or '')[:10], money(f.get('monto_antes_iva')), ultimo),
                              'Revisar el número en Cartera: seguramente está mal escrito.'))

    # 11) Factura anotada en la cotización o en la OP pero que no está en Cartera
    vistos = set()
    for c in cots:
        for n in _nums_factura(c.get('factura')):
            if int(n) >= FACT_DESDE and n not in por_num and ('cot', n) not in vistos:
                vistos.add(('cot', n))
                H.append(('factsincartera|%s|%s' % (n, c['id']), 'Factura anotada en la cotización pero sin Cartera',
                          '%s (%s): dice factura %s y en Cartera no existe' % (c['id'], corto(c.get('cliente'), 28), n),
                          'Registrarla en Cartera (o corregir el número en la cotización).'))
    for o in ops:
        for n in _nums_factura(o.get('factura')):
            if int(n) >= FACT_DESDE and n not in por_num and ('op', n) not in vistos:
                vistos.add(('op', n))
                H.append(('factsincartera|%s|%s' % (n, o['numero']), 'Factura anotada en la OP pero sin Cartera',
                          '%s (%s): dice factura %s y en Cartera no existe' % (o['numero'], corto(o.get('cliente'), 28), n),
                          'Registrarla en Cartera (o corregir el número en la OP).'))

    # 12) Factura en Cartera cuya cotización no quedó «Facturada» (o quedó con otro número)
    cot_por_id = {c['id']: c for c in cots}
    cots_completas = True
    try:
        ids = sorted({str(f.get('cotizacion_id') or '').strip() for f in cartera
                      if str(f.get('cotizacion_id') or '').strip() and str(f.get('cotizacion_id') or '').strip() not in cot_por_id})
        for i in range(0, len(ids), 80):
            for c in sb('cotizaciones?select=id,cliente,estado,factura,valor_adjudicado&id=in.(%s)' % ','.join(urllib.parse.quote(x, safe='') for x in ids[i:i + 80])):
                cot_por_id[c['id']] = c
    except Exception as e:
        cots_completas = False
        print('facturas: cotizaciones de Cartera no leídas', e)
    for f in cartera:
        cid = str(f.get('cotizacion_id') or '').strip()
        nums = _nums_factura(f.get('numero'))
        if not cid or not nums or int(nums[0]) < FACT_DESDE:
            continue
        c = cot_por_id.get(cid)
        if not c:
            continue
        # Si la factura vive en una OP de esa cotización, está bien así (caso SAR: una cotización,
        # cinco OP con factura propia; anotarla en la cotización haría ver facturado lo que no lo está).
        if any(nums[0] in _nums_factura(o.get('factura')) for o in ops if o.get('cotizacion_id') == cid):
            continue
        fac_cot = _nums_factura(c.get('factura'))
        if c.get('estado') != 'Facturada' or (fac_cot and nums[0] not in fac_cot):
            H.append(('carterasincot|%s|%s' % (nums[0], cid), 'Factura en Cartera sin reflejar en la cotización',
                      'Factura %s (%s) → %s está «%s»%s' % (nums[0], corto(f.get('cliente_nombre'), 28), cid, c.get('estado'),
                                                            (' con factura %s' % c.get('factura')) if c.get('factura') else ' sin número de factura'),
                      'Marcar la cotización Facturada con ese número (y cerrar la OP si ya tiene certificados).'))
    try:
        if cots_completas:                      # sin todas las cotizaciones diría «no existe» de una que sí existe
            H.extend(cuadre_facturas(cartera, ops, cot_por_id))     # si falla, las reglas de arriba siguen saliendo
        else:
            print('facturas: cuadre no revisado (faltó leer cotizaciones)')
    except Exception as e:
        print('facturas: cuadre no revisado', e)
    return H


# ─── Cuadre facturas vs. valor de la orden (pedido 23-dic-2026) ──────────────
# Por qué: la O.C. 13553 de HIDROCASANARE se facturó en dos (760 y 782) y la 782
# quedó en Cartera sin cotización; nadie veía si las dos sumaban lo adjudicado.
# Regla: las facturas de una misma cotización deben sumar el valor de su(s) OP
# (si no tiene OP, el adjudicado de la cotización). Avisa siempre que haya
# diferencia, sobre o falte. Solo LEE.
CUADRE_TOLERANCIA = 1000      # pesos: diferencias de redondeo no se avisan


def _oc_norm(texto):
    """Todos sus dígitos, sin ceros a la izquierda: 'OC 13553' → '13553' · '5665' y 'ODC-00005665' → '5665'
    · '0092/2026' → '922026' (no solo el año: INDUMEC numera así y se confundirían sus órdenes) · 'verbal' → ''."""
    import re
    t = re.sub(r'\D', '', str(texto or '')).lstrip('0')
    return t if len(t) >= 3 else ''


def cuadre_facturas(cartera, ops, cot_por_id):
    H = []
    fila = {}                                   # número → fila de Cartera (no anulada, de la resolución vigente)
    for f in cartera:
        nums = _nums_factura(f.get('numero'))
        if len(nums) != 1 or int(nums[0]) < FACT_DESDE or 'ANUL' in str(f.get('estado') or '').upper():
            continue
        if nums[0] in fila:                     # repetida: ya la avisa la regla 9, aquí no se suma dos veces
            continue
        fila[nums[0]] = f

    ops_vivas = [o for o in ops if (o.get('estado') or '') != 'anulada' and not o.get('deleted')]
    # Cotización de cada factura: la anotada; si falta —o está escrita con un código que no existe, como la
    # 736 que decía «2153-5» sin LM—, la de otra factura del mismo cliente y la misma O.C.
    existe = set(cot_por_id) | {o['cotizacion_id'] for o in ops_vivas if o.get('cotizacion_id')}
    por_oc = {}
    for n, f in fila.items():
        oc, cid = _oc_norm(f.get('oc')), str(f.get('cotizacion_id') or '').strip()
        if oc and cid in existe:
            por_oc.setdefault((f.get('cliente_id'), oc), set()).add(cid)
    cots_de, heredada = {}, {}
    for n, f in fila.items():
        cid = str(f.get('cotizacion_id') or '').strip()
        if cid in existe:
            cots_de[n] = {cid}
            continue
        oc = _oc_norm(f.get('oc'))
        her = por_oc.get((f.get('cliente_id'), oc), set()) if oc else set()
        if len(her) == 1:                       # con una O.C. marco (varias cotizaciones) no se adivina cuál: solo se avisa
            cots_de[n], heredada[n] = set(her), oc
        H.append(('factsincot|%s|%s' % (n, cid), 'Factura en Cartera sin cotización anotada',
                  'Factura %s (%s, %s, %s, O.C. «%s»): %s%s'
                  % (n, corto(f.get('cliente_nombre'), 28), str(f.get('fecha_facturacion') or '')[:10],
                     money(f.get('monto_antes_iva')), f.get('oc') or '—',
                     ('dice cotización «%s», que no existe' % cid) if cid else 'no dice de qué cotización es',
                     (' · por la O.C. parece de %s' % ', '.join(sorted(her))) if her else ''),
                  'Anotarle la cotización en Cartera: sin eso no se puede revisar si lo facturado cuadra con lo adjudicado.'))

    # Cotizaciones y OP que ya traían una factura de la resolución anterior (antes de la 655): no se revisan,
    # porque esa factura no entra en la suma y daría un faltante que no es (caso LM2127: 654 + 675).
    viejas = set()
    for f in cartera:
        nums, cid = _nums_factura(f.get('numero')), str(f.get('cotizacion_id') or '').strip()
        if cid and nums and int(nums[0]) < FACT_DESDE and 'ANUL' not in str(f.get('estado') or '').upper():
            viejas.add(('C', cid))
    for c in cot_por_id.values():
        if any(int(n) < FACT_DESDE for n in _nums_factura(c.get('factura'))):
            viejas.add(('C', c['id']))
    for o in ops_vivas:
        if any(int(n) < FACT_DESDE for n in _nums_factura(o.get('factura'))):
            viejas.add(('C', o['cotizacion_id']) if o.get('cotizacion_id') else ('O', o['numero']))

    # Grupos: facturas y cotizaciones unidas por Cartera, por la factura anotada en la cotización y por la de la OP.
    padre = {}

    def raiz(x):
        padre.setdefault(x, x)
        while padre[x] != x:
            padre[x] = padre[padre[x]]
            x = padre[x]
        return x

    def unir(a, b):
        padre[raiz(a)] = raiz(b)

    for n, cs in cots_de.items():
        for c in cs:
            unir(('F', n), ('C', c))
    for c in cot_por_id.values():
        for n in _nums_factura(c.get('factura')):
            if n in fila:
                unir(('F', n), ('C', c['id']))
    for o in ops_vivas:
        nodo = ('C', o['cotizacion_id']) if o.get('cotizacion_id') else ('O', o['numero'])
        for n in _nums_factura(o.get('factura')):
            if n in fila:
                unir(('F', n), nodo)
    grupos = {}
    for x in list(padre):
        grupos.setdefault(raiz(x), []).append(x)

    ops_de = {}
    for o in ops_vivas:
        ops_de.setdefault(o.get('cotizacion_id') or ('O', o['numero']), []).append(o)
    # de la factura más reciente a la más vieja: lo de hoy primero
    for miembros in sorted(grupos.values(), key=lambda ms: -max([int(x[1]) for x in ms if x[0] == 'F'] or [0])):
        facts = sorted((x[1] for x in miembros if x[0] == 'F'), key=int)
        cids = sorted(x[1] for x in miembros if x[0] == 'C')
        sueltas = sorted(x[1] for x in miembros if x[0] == 'O')
        if not facts or not (cids or sueltas):
            continue
        if any(x in viejas for x in miembros):
            continue
        esperado, solo_ops, partes, sin_valor = 0.0, 0.0, [], False
        for cid in cids:
            os_ = ops_de.get(cid, [])
            if os_:
                v = sum(float(o.get('valor_venta') or 0) for o in os_)
                solo_ops += v
                partes.append('%s (%s) %s' % (cid, ', '.join(o['numero'] for o in os_), money(v)))
            else:
                c = cot_por_id.get(cid)
                v = float((c or {}).get('valor_adjudicado') or 0)
                partes.append('%s (sin OP, adjudicado) %s' % (cid, money(v)))
            sin_valor = sin_valor or v <= 0
            esperado += v
        for num in sueltas:
            v = sum(float(o.get('valor_venta') or 0) for o in ops_de.get(('O', num), []))
            partes.append('%s %s' % (num, money(v)))
            sin_valor = sin_valor or v <= 0
            esperado += v
            solo_ops += v
        if sin_valor:                           # sin valor contra qué comparar: no se inventa una diferencia
            continue
        facturado = sum(float(fila[n].get('monto_antes_iva') or 0) for n in facts)
        dif = facturado - esperado
        if abs(dif) <= CUADRE_TOLERANCIA:
            continue
        # Una OP puede traer adentro otra cotización que no tiene OP propia (caso SKF: la OP-0172 lleva
        # LM2380 + LM2370): si lo facturado cuadra con las OP solas, está bien.
        if solo_ops > 0 and abs(facturado - solo_ops) <= CUADRE_TOLERANCIA:
            continue
        cli = corto(fila[facts[0]].get('cliente_nombre'), 28)
        nota = ''.join(' · la %s no tiene cotización en Cartera (unida por la O.C. %s)' % (n, heredada[n]) for n in facts if n in heredada)
        H.append(('cuadre|%s|%s|%d|%d' % ('+'.join(facts), '+'.join(cids + sueltas), round(facturado), round(esperado)),
                  'Lo facturado no cuadra con el valor de la orden',
                  '%s · factura(s) %s = %s antes de IVA · %s%s · %s %s%s'
                  % (cli, ' + '.join('%s (%s)' % (n, money(fila[n].get('monto_antes_iva'))) for n in facts), money(facturado),
                     ' + '.join(partes), (' = %s' % money(esperado)) if len(partes) > 1 else '',
                     'se facturó de MÁS' if dif > 0 else 'FALTA por facturar', money(abs(dif)), nota),
                  'Si falta: facturar el saldo o anotar la factura que falta. Si sobra o el valor de la OP está mal, corregirlo (cotización, OP o Cartera).'))
    return H


# ─── Memoria de lo ya avisado ────────────────────────────────────────────────
def cargar_estado():
    try:
        with open(ESTADO, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return {}


def guardar_estado(st):
    with open(ESTADO, 'w', encoding='utf-8') as f:
        json.dump(st, f, ensure_ascii=False)


def clave(h):
    return hashlib.sha1(h[0].encode()).hexdigest()[:16]


def armar_html(nuevos, siguen, total):
    hoy = datetime.date.today().strftime('%d/%m/%Y')
    grupos = {}
    for h in nuevos:
        grupos.setdefault(h[1], []).append(h)
    partes = ['<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#1f2937">',
              '<h2 style="color:#1a3a8f;margin:0 0 4px">🔎 Vigilante de la plataforma · %s</h2>' % hoy,
              '<p style="margin:0 0 14px;color:#4b5563">%d cosa(s) nueva(s) para corregir%s.</p>'
              % (len(nuevos), (' · siguen abiertas %d de días anteriores' % siguen) if siguen else '')]
    for titulo, hs in grupos.items():
        partes.append('<h3 style="color:#b45309;margin:16px 0 6px">%s (%d)</h3>' % (titulo, len(hs)))
        partes.append('<p style="margin:0 0 6px;color:#6b7280;font-size:12px">Qué hacer: %s</p>' % hs[0][3])
        partes.append('<ul style="margin:0 0 6px 18px;padding:0">')
        for h in hs[:25]:
            partes.append('<li style="margin:2px 0">%s</li>' % h[2])
        if len(hs) > 25:
            partes.append('<li>… y %d más</li>' % (len(hs) - 25))
        partes.append('</ul>')
    partes.append('<p style="margin-top:18px;font-size:12px;color:#6b7280">Si no hay nada que corregir, '
                  'este correo no llega. <a href="%s">Abrir la plataforma</a></p></div>' % PLATAFORMA)
    return ''.join(partes)


def graph_token():
    d = urllib.parse.urlencode({
        'grant_type': 'client_credentials',
        'client_id': os.environ['MS_CLIENT_ID'],
        'client_secret': os.environ['MS_CLIENT_SECRET'],
        'scope': 'https://graph.microsoft.com/.default'}).encode()
    r = urllib.request.Request(
        'https://login.microsoftonline.com/' + os.environ['MS_TENANT_ID'] + '/oauth2/v2.0/token',
        data=d, method='POST')
    with urllib.request.urlopen(r) as resp:
        return json.loads(resp.read())['access_token']


def enviar(asunto, html):
    msg = {'subject': asunto, 'body': {'contentType': 'HTML', 'content': html},
           'toRecipients': [{'emailAddress': {'address': a}} for a in PARA]}
    payload = json.dumps({'message': msg, 'saveToSentItems': True}).encode()
    r = urllib.request.Request(
        'https://graph.microsoft.com/v1.0/users/' + REMITENTE + '/sendMail',
        data=payload, method='POST',
        headers={'Authorization': 'Bearer ' + graph_token(), 'Content-Type': 'application/json'})
    with urllib.request.urlopen(r) as resp:
        return resp.status


def main():
    hallazgos = revisar()
    st = cargar_estado()
    hoy = datetime.date.today().isoformat()
    actuales = {clave(h): h for h in hallazgos}
    nuevos = [h for k, h in actuales.items() if k not in st]
    siguen = len([k for k in actuales if k in st])
    # Se olvida lo que ya se corrigió; lo nuevo queda anotado con la fecha del aviso.
    st = {k: st.get(k, hoy) for k in actuales}
    print('Hallazgos: %d · nuevos: %d · siguen abiertos: %d' % (len(hallazgos), len(nuevos), siguen))
    for h in nuevos:
        print(' +', h[1], '|', h[2])
    if not nuevos:
        print('Nada nuevo: no se manda correo.')
        guardar_estado(st)
        return
    asunto = '🔎 Plataforma: %d cosa(s) nueva(s) para corregir' % len(nuevos)
    html = armar_html(nuevos, siguen, len(hallazgos))
    if os.environ.get('TEST_OUT'):
        with open('vigilante_prueba.html', 'w', encoding='utf-8') as f:
            f.write(html)
        print('TEST_OUT: correo NO enviado; vista previa en vigilante_prueba.html')
        return
    enviar(asunto, html)
    guardar_estado(st)      # solo se da por avisado si el correo salió
    print('Correo enviado a', ', '.join(PARA))


if __name__ == '__main__':
    main()
