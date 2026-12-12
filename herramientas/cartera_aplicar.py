#!/usr/bin/env python3
"""Vuelca los JSON de cartera_generar.py en CARTERA/index.html.

    python3 -I herramientas/cartera_aplicar.py \
        "CARTERA/index.html" /tmp/cartera_nuevo.html <dir_salida> \
        --corte AAAA-MM-DD --semana "semana del 23 al 27 de noviembre"

El dashboard es su propia memoria: lo que hoy está publicado pasa a ser el corte
anterior. En una corrida:
  - `anterior`        <- corte y facturas que estaban publicados
  - `historico`       <- se le agrega el agregado del corte que estaba publicado
  - `recaudoAnterior` <- los recibos que estaban publicados
  - `facturas`/`recibos` <- los del corte nuevo
Tambien escribe CARTERA/corte.txt con la fecha del corte, para poder verificar
el despliegue desde afuera.
  - `nit` y `ciu` no vienen en el Excel: se heredan por nombre de cliente de los
    cortes anteriores, y queda '' / 'Sin dato' cuando el cliente es nuevo.
No toca `empresas`, `metas` ni `notasCarga`.
"""
import argparse, json, os, re, sys

CAMPOS = ('emp','cli','nit','ciu','com','doc','num','fecha','fven',
          'val','pv','d1','d2','d3','d91','d181','d361')
# La cartera del exterior va en dólares y sin NIT ni ciudad: la pestaña
# Internacional no los usa.
CAMPOS_INTER = ('emp','cli','com','doc','num','fecha','fven',
                'val','pv','d1','d2','d3','d91','d181','d361')


def avisa(msg):
    print('AVISO: ' + msg, file=sys.stderr)


def bloque(src):
    i = src.index('const DATA = {')
    j = src.index('\n};', i)
    return i, j, src[i:j]


def js_a_json(txt):
    """El DATA es JavaScript, no JSON: `historico` trae claves sin comillas y
    cadenas con comilla simple. Esto solo se usa en arreglos de números y fechas
    ISO, nunca sobre nombres de clientes, que ya vienen en JSON válido."""
    txt = re.sub(r"'([^'\\]*)'", r'"\1"', txt)
    txt = re.sub(r'([{,]\s*)([A-Za-z_][A-Za-z0-9_]*)\s*:', r'\1"\2":', txt)
    txt = re.sub(r',(\s*[\]}])', r'\1', txt)
    return txt


def arr(blob, clave):
    m = re.search(r'\n  ' + clave + r': (\[.*?\])(?:,\n|\s*$)', blob, re.S)
    if not m:
        sys.exit('ERROR: no encontré el arreglo `%s` en el DATA del dashboard.' % clave)
    crudo = m.group(1)
    try:
        return json.loads(crudo), m
    except json.JSONDecodeError:
        pass
    try:
        return json.loads(js_a_json(crudo)), m
    except json.JSONDecodeError as e:
        sys.exit('ERROR: no pude leer el arreglo `%s` del DATA (%s). '
                 'Revísalo a mano antes de seguir.' % (clave, e))


def agregado(facturas, corte):
    """Resume un corte igual que las filas de `historico`."""
    venc = sum(f['val'] - f.get('pv', 0) for f in facturas)
    return {
        'fecha': corte,
        'total': round(sum(f['val'] for f in facturas)),
        'corriente': round(sum(f.get('pv', 0) for f in facturas)),
        'vencida': round(venc),
        'mas90': round(sum(f.get('d91', 0) + f.get('d181', 0) + f.get('d361', 0)
                           + f.get('d4', 0) for f in facturas)),
        'nClientes': len({f['cli'] for f in facturas}),
        'nFactVenc': sum(1 for f in facturas if f['val'] - f.get('pv', 0) > 0.5),
    }


def directorio(*listas):
    """cliente -> (nit, ciudad), con los datos de los cortes anteriores."""
    dr = {}
    for lista in listas:
        for f in lista:
            cli = re.sub(r'\s+', ' ', f.get('cli', '')).strip().upper()
            nit, ciu = (f.get('nit') or '').strip(), (f.get('ciu') or '').strip()
            if not cli:
                continue
            prev = dr.get(cli, ('', ''))
            dr[cli] = (nit or prev[0], ciu or prev[1])
    return dr


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('entrada'); ap.add_argument('salida'); ap.add_argument('datos')
    ap.add_argument('--corte', required=True)
    ap.add_argument('--semana', required=True)
    a = ap.parse_args()

    if not re.match(r'^\d{4}-\d{2}-\d{2}$', a.corte):
        sys.exit('ERROR: --corte debe ir como AAAA-MM-DD.')

    src = open(a.entrada, encoding='utf-8').read()
    i, j, blob = bloque(src)

    corte_viejo = re.search(r"\n  corte: '([^']+)'", blob).group(1)
    semana_vieja = re.search(r"\n  semana: '([^']+)'", blob).group(1)
    if corte_viejo == a.corte:
        sys.exit('ERROR: el dashboard ya está en el corte %s. No lo vuelvas a aplicar.'
                 % a.corte)
    if a.corte < corte_viejo:
        sys.exit('ERROR: el corte %s es anterior al publicado (%s). Revisa el insumo.'
                 % (a.corte, corte_viejo))

    fac_viejas, _ = arr(blob, 'facturas')
    rec_viejos, _ = arr(blob, 'recibos')
    hist, m_hist = arr(blob, 'historico')
    m_ant = re.search(r"\n  anterior: \{corte:'([\d-]+)', facturas: (\[.*?\])\},\n", blob, re.S)
    if not m_ant:
        sys.exit('ERROR: no encontré `anterior` en el DATA.')
    ant_viejas = json.loads(m_ant.group(2))

    fac = json.load(open(os.path.join(a.datos, 'facturas.json'), encoding='utf-8'))
    rec = json.load(open(os.path.join(a.datos, 'recibos.json'), encoding='utf-8'))
    if not fac:
        sys.exit('ERROR: facturas.json está vacío.')

    # Cartera del exterior (hoja "Cartera Exterior", en dólares) -> DATA.inter.
    # No rota a `anterior` ni al histórico: la pestaña Internacional muestra
    # solo el corte vigente, y el puente semanal es de la cartera nacional.
    p_inter = os.path.join(a.datos, 'inter.json')
    inter = None
    if os.path.exists(p_inter):
        inter = json.load(open(p_inter, encoding='utf-8'))
        inter = [{k: f[k] for k in CAMPOS_INTER} for f in inter]
    else:
        avisa('no hay inter.json en %s: dejo DATA.inter como está. Si el insumo '
              'trae hoja del exterior, vuelve a correr el generador.' % a.datos)

    # NIT y ciudad heredados
    dr = directorio(fac_viejas, ant_viejas)
    nuevos = set()
    for f in fac:
        cli = re.sub(r'\s+', ' ', f['cli']).strip().upper()
        nit, ciu = dr.get(cli, ('', ''))
        f['nit'] = nit
        f['ciu'] = ciu or 'Sin dato'
        if not nit and not ciu:
            nuevos.add(f['cli'])
    if nuevos:
        avisa('%d cliente(s) sin NIT ni ciudad en cortes anteriores (quedan en '
              '"Sin dato"): %s' % (len(nuevos), '; '.join(sorted(nuevos))))

    fac = [{k: f[k] for k in CAMPOS} for f in fac]

    # histórico: se le suma el corte que estaba publicado
    if not any(h.get('fecha') == corte_viejo for h in hist):
        hist = hist + [agregado(fac_viejas, corte_viejo)]
    else:
        avisa('el histórico ya traía el corte %s; no lo dupliqué.' % corte_viejo)

    recaudo_ant = {
        'semana': re.sub(r'^semana\s+del\s+', '', semana_vieja).strip(),
        'total': round(sum(r['valor'] for r in rec_viejos)),
        'porEmpresa': {e: round(sum(r['valor'] for r in rec_viejos if r['emp'] == e))
                       for e in sorted({r['emp'] for r in rec_viejos})},
    }

    def uno(txt, patron, nuevo, etiqueta):
        out, n = re.subn(patron, lambda _: nuevo, txt, count=1, flags=re.S)
        if n != 1:
            sys.exit('ERROR: no pude reemplazar %s (%d coincidencias).' % (etiqueta, n))
        return out

    nb = blob
    nb = uno(nb, r"\n  corte: '[^']*'", "\n  corte: '%s'" % a.corte, 'corte')
    nb = uno(nb, r"\n  semana: '[^']*'", "\n  semana: '%s'" % a.semana, 'semana')
    nb = uno(nb, r"\n  historico: \[.*?\n  \],",
             '\n  historico: [\n' + ',\n'.join(
                 '    ' + json.dumps(h, ensure_ascii=False) for h in hist) + '\n  ],',
             'historico')
    nb = uno(nb, r"\n  anterior: \{corte:'[\d-]+', facturas: \[.*?\]\},",
             "\n  anterior: {corte:'%s', facturas: %s}," % (
                 corte_viejo, json.dumps(fac_viejas, ensure_ascii=False)),
             'anterior')
    nb = uno(nb, r"\n  recibos: \[.*?\],",
             '\n  recibos: %s,' % json.dumps(rec, ensure_ascii=False), 'recibos')
    if inter is not None:
        nb = uno(nb, r"\n  inter: \[.*?\],",
                 '\n  inter: %s,' % json.dumps(inter, ensure_ascii=False), 'inter')
    nb = uno(nb, r"\n  recaudoAnterior: \{.*?\},",
             '\n  recaudoAnterior: %s,' % json.dumps(recaudo_ant, ensure_ascii=False),
             'recaudoAnterior')
    nb = uno(nb, r"\n  facturas: \[.*?\]\s*$",
             '\n  facturas: %s' % json.dumps(fac, ensure_ascii=False), 'facturas')

    with open(a.salida, 'w', encoding='utf-8') as fh:
        fh.write(src[:i] + nb + src[j:])

    # Marcador en texto plano junto al dashboard. El DATA va dentro de un
    # <script>, y las herramientas que leen la web publicada no ven los
    # scripts: sin este archivo no hay forma de comprobar que Cloudflare
    # Pages ya esté sirviendo el corte nuevo.
    marcador = os.path.join(os.path.dirname(os.path.abspath(a.entrada)), 'corte.txt')
    with open(marcador, 'w', encoding='utf-8') as fh:
        fh.write('%s\n' % a.corte)
    print('marcador: %s -> %s' % (marcador, a.corte))

    print('corte %s -> %s   facturas %d -> %d   recibos %d -> %d'
          % (corte_viejo, a.corte, len(fac_viejas), len(fac), len(rec_viejos), len(rec)))
    if inter is not None:
        inter_viejas, _ = arr(blob, 'inter')
        print('exterior (DATA.inter): %d -> %d documentos   US$%.2f'
              % (len(inter_viejas), len(inter), sum(f['val'] for f in inter)))
    print('histórico: %d cortes (último agregado: %s)' % (len(hist), hist[-1]['fecha']))
    print('recaudoAnterior: %s por %s' % (recaudo_ant['semana'], recaudo_ant['total']))
    print('escrito en %s' % a.salida)


if __name__ == '__main__':
    main()
