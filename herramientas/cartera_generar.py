#!/usr/bin/env python3
"""Lee los dos Excel de cartera (Incomelec y Suplec) y escribe los JSON que
consume cartera_aplicar.py.

    python3 -I herramientas/cartera_generar.py <incomelec.xlsx> <suplec.xlsx> <dir_salida>

Salida en <dir_salida>: facturas.json, recibos.json, meta.json
Los avisos (hoja o columna inesperada) van a stderr con el prefijo AVISO.
"""
import json, os, re, sys
from datetime import datetime, date
import openpyxl

EMPRESA = {
    'incomelec': 'INCOMELEC SAS',
    'suplec': 'INCOMELEC SERVICE GROUP SAS',
}

# cabecera del Excel -> clave del dashboard
COLS_CARTERA = {
    'nombres': 'cli', 'vendedor': 'com', 'doc': 'doc', 'num': 'num',
    'fecha': 'fecha', 'fecha vence': 'fven', 'valor total': 'val',
    'por vencer': 'pv', '1 a 30': 'd1', '31 a 60': 'd2', '61 a 90': 'd3',
    '91 a 180': 'd91', '181 a 360': 'd181', 'mas de 360': 'd361',
}
COLS_RECIBOS = {
    'nombres': 'cli', 'empresa': 'empcol', 'abona a': 'abona', 'fecha': 'fecha',
    'idcuentacontabledocumento': 'recibo', 'concepto': 'concepto',
    'movimiento': 'movimiento', 'saldos': 'saldos',
}
NUM_KEYS = ('val', 'pv', 'd1', 'd2', 'd3', 'd91', 'd181', 'd361')


def avisa(msg):
    print('AVISO: ' + msg, file=sys.stderr)


def norm(s):
    """Normaliza una cabecera: minúsculas, sin tildes, espacios colapsados."""
    if s is None:
        return ''
    s = str(s).strip().lower()
    for a, b in (('á','a'),('é','e'),('í','i'),('ó','o'),('ú','u'),('ñ','n'),('Á','a')):
        s = s.replace(a, b)
    return re.sub(r'\s+', ' ', s)


def hoja(wb, *nombres):
    """Busca una hoja por nombre normalizado; devuelve None y avisa si falta."""
    quiero = [norm(n) for n in nombres]
    for ws in wb.worksheets:
        if norm(ws.title) in quiero:
            return ws
    avisa('no encontré la hoja %s en el libro (hojas: %s)'
          % (' / '.join(nombres), ', '.join(ws.title for ws in wb.worksheets)))
    return None


def mapa_columnas(ws, esperadas, etiqueta):
    """Mapea cabecera -> índice de columna, por NOMBRE, nunca por posición."""
    idx = {}
    for c in range(1, ws.max_column + 1):
        clave = esperadas.get(norm(ws.cell(1, c).value))
        if clave and clave not in idx:
            idx[clave] = c
    faltan = set(esperadas.values()) - set(idx)
    if faltan:
        avisa('en %s faltan columnas: %s' % (etiqueta, ', '.join(sorted(faltan))))
    return idx


def fnum(v):
    if v is None or v == '':
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace('$', '').replace(' ', '').replace(',', '')
    try:
        return float(s)
    except ValueError:
        return 0.0


def fdate(v):
    if isinstance(v, (datetime, date)):
        return v.strftime('%Y-%m-%d')
    if v in (None, ''):
        return ''
    s = str(v).strip()
    m = re.match(r'^(\d{4})-(\d{2})-(\d{2})', s)
    if m:
        return m.group(0)
    for f in ('%d/%m/%Y', '%d-%m-%Y', '%m/%d/%Y'):
        try:
            return datetime.strptime(s[:10], f).strftime('%Y-%m-%d')
        except ValueError:
            pass
    avisa('no entendí la fecha %r' % (v,))
    return ''


def txt(v):
    """Recorta los extremos pero NO toca los espacios internos: el tablero
    conserva los nombres tal como vienen del Excel, dobles espacios incluidos."""
    return '' if v is None else str(v).strip()


def colapsa(v):
    return re.sub(r'\s+', ' ', txt(v))


def limpio(n):
    """True si la fila es un documento real (no subtotal ni separador)."""
    return bool(n) and not norm(n).startswith('total')


def lee_cartera(path, empresa):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = hoja(wb, 'Cartera')
    if ws is None:
        return []
    idx = mapa_columnas(ws, COLS_CARTERA, 'hoja Cartera de %s' % empresa)
    filas = []
    for r in range(2, ws.max_row + 1):
        cli = txt(ws.cell(r, idx['cli']).value) if 'cli' in idx else ''
        if not limpio(cli):
            continue
        f = {'emp': empresa, 'cli': cli, 'nit': '', 'ciu': '',
             'com': txt(ws.cell(r, idx['com']).value) if 'com' in idx else '',
             'doc': txt(ws.cell(r, idx['doc']).value) if 'doc' in idx else '',
             'num': txt(ws.cell(r, idx['num']).value) if 'num' in idx else '',
             'fecha': fdate(ws.cell(r, idx['fecha']).value) if 'fecha' in idx else '',
             'fven': fdate(ws.cell(r, idx['fven']).value) if 'fven' in idx else ''}
        for k in NUM_KEYS:
            f[k] = fnum(ws.cell(r, idx[k]).value) if k in idx else 0.0
        suma = sum(f[k] for k in ('pv','d1','d2','d3','d91','d181','d361'))
        if abs(suma - f['val']) > 1:
            avisa('%s %s: los tramos suman %.2f y Valor Total dice %.2f'
                  % (f['doc'], f['num'], suma, f['val']))
        filas.append(f)
    return filas


def lee_recibos(path, empresa):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = hoja(wb, 'Recibos')
    if ws is None:
        return []
    idx = mapa_columnas(ws, COLS_RECIBOS, 'hoja Recibos de %s' % empresa)
    out = []
    for r in range(2, ws.max_row + 1):
        cli = txt(ws.cell(r, idx['cli']).value) if 'cli' in idx else ''
        if not limpio(cli):
            continue
        emp = txt(ws.cell(r, idx['empcol']).value) if 'empcol' in idx else ''
        mov = fnum(ws.cell(r, idx['movimiento']).value) if 'movimiento' in idx else 0.0
        out.append({
            'emp': emp or empresa,
            'cli': cli,
            'fecha': fdate(ws.cell(r, idx['fecha']).value) if 'fecha' in idx else '',
            # el Excel trae "RC  - 3918" con doble espacio; el dashboard usa un espacio
            'recibo': colapsa(ws.cell(r, idx['recibo']).value) if 'recibo' in idx else '',
            'abona': txt(ws.cell(r, idx['abona']).value) if 'abona' in idx else '',
            'concepto': txt(ws.cell(r, idx['concepto']).value) if 'concepto' in idx else '',
            # el movimiento viene en negativo (crédito); el dashboard lo quiere positivo
            'valor': abs(mov),
        })
    return out


def main():
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    p_inc, p_sup, salida = sys.argv[1], sys.argv[2], sys.argv[3]
    os.makedirs(salida, exist_ok=True)

    facturas = lee_cartera(p_inc, EMPRESA['incomelec']) + lee_cartera(p_sup, EMPRESA['suplec'])
    recibos = lee_recibos(p_inc, EMPRESA['incomelec']) + lee_recibos(p_sup, EMPRESA['suplec'])
    if not facturas:
        sys.exit('ERROR: no salió ni una factura de los dos libros; no sigas.')

    with open(os.path.join(salida, 'facturas.json'), 'w', encoding='utf-8') as fh:
        json.dump(facturas, fh, ensure_ascii=False)
    with open(os.path.join(salida, 'recibos.json'), 'w', encoding='utf-8') as fh:
        json.dump(recibos, fh, ensure_ascii=False)

    total = sum(f['val'] for f in facturas)
    meta = {
        'nFacturas': len(facturas),
        'nRecibos': len(recibos),
        'total': total,
        'porVencer': sum(f['pv'] for f in facturas),
        'vencida': sum(f['val'] - f['pv'] for f in facturas),
        'mas90': sum(f['d91'] + f['d181'] + f['d361'] for f in facturas),
        'nClientes': len({f['cli'] for f in facturas}),
        'nFactVenc': sum(1 for f in facturas if f['val'] - f['pv'] > 0.5),
        'recaudo': sum(r['valor'] for r in recibos),
        'porEmpresa': {e: sum(f['val'] for f in facturas if f['emp'] == e)
                       for e in sorted({f['emp'] for f in facturas})},
        'recaudoPorEmpresa': {e: sum(r['valor'] for r in recibos if r['emp'] == e)
                              for e in sorted({r['emp'] for r in recibos})},
        'fechaRecibosMin': min((r['fecha'] for r in recibos if r['fecha']), default=''),
        'fechaRecibosMax': max((r['fecha'] for r in recibos if r['fecha']), default=''),
    }
    with open(os.path.join(salida, 'meta.json'), 'w', encoding='utf-8') as fh:
        json.dump(meta, fh, ensure_ascii=False, indent=2)

    print('facturas: %d   recibos: %d' % (len(facturas), len(recibos)))
    print('total cartera: %.2f   por vencer: %.2f   vencida: %.2f   +90: %.2f'
          % (total, meta['porVencer'], meta['vencida'], meta['mas90']))
    print('clientes: %d   facturas vencidas: %d   recaudo: %.2f'
          % (meta['nClientes'], meta['nFactVenc'], meta['recaudo']))
    print('recibos entre %s y %s' % (meta['fechaRecibosMin'], meta['fechaRecibosMax']))


if __name__ == '__main__':
    main()
