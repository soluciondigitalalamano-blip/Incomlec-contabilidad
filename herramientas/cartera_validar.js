#!/usr/bin/env node
/* Valida CARTERA/index.html antes de publicar.
 *
 *   node herramientas/cartera_validar.js /tmp/cartera_nuevo.html [AAAA-MM-DD]
 *
 * Si pasa, termina con "Todas las validaciones pasaron" y código 0.
 * Cualquier ERROR deja código 1: ahí no se publica, no se envía correo y no se
 * toca la Bitácora. Los AVISOS no detienen la publicación, pero hay que leerlos.
 */
const fs = require('fs');

const archivo = process.argv[2];
const corteEsperado = process.argv[3] || null;
if (!archivo) { console.error('Uso: cartera_validar.js <html> [corte]'); process.exit(1); }

const errores = [], avisos = [];
const err = m => errores.push(m);
const avi = m => avisos.push(m);

const src = fs.readFileSync(archivo, 'utf8');
const ini = src.indexOf('const DATA = {');
const fin = src.indexOf('\n};', ini);
if (ini < 0 || fin < 0) { console.error('ERROR: no encontré el objeto DATA.'); process.exit(1); }
const bloque = src.slice(ini, fin + 3);

/* 1. el DATA tiene que seguir siendo JavaScript válido */
let DATA;
try {
  DATA = new Function(bloque + '\nreturn DATA;')();
} catch (e) {
  console.error('ERROR: el DATA quedó con JavaScript inválido: ' + e.message);
  process.exit(1);
}
if (/\b(undefined|NaN|Infinity)\b/.test(bloque.replace(/'[^']*'/g, ''))) {
  err('el DATA contiene undefined, NaN o Infinity');
}

/* 2. corte y semana */
if (!/^\d{4}-\d{2}-\d{2}$/.test(DATA.corte || '')) err('corte mal formado: ' + DATA.corte);
if (corteEsperado && DATA.corte !== corteEsperado) {
  err('el corte del archivo (' + DATA.corte + ') no es el esperado (' + corteEsperado + ')');
}
if (!DATA.semana || !/^semana del /i.test(DATA.semana)) {
  avi('semana con formato inusual: ' + DATA.semana);
}
if (/20\d\d/.test(DATA.semana || '')) {
  err('semana no debe traer el año: el dashboard ya le agrega " de 2026" (' + DATA.semana + ')');
}

/* 3. facturas */
const CAMPOS = ['emp','cli','nit','ciu','com','doc','num','fecha','fven',
                'val','pv','d1','d2','d3','d91','d181','d361'];
const TRAMOS = ['pv','d1','d2','d3','d91','d181','d361'];
const fac = DATA.facturas || [];
if (fac.length === 0) err('no hay facturas');
let descuadres = 0, sinCiudad = 0, sinNit = 0;
fac.forEach((f, n) => {
  CAMPOS.forEach(k => { if (!(k in f)) err('factura ' + n + ' (' + f.num + ') sin campo ' + k); });
  TRAMOS.concat('val').forEach(k => {
    if (typeof f[k] !== 'number' || !isFinite(f[k])) err('factura ' + f.num + ': ' + k + ' no es número');
    if (f[k] < 0) avi('factura ' + f.num + ': ' + k + ' es negativo (' + f[k] + ')');
  });
  const suma = TRAMOS.reduce((a, k) => a + (f[k] || 0), 0);
  if (Math.abs(suma - f.val) > 1) { descuadres++;
    if (descuadres <= 5) err('factura ' + f.num + ': tramos suman ' + suma.toFixed(2) + ' y val dice ' + f.val.toFixed(2)); }
  if (!f.fecha) err('factura ' + f.num + ' sin fecha');
  if (!f.ciu || f.ciu === 'Sin dato') sinCiudad++;
  if (!f.nit) sinNit++;
});
if (descuadres > 5) err('en total ' + descuadres + ' facturas descuadradas');
if (sinCiudad) avi(sinCiudad + ' de ' + fac.length + ' facturas sin ciudad ("Sin dato")');
if (sinNit) avi(sinNit + ' de ' + fac.length + ' facturas sin NIT');

const empresasValidas = Object.keys(DATA.empresas || {});
const empresasRaras = [...new Set(fac.map(f => f.emp))].filter(e => !empresasValidas.includes(e));
if (empresasRaras.length) err('empresas que no están en DATA.empresas: ' + empresasRaras.join(' | '));

/* 3b. cartera del exterior (DATA.inter, en dólares, sin nit ni ciu) */
const CAMPOS_INT = ['emp','cli','com','doc','num','fecha','fven',
                    'val','pv','d1','d2','d3','d91','d181','d361'];
const inter = DATA.inter || [];
if (!Array.isArray(inter)) err('DATA.inter no es un arreglo');
if (inter.length === 0) avi('no hay cartera del exterior: la pestaña Internacional queda vacía');
let descInt = 0;
inter.forEach((f, n) => {
  CAMPOS_INT.forEach(k => { if (!(k in f)) err('inter ' + n + ' (' + f.num + ') sin campo ' + k); });
  TRAMOS.concat('val').forEach(k => {
    if (typeof f[k] !== 'number' || !isFinite(f[k])) err('inter ' + f.num + ': ' + k + ' no es número');
    if (f[k] < 0) avi('inter ' + f.num + ': ' + k + ' es negativo (' + f[k] + ')');
  });
  const suma = TRAMOS.reduce((a, k) => a + (f[k] || 0), 0);
  if (Math.abs(suma - f.val) > 1) { descInt++;
    if (descInt <= 5) err('inter ' + f.num + ': tramos suman ' + suma.toFixed(2) + ' y val dice ' + f.val.toFixed(2)); }
  if (!f.fecha) err('inter ' + f.num + ' sin fecha');
});
if (descInt > 5) err('en total ' + descInt + ' documentos del exterior descuadrados');
const empIntRaras = [...new Set(inter.map(f => f.emp))].filter(e => !Object.keys(DATA.empresas || {}).includes(e));
if (empIntRaras.length) err('empresas del exterior que no están en DATA.empresas: ' + empIntRaras.join(' | '));
/* la cartera del exterior va en dólares: si aparece un valor del tamaño de los
 * pesos es que se colaron filas de la hoja nacional en DATA.inter */
const interGrande = inter.filter(f => f.val > 5e6);
if (interGrande.length) {
  err(interGrande.length + ' documento(s) del exterior con valor mayor a 5.000.000: ' +
      'parecen pesos, no dólares (' + interGrande.slice(0, 3).map(f => f.num + '=' + f.val).join(', ') + ')');
}
/* y ningún documento puede estar en las dos carteras a la vez */
const claveNal = new Set(fac.map(f => f.emp + '|' + f.doc + '|' + f.num));
const dobles = inter.filter(f => claveNal.has(f.emp + '|' + f.doc + '|' + f.num));
if (dobles.length) {
  err(dobles.length + ' documento(s) están en la cartera nacional y en la del exterior: ' +
      dobles.slice(0, 3).map(f => f.num).join(', '));
}

/* 4. recibos */
const rec = DATA.recibos || [];
if (rec.length === 0) avi('la semana no trae ningún recibo de caja');
rec.forEach(r => {
  if (typeof r.valor !== 'number' || !isFinite(r.valor)) err('recibo ' + r.recibo + ': valor no es número');
  else if (r.valor <= 0) err('recibo ' + r.recibo + ': valor debe ser positivo (' + r.valor + ')');
  if (!r.fecha) err('recibo ' + r.recibo + ' sin fecha');
});

/* 5. corte anterior e histórico */
const ant = DATA.anterior || {};
if (!ant.corte) err('falta anterior.corte');
if (ant.corte === DATA.corte) err('anterior.corte es igual al corte actual: el puente semanal saldría en cero');
if (ant.corte >= DATA.corte) err('anterior.corte (' + ant.corte + ') no es anterior al corte (' + DATA.corte + ')');
if (!(ant.facturas || []).length) err('anterior.facturas está vacío');

const hist = DATA.historico || [];
const fechasHist = hist.map(h => h.fecha);
if (new Set(fechasHist).size !== fechasHist.length) err('hay cortes repetidos en historico');
for (let n = 1; n < fechasHist.length; n++) {
  if (fechasHist[n] <= fechasHist[n - 1]) err('historico desordenado en ' + fechasHist[n]);
}
if (!fechasHist.includes(ant.corte)) err('el histórico no incluye el corte anterior (' + ant.corte + ')');
if (fechasHist.includes(DATA.corte)) err('el corte actual no debe estar en historico');
hist.forEach(h => ['total','corriente','vencida','mas90','nClientes','nFactVenc'].forEach(k => {
  if (typeof h[k] !== 'number' || !isFinite(h[k])) err('historico ' + h.fecha + ': ' + k + ' no es número');
}));

/* 6. totales y variación */
const total = fac.reduce((a, f) => a + f.val, 0);
const porVencer = fac.reduce((a, f) => a + f.pv, 0);
const vencida = total - porVencer;
const mas90 = fac.reduce((a, f) => a + f.d91 + f.d181 + f.d361, 0);
const recaudo = rec.reduce((a, r) => a + r.valor, 0);
const ultimo = hist[hist.length - 1];
if (ultimo && ultimo.total > 0) {
  const var_ = (total - ultimo.total) / ultimo.total * 100;
  if (Math.abs(var_) > 50) {
    avi('la cartera total cambió ' + var_.toFixed(1) + '% frente al corte ' + ultimo.fecha +
        ' (' + ultimo.total.toLocaleString('es-CO') + ' -> ' + Math.round(total).toLocaleString('es-CO') +
        '). Revisa que el Excel traiga el mismo alcance antes de publicar.');
  }
}

const cop = n => '$' + Math.round(n).toLocaleString('es-CO');
console.log('Corte:            ' + DATA.corte + '  (' + DATA.semana + ')');
console.log('Corte anterior:   ' + ant.corte + '   histórico: ' + hist.length + ' cortes');
console.log('Facturas:         ' + fac.length + '   clientes: ' + new Set(fac.map(f => f.cli)).size +
            '   vencidas: ' + fac.filter(f => f.val - f.pv > 0.5).length);
console.log('Cartera total:    ' + cop(total));
console.log('  por vencer:     ' + cop(porVencer));
console.log('  vencida:        ' + cop(vencida) + '  (' + (vencida / total * 100).toFixed(1) + '%)');
console.log('  más de 90 días: ' + cop(mas90) + '  (' + (mas90 / total * 100).toFixed(1) + '%)');
console.log('Recibos:          ' + rec.length + '   recaudo: ' + cop(recaudo));
const usd = n => 'US$' + n.toLocaleString('es-CO', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const totInt = inter.reduce((a, f) => a + f.val, 0);
const vencInt = totInt - inter.reduce((a, f) => a + f.pv, 0);
const recExt = rec.filter(r => r.ext);
console.log('Exterior:         ' + inter.length + ' documentos   ' + usd(totInt) +
            '   vencida: ' + usd(vencInt) +
            '   clientes: ' + new Set(inter.map(f => f.cli)).size);
console.log('  recibos ext:    ' + recExt.length + '   ' + cop(recExt.reduce((a, r) => a + r.valor, 0)) +
            ' (en pesos, dentro del recaudo)');
Object.entries(fac.reduce((a, f) => (a[f.emp] = (a[f.emp] || 0) + f.val, a), {}))
  .forEach(([e, v]) => console.log('  ' + e + ': ' + cop(v)));

avisos.forEach(m => console.log('AVISO: ' + m));
if (errores.length) {
  errores.forEach(m => console.error('ERROR: ' + m));
  console.error('\n' + errores.length + ' error(es): NO publiques, NO envíes el correo.');
  process.exit(1);
}
console.log('\nTodas las validaciones pasaron');
