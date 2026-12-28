/**
 * Finanzas · receptor para Google Sheets
 *
 * Recibe de la app el estado completo y lo refleja en estas pestañas:
 *   Resumen    -> situación de hoy: activos, deuda, capital neto e índices
 *   Histórico  -> un cierre por mes (mismas columnas que la hoja «Resumen mensual» del Excel)
 *   Cuentas    -> bancos y cajas de efectivo con su saldo
 *   Bienes     -> casa, finca, vehículos, maquinaria…
 *   Préstamos  -> capital pendiente de cada préstamo
 *   Deudas     -> deudas con lo pagado y lo pendiente
 *   Cobros     -> cobros pendientes (automáticos de tus apps + los tuyos)
 *   Gastos     -> gastos del presupuesto personal
 *   _copia     -> copia completa para poder restaurar la app (oculta; no tocar)
 *   _voz       -> gastos dictados a la IA que la app todavía no ha recogido (oculta; no tocar)
 *
 * IMPORTANTE: la hoja es un espejo. La app reescribe estas pestañas en cada envío,
 * así que no escribas dentro de ellas. Para tus cálculos copia los datos a otra pestaña u otro archivo.
 *
 * Puerta para una IA (Muse, Claude…), con su propia clave CLAVE_IA (desde Finanzas 1.6.0):
 *   solo puede consultar el presupuesto de gastos (categorías, gastado y lo que queda), apuntar gastos
 *   y corregir los que ella misma apuntó. No puede borrar, ni bajar o cambiar la copia, ni ver cuentas, bienes,
 *   préstamos, deudas, cobros, cierres, notas o la nómina objetivo: el script no le pasa nada de eso (iaPresupuesto).
 *   Lo que apunta queda en «_voz» hasta que se abre la app, que lo recoge. Las consultas ya lo cuentan desde el primer momento.
 *   La clave va en la dirección (…/exec?clave=…) porque un script de Google no puede leer cabeceras.
 *   Para cortarle el paso: cambia CLAVE_IA y publica una nueva versión. La app no se entera.
 */

const CLAVE = 'CAMBIA-ESTA-CLAVE'; // debe ser idéntica a la que escribes en la app (Ajustes)
const CLAVE_IA = 'CAMBIA-ESTA-OTRA-CLAVE'; // solo para la IA: distinta de la de arriba, 16 letras y números o más. Sin cambiar, la puerta está cerrada

const PERMITIDAS = ['Resumen', 'Histórico', 'Cuentas', 'Bienes', 'Préstamos', 'Deudas', 'Cobros', 'Gastos'];
const COPIA = '_copia';
const VOZ = '_voz';

function doGet() {
  return salida({ ok: true, mensaje: 'Finanzas: receptor activo' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let bloqueado = false;
  try {
    lock.waitLock(25000);
    bloqueado = true;
    let req = null;
    try { req = JSON.parse(e.postData.contents); } catch (err) { req = null; }
    const enDireccion = (e && e.parameter) || {};
    if (enDireccion.clave !== undefined || (req && req.clave === CLAVE_IA)) return salida(puertaIA(enDireccion, req));
    if (!req || req.clave !== CLAVE) return salida({ ok: false, error: 'clave' });
    if (req.accion === 'ping') return salida({ ok: true });
    if (req.accion === 'sincronizar') return salida(sincronizar(req));
    if (req.accion === 'estado') return salida(leerEstado());
    if (req.accion === 'voz') return salida({ ok: true, gastos: leerVoz() });
    return salida({ ok: false, error: 'accion desconocida' });
  } catch (err) {
    return salida({ ok: false, error: String((err && err.message) || err) });
  } finally {
    if (bloqueado) { try { lock.releaseLock(); } catch (_) { /* nada */ } }
  }
}

function salida(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function hoja(nombre) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(nombre) || ss.insertSheet(nombre);
}

function aFecha(iso) {
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  return Utilities.parseDate(String(iso), tz, 'yyyy-MM-dd');
}

function escribirTabla(t) {
  const cab = t.cabecera;
  const filas = (t.filas || []).map(function (r) {
    const x = r.slice();
    (t.fechas || []).forEach(function (i) { if (x[i]) x[i] = aFecha(x[i]); });
    return x;
  });
  const sh = hoja(t.nombre);
  sh.clear();
  sh.getRange(1, 1, 1, cab.length).setValues([cab])
    .setFontWeight('bold').setBackground('#1f4f7a').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  if (filas.length) {
    sh.getRange(2, 1, filas.length, cab.length).setValues(filas);
    (t.formatos || []).forEach(function (f, i) { if (f) sh.getRange(2, i + 1, filas.length, 1).setNumberFormat(f); });
    const ff = t.formatosFila || {};
    Object.keys(ff).forEach(function (k) { sh.getRange(Number(k) + 2, 2).setNumberFormat(ff[k]); });
  }
  sh.autoResizeColumns(1, cab.length);
  return filas.length;
}

function sincronizar(req) {
  const tablas = (req.tablas || []).filter(function (t) { return t && PERMITIDAS.indexOf(t.nombre) > -1 && Array.isArray(t.cabecera); });
  const res = {};
  tablas.forEach(function (t) { res[t.nombre] = escribirTabla(t); });
  guardarCopia(String(req.estado || ''), new Date().toISOString());
  // La copia que acaba de entrar ya lleva estos gastos dictados: salen de la bandeja
  if (Array.isArray(req.voz) && req.voz.length) {
    const quedan = leerVoz();
    const resto = quedan.filter(function (g) { return req.voz.indexOf(marcaVoz(g)) < 0; });
    if (resto.length < quedan.length) guardarVoz(resto);
  }
  return { ok: true, filas: res, fecha: new Date().toISOString() };
}

function guardarCopia(estado, fecha) {
  const sh = hoja(COPIA);
  sh.clear();
  sh.getRange(1, 1, 1, 2).setValues([['Copia automática de Finanzas (no editar ni borrar)', fecha]]);
  const trozos = [];
  for (let i = 0; i < estado.length; i += 40000) trozos.push([estado.substr(i, 40000)]);
  if (trozos.length) {
    const rng = sh.getRange(2, 1, trozos.length, 1);
    rng.setNumberFormat('@'); // texto plano: que Sheets no interprete los trozos como números o fórmulas
    rng.setValues(trozos);
  }
  sh.hideSheet();
}

function leerEstado() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(COPIA);
  if (!sh || sh.getLastRow() < 2) return { ok: false, error: 'sin copia' };
  const n = sh.getLastRow() - 1;
  const trozos = sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); });
  const f = sh.getRange(1, 2).getValue();
  return { ok: true, estado: trozos.join(''), fecha: f instanceof Date ? f.toISOString() : String(f) };
}

/* ---------- Gastos dictados pendientes de recoger ----------
   Un gasto por fila, en JSON: { id, d: fecha, c: id de la categoría, a: importe, n: concepto, sello }.
   Si se corrige cambia el sello, y así la app sabe que tiene que volver a recogerlo. */
function marcaVoz(g) { return g.id + '|' + g.sello; }

function leerVoz() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(VOZ);
  if (!sh || sh.getLastRow() < 2) return [];
  const out = [];
  sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (f) {
    try { const g = JSON.parse(String(f[0])); if (g && g.id && g.d) out.push(g); } catch (err) { /* fila vacía o estropeada */ }
  });
  return out;
}

function guardarVoz(gastos) {
  const sh = hoja(VOZ);
  sh.clear();
  sh.getRange(1, 1, 1, 1).setValues([['Gastos dictados pendientes de que los recoja la app (no editar ni borrar)']]);
  if (gastos.length) {
    const rng = sh.getRange(2, 1, gastos.length, 1);
    rng.setNumberFormat('@');
    rng.setValues(gastos.map(function (g) { return [JSON.stringify(g)]; }));
  }
  sh.hideSheet();
}

/* ---------- Puerta para una IA: solo el presupuesto ---------- */
const IA_ID = 'ga-ia-'; // así empiezan los gastos apuntados por la IA; la app los enseña con 🎙
const IA_MAXIMO = 10000; // importes mayores, a mano en la app: por voz suele ser un número mal entendido

function iaAbierta() { return /^[A-Za-z0-9]{16,}$/.test(CLAVE_IA) && CLAVE_IA !== CLAVE; }

function puertaIA(dir, cuerpo) {
  if (!iaAbierta()) return { ok: false, error: 'La puerta para la IA está cerrada: falta poner CLAVE_IA en el script (16 letras y números o más, distinta de CLAVE)' };
  if ((dir.clave !== undefined ? dir.clave : cuerpo.clave) !== CLAVE_IA) return { ok: false, error: 'clave' };
  const req = Object.assign({}, dir, cuerpo && typeof cuerpo === 'object' ? cuerpo : {});
  const acciones = { probar: iaProbar, presupuesto: iaResumen, gastos: iaGastos, apuntar: iaApuntar, corregir: iaCorregir };
  const accion = iaLlano(req.accion);
  const hacer = Object.prototype.hasOwnProperty.call(acciones, accion) ? acciones[accion] : null; // solo las de la lista
  if (!hacer) return { ok: false, error: 'Acción desconocida. Puedes usar: probar, presupuesto, gastos, apuntar, corregir' };
  try {
    return hacer(iaPresupuesto(), req);
  } catch (err) {
    // Un fallo interno no se cuenta tal cual: su texto podría llevar trozos de la copia
    return { ok: false, error: err && err.ia ? err.message : 'Fallo del script: no se ha podido completar. Consulta «gastos» antes de repetir' };
  }
}

/** Lo ÚNICO de la copia que llega a las acciones de la IA: categorías, inicio del acumulado y gastos (con los dictados sin recoger). */
function iaPresupuesto() {
  const c = leerEstado();
  let p = null;
  try { p = JSON.parse(c.estado).presu; } catch (err) { p = null; }
  if (!p || !p.cfg || !Array.isArray(p.cfg.cats) || !p.months) throw iaError('La copia de Finanzas no se puede leer: abre la app con conexión y repite');
  const recogidos = Array.isArray(p.voz) ? p.voz : [];
  const porId = {};
  Object.keys(p.months).forEach(function (m) { p.months[m].forEach(function (g) { porId[g.id] = { id: g.id, d: g.d, c: g.c, a: Number(g.a) || 0, n: g.n || '' }; }); });
  leerVoz().forEach(function (g) { if (recogidos.indexOf(marcaVoz(g)) < 0) porId[g.id] = { id: g.id, d: g.d, c: g.c, a: g.a, n: g.n }; });
  return {
    cats: p.cfg.cats.map(function (x) { return { id: x.id, nombre: x.name, tipo: x.type, mensual: Number(x.amt) || 0 }; }),
    inicio: p.cfg.start, copia: c.fecha,
    gastos: Object.keys(porId).map(function (id) { return porId[id]; }),
  };
}

function iaError(texto) { const e = new Error(texto); e.ia = true; return e; }
function iaLlano(x) { return String(x === null || x === undefined ? '' : x).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim(); }
function iaHoy() { return Utilities.formatDate(new Date(), SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd'); }
function iaR2(n) { return Math.round((n + Number.EPSILON * Math.sign(n)) * 100) / 100; }
function iaSuma(xs, f) { return iaR2(xs.reduce(function (t, x) { return t + f(x); }, 0)); }
function iaVacio(v) { return v === undefined || v === null || v === '' || v === 'null'; }

function iaFecha(v, nombre) {
  if (iaVacio(v)) return null;
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(v));
  const d = m ? new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])) : null;
  if (!d || +m[1] < 2020 || +m[1] > 2099 || d.getUTCMonth() !== +m[2] - 1 || d.getUTCDate() !== +m[3]) throw iaError('No entiendo la ' + nombre + ' «' + v + '». Usa AAAA-MM-DD y un día que exista. Hoy es ' + iaHoy());
  return String(v);
}
function iaMes(v) {
  if (iaVacio(v)) return iaHoy().slice(0, 7);
  if (!/^20[2-9]\d-(0[1-9]|1[0-2])$/.test(String(v))) throw iaError('No entiendo el mes «' + v + '». Usa AAAA-MM. Hoy es ' + iaHoy());
  return String(v);
}
/* Admite 12.5, "12,50", "12,50 €" y "1.250,00", con la misma regla que la app: punto y tres cifras son miles. */
function iaImporte(v) {
  if (iaVacio(v)) throw iaError('Falta el importe');
  let n = v;
  if (typeof v !== 'number') {
    let s = String(v).replace(/\s|€|euros?/gi, '');
    if (/^\d{1,3}(\.\d{3})+(,\d{1,2})?$/.test(s)) s = s.replace(/\./g, '');
    n = /^\d+([.,]\d{1,2})?$/.test(s) ? Number(s.replace(',', '.')) : NaN;
  }
  if (!isFinite(n)) throw iaError('No entiendo el importe «' + v + '». Ponlo así: 12.50');
  n = iaR2(n);
  if (!(n > 0)) throw iaError('El importe tiene que ser mayor que cero');
  if (n > IA_MAXIMO) throw iaError('El importe pasa de ' + IA_MAXIMO + ' €: apúntalo a mano en la app');
  return n;
}
function iaCategoria(p, v) {
  const lista = 'Hay: ' + p.cats.map(function (x) { return x.nombre; }).join(', ');
  if (!p.cats.length) throw iaError('El presupuesto no tiene categorías: créalas antes en la app');
  if (iaVacio(v)) throw iaError('Falta la categoría. ' + lista);
  const xs = p.cats.filter(function (x) { return x.id === v || iaLlano(x.nombre) === iaLlano(v); });
  if (xs.length !== 1) throw iaError((xs.length ? 'Hay varias categorías llamadas «' + v + '». ' : 'No existe la categoría «' + v + '». ') + lista);
  return xs[0];
}
/* Una línea, 120 caracteres y sin signos delante que la hoja pudiera tomar por una fórmula. */
function iaConcepto(v) { return iaVacio(v) ? '' : String(v).replace(/\s+/g, ' ').replace(/^[\s=+@-]+/, '').trim().slice(0, 120); }
function iaDia(v) {
  const d = iaFecha(v, 'fecha') || iaHoy();
  if (d > iaHoy()) throw iaError('No se puede apuntar un gasto de un día que no ha llegado. Hoy es ' + iaHoy());
  return d;
}
function iaVer(p, g) {
  const c = p.cats.filter(function (x) { return x.id === g.c; })[0];
  return { id: g.id, fecha: g.d, importe: g.a, categoria: c ? c.nombre : 'Sin categoría', concepto: g.n, por_voz: String(g.id).indexOf(IA_ID) === 0 };
}

function iaMeses(desde, hasta) {
  const num = function (m) { return +m.slice(0, 4) * 12 + +m.slice(5, 7); };
  return num(hasta) - num(desde) + 1;
}
/** Cómo va cada categoría entre dos meses, con las mismas cuentas que la pestaña Presupuesto de la app. */
function iaCuentas(p, desde, hasta) {
  const n = iaMeses(desde, hasta);
  const gs = p.gastos.filter(function (g) { const m = g.d.slice(0, 7); return m >= desde && m <= hasta; });
  const filas = p.cats.map(function (c) { return { c: c, gastado: iaSuma(gs.filter(function (g) { return g.c === c.id; }), function (g) { return g.a; }), presupuesto: iaR2(c.mensual * n) }; });
  const ids = p.cats.map(function (c) { return c.id; });
  const sueltos = iaSuma(gs.filter(function (g) { return ids.indexOf(g.c) < 0; }), function (g) { return g.a; });
  if (sueltos > 0) filas.push({ c: { id: '', nombre: 'Sin categoría', tipo: 'Variable' }, gastado: sueltos, presupuesto: 0 });
  return filas;
}
function iaFila(f) {
  const ahorro = f.c.tipo === 'Ahorro', queda = iaR2(f.presupuesto - f.gastado);
  return { categoria: f.c.nombre, tipo: f.c.tipo, gastado: f.gastado, presupuesto: f.presupuesto, queda: queda,
    estado: ahorro ? (queda <= 0 ? 'ahorro cumplido' : 'falta por ahorrar') : (queda < 0 ? 'te pasas' : 'dentro') };
}

function iaProbar(p) {
  return { ok: true, mensaje: 'Presupuesto de Finanzas conectado', hoy: iaHoy(), categorias: p.cats.map(function (c) { return c.nombre; }), datos_de_la_app: p.copia };
}

/** Opcional: mes (AAAA-MM), categoria y acumulado (true = desde el inicio que tenga puesto la app hasta ese mes). */
function iaResumen(p, req) {
  const mes = iaMes(req.mes), acum = req.acumulado === true || ['true', 'si', '1'].indexOf(iaLlano(req.acumulado)) > -1;
  const desde = acum && p.inicio && p.inicio < mes ? p.inicio : mes;
  let filas = iaCuentas(p, desde, mes);
  const una = iaVacio(req.categoria) ? null : iaCategoria(p, req.categoria);
  if (una) filas = filas.filter(function (f) { return f.c.id === una.id; });
  const gastado = iaSuma(filas, function (f) { return f.gastado; }), presupuesto = iaSuma(filas, function (f) { return f.presupuesto; });
  const out = { ok: true, hoy: iaHoy(), desde: desde, hasta: mes, gastado: gastado, presupuesto: presupuesto, queda: iaR2(presupuesto - gastado), categorias: filas.map(iaFila), datos_de_la_app: p.copia };
  if (!una && desde === mes && mes === iaHoy().slice(0, 7)) {
    const v = filas.filter(function (f) { return f.c.tipo === 'Variable'; }), vp = iaSuma(v, function (f) { return f.presupuesto; });
    const dias = new Date(Date.UTC(+mes.slice(0, 4), +mes.slice(5, 7), 0)).getUTCDate();
    if (vp > 0) out.ritmo = { variables_gastado_pct: Math.round(iaSuma(v, function (f) { return f.gastado; }) / vp * 100), mes_transcurrido_pct: Math.round(+iaHoy().slice(8, 10) / dias * 100) };
  }
  return out;
}

/** Lista de gastos, del último al primero. Opcional: mes, o desde y hasta (AAAA-MM-DD), y categoria. Sin fechas, el mes en curso. */
function iaGastos(p, req) {
  let desde = iaFecha(req.desde, 'fecha «desde»'), hasta = iaFecha(req.hasta, 'fecha «hasta»');
  if (!desde && !hasta) { const m = iaMes(req.mes); desde = m + '-01'; hasta = m + '-31'; }
  if (!desde) desde = hasta.slice(0, 7) + '-01';
  if (!hasta) hasta = '2099-12-31';
  if (desde > hasta) throw iaError('La fecha «desde» es posterior a «hasta»');
  const una = iaVacio(req.categoria) ? null : iaCategoria(p, req.categoria);
  const xs = p.gastos.filter(function (g) { return g.d >= desde && g.d <= hasta && (!una || g.c === una.id); });
  xs.sort(function (a, b) { return a.d < b.d ? 1 : a.d > b.d ? -1 : 0; });
  const out = { ok: true, hoy: iaHoy(), total: iaSuma(xs, function (g) { return g.a; }), cuantos: xs.length, gastos: xs.slice(0, 100).map(function (g) { return iaVer(p, g); }) };
  if (xs.length > 100) out.aviso = 'Solo salen los 100 últimos; el total los cuenta todos';
  return out;
}

/* Cómo queda la categoría en el mes de ese gasto, para poder decirlo al momento. */
function iaComoQueda(p, g) {
  const m = g.d.slice(0, 7);
  return Object.assign({ mes: m }, iaFila(iaCuentas(p, m, m).filter(function (f) { return f.c.id === g.c; })[0]));
}

function iaApuntar(p, req) {
  const g = { d: iaDia(req.fecha), c: iaCategoria(p, req.categoria).id, a: iaImporte(req.importe), n: iaConcepto(req.concepto) };
  // Si la IA repite la petición (porque no le llegó la respuesta), no se duplica. Dos gastos iguales de verdad: "otro": true
  const otro = req.otro === true || ['true', 'si', '1'].indexOf(iaLlano(req.otro)) > -1;
  const igual = p.gastos.filter(function (x) { return x.d === g.d && x.c === g.c && x.a === g.a && iaLlano(x.n) === iaLlano(g.n); })[0];
  if (igual && !otro) return { ok: true, repetido: true, mensaje: 'Ese gasto ya estaba apuntado ese día: no se ha duplicado. Si es otro distinto, repite con "otro": true', gasto: iaVer(p, igual), categoria: iaComoQueda(p, igual) };
  g.id = IA_ID + Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
  g.sello = new Date().toISOString();
  guardarVoz(leerVoz().concat([g]));
  p.gastos.push(g);
  return { ok: true, mensaje: 'Apuntado', gasto: iaVer(p, g), categoria: iaComoQueda(p, g) };
}

/** Corrige un gasto que apuntó la IA. Solo cambia lo que venga: importe, categoria, fecha o concepto. */
function iaCorregir(p, req) {
  const g = p.gastos.filter(function (x) { return x.id === req.id; })[0];
  if (!g) throw iaError('No encuentro un gasto con ese id. Pide «gastos» y usa el id que salga');
  if (String(g.id).indexOf(IA_ID) !== 0) throw iaError('Ese gasto se apuntó a mano: se corrige en la app');
  const hay = ['importe', 'categoria', 'fecha', 'concepto'].filter(function (k) { return req[k] !== undefined; });
  if (!hay.length) throw iaError('No has dicho qué corregir: importe, categoria, fecha o concepto');
  if (req.importe !== undefined) g.a = iaImporte(req.importe);
  if (req.categoria !== undefined) g.c = iaCategoria(p, req.categoria).id;
  if (!iaVacio(req.fecha)) g.d = iaDia(req.fecha);
  if (req.concepto !== undefined) g.n = iaConcepto(req.concepto);
  const nuevo = { id: g.id, d: g.d, c: g.c, a: g.a, n: g.n, sello: new Date().toISOString() + Math.random().toString(36).slice(2, 5) };
  guardarVoz(leerVoz().filter(function (x) { return x.id !== g.id; }).concat([nuevo]));
  const out = { ok: true, mensaje: 'Corregido', gasto: iaVer(p, g) };
  if (p.cats.some(function (c) { return c.id === g.c; })) out.categoria = iaComoQueda(p, g);
  return out;
}
