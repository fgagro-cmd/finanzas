'use strict';
/* Puerta para una IA: el Codigo.gs de verdad con una hoja simulada, solo y con la app abierta en un navegador.
   Todos los datos son inventados: el repositorio es público. */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { servidor, pagina, guardar, guardado, cerrar } = require('./comun.js');

const DIR = path.join(__dirname, '..');
const IA = 'ClaveDePrueba1234567', APP = 'principal-123', URL_GS = 'https://script.google.com/macros/s/PRUEBA/exec';
const HOY = new Intl.DateTimeFormat('en-CA', { timeZone: 'Europe/Madrid' }).format(new Date()), MES = HOY.slice(0, 7);
const mesMas = (n) => { const d = new Date(Date.UTC(+MES.slice(0, 4), +MES.slice(5) - 1 + n, 1)); return d.toISOString().slice(0, 7); };

/* Lo que la IA no debe ver lleva la palabra SECRETO o el número 987654 */
const datos = () => ({
  v: 1, creado: '2026-01-01',
  cuentas: [{ id: 'c1', nombre: 'SECRETO banco', grupo: 'personal', tipo: 'banco', saldo: 987654, fecha: '2026-06-01', color: 'azul' }],
  bienes: [{ id: 'b1', nombre: 'SECRETO bien', valor: 987654, maquinaria: false, fecha: '2026-06-01' }],
  prestamos: [{ id: 'p1', nombre: 'SECRETO préstamo', capital: 987654 }], deudas: [{ id: 'd1', fecha: '2026-06-01', quien: 'SECRETO', importe: 987654, pagos: [] }], cobros: [], auto: {}, cierres: [],
  notas: [{ id: 'n1', ts: 1, titulo: 'SECRETO nota', texto: '' }],
  presu: {
    cfg: { nomina: 987654, start: mesMas(-1), cats: [{ id: 'k1', name: 'Alimentación', type: 'Variable', amt: 300 }, { id: 'k2', name: 'Luz', type: 'Fijo', amt: 60 }, { id: 'k3', name: 'Ahorro casa', type: 'Ahorro', amt: 100 }] },
    months: { [mesMas(-1)]: [{ id: 'g0', d: mesMas(-1) + '-05', c: 'k1', a: 50, n: '' }], [MES]: [{ id: 'g1', d: MES + '-01', c: 'k1', a: 100.1, n: 'Compra' }] },
  },
  settings: { comisiones: true, lastBackup: new Date().toISOString() },
});

function montar({ estado = datos(), claveIA = IA } = {}) {
  const pest = {}; let bloqueos = 0;
  const pestana = () => {
    const c = {}; const x = new Proxy({}, { get: () => () => x });
    return {
      c, getLastRow: () => Math.max(0, ...Object.keys(c).map((k) => +k.split(',')[0])), clear: () => Object.keys(c).forEach((k) => delete c[k]), hideSheet() { this.oculta = true; }, setFrozenRows() {}, autoResizeColumns() {},
      getRange: (r, k, nr, nc) => ({
        setValues: (v) => { v.forEach((f, i) => f.forEach((y, j) => { c[(r + i) + ',' + (k + j)] = y; })); return x; },
        getValues: () => Array.from({ length: nr || 1 }, (_, i) => Array.from({ length: nc || 1 }, (_, j) => c[(r + i) + ',' + (k + j)] ?? '')),
        getValue: () => c[r + ',' + k] ?? '', setNumberFormat: () => x,
      }),
    };
  };
  const libro = { getSheetByName: (n) => pest[n] || null, insertSheet: (n) => (pest[n] = pestana()), getSpreadsheetTimeZone: () => 'Europe/Madrid' };
  const ctx = {
    SpreadsheetApp: { getActiveSpreadsheet: () => libro },
    Utilities: { parseDate: (s) => new Date(s), formatDate: (d) => new Intl.DateTimeFormat('en-CA', { timeZone: 'Europe/Madrid' }).format(d) },
    LockService: { getScriptLock: () => ({ waitLock: () => { bloqueos++; }, releaseLock: () => { bloqueos--; } }) },
    ContentService: { MimeType: { JSON: 'json' }, createTextOutput: (t) => ({ setMimeType: () => t }) },
  };
  vm.createContext(ctx);
  let g = fs.readFileSync(path.join(DIR, 'google-sheets/Codigo.gs'), 'utf8').replace("'CAMBIA-ESTA-CLAVE'", `'${APP}'`);
  if (claveIA) g = g.replace("'CAMBIA-ESTA-OTRA-CLAVE'", `'${claveIA}'`);
  vm.runInContext(g + '\nthis.doPost = doPost; this.guardarCopia = guardarCopia; this.leerEstado = leerEstado; this.leerVoz = leerVoz;', ctx);
  if (estado) ctx.guardarCopia(typeof estado === 'string' ? estado : JSON.stringify(estado), '2026-12-22T10:00:00.000Z');
  const texto = (parameter, contents) => { const r = ctx.doPost({ parameter, postData: { contents } }); assert.equal(bloqueos, 0, 'bloqueo sin soltar'); return r; };
  const crudo = (p, c) => JSON.parse(texto(p, c));
  return { pest, texto, crudo, ia: (o, k = IA) => crudo({ clave: k }, JSON.stringify(o)), app: (o) => crudo({}, JSON.stringify({ clave: APP, ...o })), est: () => JSON.parse(ctx.leerEstado().estado), voz: () => JSON.parse(JSON.stringify(ctx.leerVoz())) };
}

test('clave: solo la de la IA, y cerrada si falta, es floja o es la principal', () => {
  const m = montar();
  assert.deepEqual(m.ia({ accion: 'probar' }).categorias, ['Alimentación', 'Luz', 'Ahorro casa']);
  for (const k of ['mala', '', APP]) assert.equal(m.ia({ accion: 'probar' }, k).error, 'clave');
  assert.match(montar({ claveIA: null }).ia({ accion: 'probar' }, 'CAMBIA-ESTA-OTRA-CLAVE').error, /cerrada/);
  assert.match(montar({ claveIA: 'corta' }).ia({ accion: 'probar' }, 'corta').error, /cerrada/);
  assert.equal(m.crudo({}, JSON.stringify({ clave: IA, accion: 'probar' })).ok, true);
  assert.equal(m.crudo({ clave: IA, accion: 'probar' }, 'no es json').ok, true);
});

test('la IA no ve ni toca nada fuera del presupuesto', () => {
  const m = montar(), antes = JSON.stringify(m.est());
  for (const accion of ['estado', 'sincronizar', 'ping', 'voz', 'borrar', 'constructor', '__proto__', 'toString', '']) assert.match(m.ia({ accion, estado: '{}', tablas: [], voz: [] }).error, /desconocida/, accion);
  for (const accion of ['estado', 'sincronizar', 'voz']) assert.match(m.crudo({}, JSON.stringify({ clave: IA, accion, estado: '{}' })).error, /desconocida/);
  const vistas = [{ accion: 'probar' }, { accion: 'presupuesto' }, { accion: 'presupuesto', acumulado: true }, { accion: 'gastos' }, { accion: 'gastos', desde: '2020-01-01' }, { accion: 'apuntar', importe: 5, categoria: 'luz' }, { accion: 'apuntar' }, { accion: 'corregir', id: 'c1', importe: 1 }, { accion: 'corregir', id: 'g1', importe: 1 }];
  for (const o of vistas) assert.doesNotMatch(m.texto({ clave: IA }, JSON.stringify(o)), /SECRETO|987654|n[oó]mina/i, JSON.stringify(o));
  assert.equal(JSON.stringify(m.est()), antes); // la copia no se toca nunca
  // Copia estropeada: el error no enseña trozos de ella
  for (const roto of ['SECRETO{', '{"cuentas":"SECRETO","presu":{"cfg":{"cats":["x"]},"months":{"a":"SECRETO"}}}']) {
    const r = montar({ estado: roto }).texto({ clave: IA }, JSON.stringify({ accion: 'gastos' }));
    assert.equal(JSON.parse(r).ok, false); assert.doesNotMatch(r, /SECRETO/);
  }
});

test('presupuesto: mes, categoría y acumulado', () => {
  const m = montar(); let r = m.ia({ accion: 'presupuesto' });
  assert.deepEqual([r.gastado, r.presupuesto, r.queda], [100.1, 460, 359.9]);
  assert.deepEqual(r.categorias.map((c) => c.estado), ['dentro', 'dentro', 'falta por ahorrar']);
  assert.equal(r.ritmo.variables_gastado_pct, 33);
  r = m.ia({ accion: 'presupuesto', categoria: 'alimentacion', acumulado: true }); assert.deepEqual([r.gastado, r.presupuesto, r.desde], [150.1, 600, mesMas(-1)]);
  r = m.ia({ accion: 'presupuesto', mes: mesMas(-1) }); assert.equal(r.gastado, 50); assert.equal(r.ritmo, undefined);
  assert.match(m.ia({ accion: 'presupuesto', mes: 'enero' }).error, /AAAA-MM/);
});

test('apuntar: se cuenta al momento, no se duplica y admite dos iguales si se dice', () => {
  const m = montar(); let r = m.ia({ accion: 'apuntar', importe: '12,50 €', categoria: 'ALIMENTACION', concepto: ' =Pan  y leche ' });
  assert.equal(r.mensaje, 'Apuntado'); assert.deepEqual([r.gasto.importe, r.gasto.fecha, r.gasto.concepto, r.categoria.gastado, r.categoria.queda], [12.5, HOY, 'Pan y leche', 112.6, 187.4]);
  assert.equal(m.pest._voz.oculta, true);
  assert.equal(m.ia({ accion: 'presupuesto' }).gastado, 112.6);
  assert.equal(m.ia({ accion: 'apuntar', importe: 12.5, categoria: 'k1', concepto: 'pan y leche' }).repetido, true); assert.equal(m.voz().length, 1);
  assert.equal(m.ia({ accion: 'apuntar', importe: 12.5, categoria: 'k1', concepto: 'pan y leche', otro: true }).mensaje, 'Apuntado'); assert.equal(m.voz().length, 2);
  assert.match(m.ia({ accion: 'apuntar', importe: 300, categoria: 'Alimentación' }).categoria.estado, /pasas/);
  for (const [v, n] of [['1.250,00', 1250], ['1.250', 1250], ['3.5', 3.5], ['20 euros', 20]]) assert.equal(m.ia({ accion: 'apuntar', importe: v, categoria: 'Luz' }).gasto.importe, n, v);
});

test('apuntar: lo dudoso se rechaza explicándolo y no guarda nada', () => {
  const m = montar(), b = { accion: 'apuntar', importe: 5, categoria: 'Luz' };
  for (const [o, re] of [[{ importe: undefined }, /importe/], [{ importe: 0 }, /mayor/], [{ importe: -3 }, /mayor/], [{ importe: 'doce' }, /12.50/], [{ importe: 10001 }, /en la app/], [{ importe: true }, /No entiendo/], [{ categoria: '' }, /Hay: Alimentación, Luz/], [{ categoria: 'Ocio' }, /No existe/], [{ fecha: '2099-01-01' }, /no ha llegado/], [{ fecha: '2026-02-30' }, /exista/], [{ fecha: 'ayer' }, /Hoy es/]]) {
    const r = m.ia({ ...b, ...o }); assert.equal(r.ok, false, JSON.stringify(o)); assert.match(r.error, re);
  }
  assert.equal(m.voz().length, 0);
});

test('corregir: solo lo apuntado por la IA y solo lo que se dice', () => {
  const m = montar(), id = m.ia({ accion: 'apuntar', importe: 125, categoria: 'Luz', concepto: 'Recibo' }).gasto.id;
  const r = m.ia({ accion: 'corregir', id, importe: 12.5 }); assert.deepEqual([r.gasto.importe, r.gasto.concepto, r.gasto.categoria], [12.5, 'Recibo', 'Luz']);
  assert.equal(m.voz().length, 1);
  assert.match(m.ia({ accion: 'corregir', id: 'g1', importe: 1 }).error, /a mano/); assert.match(m.ia({ accion: 'corregir', id: 'zz', importe: 1 }).error, /No encuentro/); assert.match(m.ia({ accion: 'corregir', id }).error, /qué corregir/);
});

/* ---------- Con la app de verdad ---------- */
const LISTA = "typeof state !== 'undefined' && !!state && !!document.querySelector('#view').children.length";
async function abrir(responder) {
  const s = await servidor(DIR), p = await pagina();
  await p.route('https://script.google.com/**', async (r) => { const t = responder(r.request().postData()); return t === null ? r.abort() : r.fulfill({ status: 200, contentType: 'application/json', headers: { 'Access-Control-Allow-Origin': '*' }, body: t }); });
  await guardar(p, s.url, 'finanzas', { state: datos(), sync: { url: URL_GS, clave: APP, enabled: true, dirty: false, lastOk: null, lastError: '' } });
  await p.goto(s.url); await p.waitForFunction(LISTA);
  return { p, fin: async () => { await p.context().close(); await s.parar(); } };
}
const hasta = async (f, que) => { for (let i = 0; i < 80; i++) { if (await f()) return; await new Promise((ok) => setTimeout(ok, 100)); } assert.fail('no llegó: ' + que); };
const gastosDe = async (p) => Object.values((await guardado(p, 'finanzas', 'state')).presu.months).flat();
const volver = (p) => p.evaluate(() => { document.dispatchEvent(new Event('visibilitychange')); });

test('la app recoge lo dictado una sola vez, conserva el resto y la bandeja se vacía', async () => {
  const m = montar(), id = m.ia({ accion: 'apuntar', importe: 12.5, categoria: 'Alimentación', concepto: 'Pan' }).gasto.id;
  const { p, fin } = await abrir((c) => m.texto({}, c));
  try {
    await hasta(async () => (await gastosDe(p)).length === 3, 'el gasto en la app');
    await hasta(() => m.voz().length === 0, 'la bandeja vacía');
    const g = await guardado(p, 'finanzas', 'state'), d = datos();
    for (const k of ['cuentas', 'bienes', 'prestamos', 'deudas', 'notas']) assert.deepEqual(g[k], d[k], k);
    assert.deepEqual(g.presu.cfg, d.presu.cfg);
    assert.equal(m.est().presu.months[MES].filter((x) => x.id === id).length, 1);
    assert.equal(m.ia({ accion: 'presupuesto' }).gastado, 112.6); // la IA sigue viendo lo mismo, sin contarlo dos veces
    await p.click('.tab[data-tab="presu"]'); await p.click('#pSeg [data-v="movs"]');
    assert.match(await p.innerText(`#pMovs [data-id="${id}"]`), /Pan 🎙/);
    // Corregido por voz después de recogido: sustituye, no suma
    m.ia({ accion: 'corregir', id, importe: 21.5, fecha: mesMas(-1) + '-10' }); assert.equal(m.ia({ accion: 'presupuesto' }).gastado, 100.1);
    await volver(p);
    await hasta(async () => (await gastosDe(p)).some((x) => x.id === id && x.a === 21.5 && x.d.startsWith(mesMas(-1))), 'la corrección');
    assert.equal((await gastosDe(p)).length, 3);
    // Borrado en la app: no vuelve
    await hasta(() => m.voz().length === 0, 'la bandeja vacía otra vez');
    await p.evaluate((x) => commit((s) => { for (const k in s.presu.months) s.presu.months[k] = s.presu.months[k].filter((z) => z.id !== x); }), id);
    await volver(p); await hasta(() => m.est().presu.months[mesMas(-1)].length === 1, 'el borrado en la hoja');
    assert.equal((await gastosDe(p)).length, 2); assert.deepEqual(p.errores, []);
  } finally { await fin(); }
});

test('si se corta al enviar, no se pierde ni se duplica', async () => {
  const m = montar(); m.ia({ accion: 'apuntar', importe: 7, categoria: 'Luz' }); let corte = true;
  const { p, fin } = await abrir((c) => (corte && /"accion":"sincronizar"/.test(c) ? null : m.texto({}, c)));
  try {
    await hasta(async () => (await gastosDe(p)).length === 3, 'el gasto en la app');
    await hasta(() => p.evaluate(() => !!sync.lastError), 'el corte');
    assert.equal(m.voz().length, 1); await volver(p);
    m.ia({ accion: 'apuntar', importe: 8, categoria: 'Luz' }); corte = false; await volver(p);
    await hasta(() => m.voz().length === 0, 'la bandeja vacía');
    assert.equal((await gastosDe(p)).length, 4); assert.equal(m.ia({ accion: 'presupuesto', categoria: 'Luz' }).gastado, 15);
  } finally { await fin(); }
});

test('limpiar gastos anteriores: pide copia, borra solo esos gastos y lo dictado no vuelve', async () => {
  const m = montar(); m.ia({ accion: 'apuntar', importe: 9, categoria: 'Luz', fecha: MES + '-01' });
  const { p, fin } = await abrir((c) => m.texto({}, c));
  try {
    await p.evaluate((k) => commit((s) => { s.presu.months[k] = [{ id: 'gn', d: k + '-02', c: 'k2', a: 4, n: 'Del mes nuevo' }]; }), mesMas(1));
    await p.click('.tab[data-tab="presu"]'); await p.click('#pSeg [data-v="ajustes"]'); await p.click('#pLimpiar');
    await p.fill('#lMes', mesMas(1)); await p.dispatchEvent('#lMes', 'change');
    assert.match(await p.innerText('#lInfo'), /3 gastos/); assert.equal(await p.isDisabled('#lBorrar'), true);
    // Si se cancela al compartir, sigue sin dejar borrar
    await p.evaluate(() => { navigator.canShare = () => true; navigator.share = async () => { throw new DOMException('x', 'AbortError'); }; });
    await p.click('#lCopia'); assert.equal(await p.isDisabled('#lBorrar'), true);
    await p.evaluate(() => { navigator.canShare = () => false; });
    const [f] = await Promise.all([p.waitForEvent('download'), p.click('#lCopia')]);
    const copia = JSON.parse(fs.readFileSync(await f.path(), 'utf8')); assert.equal(Object.values(copia.state.presu.months).flat().length, 4);
    await p.click('#lBorrar'); assert.equal((await gastosDe(p)).length, 4); // la primera pulsación solo pregunta
    await p.click('#lBorrar'); await hasta(async () => (await gastosDe(p)).length === 1, 'el borrado');
    await hasta(() => m.voz().length === 0 && Object.values(m.est().presu.months).flat().length === 1, 'la hoja limpia');
    await volver(p); await new Promise((ok) => setTimeout(ok, 500));
    const g = await guardado(p, 'finanzas', 'state'), d = datos();
    assert.deepEqual(Object.values(g.presu.months).flat().map((x) => x.id), ['gn']);
    assert.equal(g.presu.cfg.start, mesMas(1)); assert.deepEqual(g.presu.cfg.cats, d.presu.cfg.cats); assert.equal(g.presu.cfg.nomina, d.presu.cfg.nomina);
    for (const k of ['cuentas', 'bienes', 'prestamos', 'deudas', 'cobros', 'cierres', 'notas']) assert.deepEqual(g[k], copia.state[k], k);
    assert.equal(m.ia({ accion: 'presupuesto' }).gastado, 0); assert.deepEqual(p.errores, []);
  } finally { await fin(); }
});

test('con el script anterior la app sigue enviando como antes', async () => {
  const m = montar(); let viejas = 0;
  const { p, fin } = await abrir((c) => (/"accion":"voz"/.test(c) ? (viejas++, '{"ok":false,"error":"accion desconocida"}') : m.texto({}, c)));
  try {
    await hasta(() => viejas > 0, 'la pregunta por la bandeja');
    await p.evaluate(() => commit((s) => { s.notas[0].titulo = 'Cambiada'; }));
    await hasta(() => m.est().notas[0].titulo === 'Cambiada', 'el envío');
    assert.equal(await p.evaluate(() => sync.lastError), ''); assert.deepEqual(p.errores, []);
  } finally { await fin(); }
});

test.after(cerrar);
