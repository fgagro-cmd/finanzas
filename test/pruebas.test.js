'use strict';
/* Pruebas de Finanzas: que abre, que abre sin conexión, que se actualiza entera y que conserva los datos.
   Se pasan antes de cada subida: node --test --test-reporter=spec test/*.test.js
   Todos los datos son inventados: el repositorio es público. */
const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const { servidor, pagina, guardar, guardado, cerrar, pruebasComunes } = require('./comun.js');

const DIR = path.join(__dirname, '..'), BASE = 'finanzas';
const LISTA = "typeof state !== 'undefined' && !!state && !!document.querySelector('#view').children.length";

const datos = () => ({
  v: 1, creado: '2026-01-01', cuentas: [{ id: 'c1', nombre: 'Banco Prueba', grupo: 'personal', tipo: 'banco', saldo: 1500.5, fecha: '2026-06-01', color: 'azul' }, { id: 'c2', nombre: 'Caja Prueba', grupo: 'empresa', tipo: 'efectivo', saldo: 99.5, fecha: '2026-06-01', color: 'verde' }],
  bienes: [{ id: 'b1', nombre: 'Bien de prueba', valor: 1000, maquinaria: false, fecha: '2026-06-01' }], prestamos: [], deudas: [], cobros: [], auto: {}, cierres: [],
  notas: [{ id: 'n1', ts: 1, titulo: 'Nota de prueba', texto: 'Texto inventado' }],
  presu: { cfg: { nomina: 0, start: new Date().toISOString().slice(0, 7), cats: [] }, months: {} }, settings: { comisiones: true, lastBackup: new Date().toISOString() },
});
const sembrar = (p, url, d = datos()) => guardar(p, url, BASE, { state: d });
pruebasComunes(test, { dir: DIR, lista: LISTA, sembrar, zona: '#view' });

test('conserva los datos guardados y todas las pestañas abren con ellos', async () => {
  const s = await servidor(DIR), p = await pagina(), d = datos();
  try {
    await sembrar(p, s.url, d); await p.goto(s.url); await p.waitForFunction(LISTA);
    for (const t of await p.$$eval('.tab', (bs) => bs.map((b) => b.dataset.tab))) {
      await p.click(`.tab[data-tab="${t}"]`);
      const txt = await p.innerText('body');
      assert.ok(!/NaN|undefined|\[object/.test(txt), `en ${t} sale un dato roto: ${(txt.match(/.*(NaN|undefined|\[object).*/) || [])[0]}`);
    }
    await p.click('#btnSettings');
    const g = await guardado(p, BASE, 'state');
    for (const k of ['cuentas', 'bienes', 'notas', 'settings']) assert.deepEqual(g[k], d[k], k);
    assert.deepEqual(p.errores, []);
  } finally { await p.context().close(); await s.parar(); }
});

test.after(cerrar);
