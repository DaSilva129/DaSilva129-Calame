'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const S = require('../lib/sheets');

test('aller-retour xlsx : formules, styles, largeurs et volet figé', async () => {
  const sheets = [{
    name: 'Ventes',
    data: [['Produit', 'Prix'], ['Stylo', 1.5], [null, { f: 'B2*2', v: 3 }]],
    styles: { '0,0': { b: 1, bg: '#dbe6ff' }, '1,1': { nf: 'eur' } },
    widths: { 0: 180 },
    freeze: { r: 1, c: 0 },
  }];
  const back = await S.readWorkbook(Buffer.from(await S.writeSheets(sheets, 'xlsx')), 'xlsx');
  assert.equal(back[0].name, 'Ventes');
  assert.deepEqual(back[0].data[2][1], { f: 'B2*2', v: 3 });
  assert.deepEqual(back[0].styles['0,0'], { b: 1, bg: '#DBE6FF' });
  assert.equal(back[0].styles['1,1'].nf, 'eur');
  assert.equal(back[0].widths[0], 180);
  assert.deepEqual(back[0].freeze, { r: 1, c: 0 });
});

test('csv, tsv, json et ods se relisent', async () => {
  const sheets = [{ name: 'Feuille 1', data: [['a', 'b'], [1, 2]], styles: {}, widths: {}, freeze: { r: 0, c: 0 } }];
  const csv = (await S.writeSheets(sheets, 'csv')).toString();
  assert.equal(csv.trimEnd(), 'a,b\n1,2');
  const tsv = (await S.writeSheets(sheets, 'tsv')).toString();
  assert.equal(tsv.trimEnd(), 'a\tb\n1\t2');
  const json = JSON.parse((await S.writeSheets(sheets, 'json')).toString());
  assert.deepEqual(json['Feuille 1'], [{ a: 1, b: 2 }]);
  const ods = await S.readWorkbook(Buffer.from(await S.writeSheets(sheets, 'ods')), 'ods');
  assert.equal(ods[0].data[1][0], 1);
});
