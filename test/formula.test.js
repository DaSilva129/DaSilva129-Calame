'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const F = require('../public/formula.js');

// Feuille de test : A1:C3 de valeurs, D1:D3 de textes
const base = () => [{ name: 'S1', data: [
  [10, 20, 30, 'Pomme'], [1.5, 2.5, null, 'poire'], ['3', 'x', 7, 'Abricot'],
] }];
function evalF(formula, extra) {
  const sheets = [...base(), ...(extra || [])];
  sheets[0].data.push([{ f: formula }]);
  const v = F.createEngine(sheets).getCell(0, 3, 0);
  return F.isErr(v) ? v.e : v;
}

test('priorités et opérateurs', () => {
  assert.equal(evalF('1+2*3'), 7);
  assert.equal(evalF('-2^2'), 4);
  assert.equal(evalF('2^3^2'), 64);
  assert.equal(evalF('50%*4'), 2);
  assert.equal(evalF('"a"&"b"&1'), 'ab1');
  assert.equal(evalF('"abc"="ABC"'), true);
});

test('erreurs Excel', () => {
  assert.equal(evalF('10/0'), '#DIV/0!');
  assert.equal(evalF('SQRT(-1)'), '#NUM!');
  assert.equal(evalF('FOO(1)'), '#NAME?');
  assert.equal(evalF('VLOOKUP(99,A1:B3,2,FALSE)'), '#N/A');
});

test('fonctions statistiques et plages (le texte est ignoré dans une plage)', () => {
  assert.equal(evalF('SUM(A1:A3)'), 11.5);
  assert.equal(evalF('AVERAGE(A1:A2)'), 5.75);
  assert.equal(evalF('MAX(A1:C2)'), 30);
  assert.equal(evalF('COUNT(A1:E3)'), 6);
  assert.equal(evalF('COUNTIF(A1:C1,">5")'), 3);
  assert.equal(evalF('COUNTIF(D1:D3,"*ri*")'), 1);
  assert.equal(evalF('SUMIF(A1:A3,">=3",B1:B3)'), 20);
});

test('noms de fonctions et séparateurs français', () => {
  assert.equal(evalF('SOMME(1;2;3)'), 6);
  assert.equal(evalF('SI(VRAI;"oui";"non")'), 'oui');
  assert.equal(evalF('RECHERCHEV(1.5,A1:B3,2;FAUX)'), 2.5);
  assert.equal(F.normalizeFormula('SOMME(A1;B2)+SI(A1>0;1;2)'), 'SUM(A1,B2)+IF(A1>0,1,2)');
});

test('références entre feuilles et cycles', () => {
  const s = [{ name: 'Ventes', data: [[5], [{ f: "'Mes stocks'!A1*2" }]] }, { name: 'Mes stocks', data: [[21]] }];
  assert.equal(F.createEngine(s).getCell(0, 1, 0), 42);
  const c = [{ name: 'A', data: [[{ f: 'B!A1+1' }]] }, { name: 'B', data: [[{ f: 'A!A1+1' }]] }];
  assert.equal(F.createEngine(c).getCell(0, 0, 0).e, '#CIRC!');
});

test('décalage des références (copier-coller) et insertion de lignes', () => {
  assert.equal(F.shiftFormula('A1+$B$2+C$3', 1, 1), 'B2+$B$2+D$3');
  assert.equal(F.shiftFormula('SUM(A1:A3)', 2, 0), 'SUM(A3:A5)');
  assert.equal(F.shiftStructure('SUM(A1:A5)+A7', 'S1', 'S1', 'row', 2, 1), 'SUM(A1:A6)+A8');
  assert.equal(F.shiftStructure('SUM(A1:A5)+A7', 'S1', 'S1', 'row', 2, -1), 'SUM(A1:A4)+A6');
  assert.equal(F.shiftStructure('A3+A5', 'S1', 'S1', 'row', 2, -1), '#REF!+A4');
});

test('affichage en français', () => {
  assert.equal(F.display({ e: '#VALUE!' }), '#VALEUR!');
  assert.equal(F.display(6.4), '6,4');
  assert.equal(F.display(true), 'VRAI');
});
