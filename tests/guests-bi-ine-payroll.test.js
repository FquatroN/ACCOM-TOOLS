const test = require('node:test');
const assert = require('node:assert/strict');
const { parseInePayrollGrid, validatePayrollMonths } = require('../ine-payroll');

const grid = [[],[],[],[null,new Date('2026-09-01T00:00:00Z'),new Date('2026-10-01T00:00:00Z'),new Date('2026-11-01T00:00:00Z')],
 ['Remunerações (Conta SNC 631 + 632)', 0,29229.61,null], ['Encargos s/ remunerações e seguros (Conta SNC 635 + 636)',10,6099.87,null], ['Outros gastos com o pessoal (Conta SNC 633 + 634 + 637 + 638)',null,null,null]];
test('reads populated months and preserves zero and blanks', () => {
  assert.deepEqual(parseInePayrollGrid(grid), [{month:'2026-09',remuneration:0,charges:10,other:null},{month:'2026-10',remuneration:29229.61,charges:6099.87,other:null}]);
});
test('rejects duplicate month headers and duplicate labels', () => {
  assert.throws(() => parseInePayrollGrid([...grid.slice(0,3),[null,'2026-10','2026-10'],...grid.slice(4)]), /duplicate/i);
  assert.throws(() => parseInePayrollGrid([...grid,grid[4]]), /duplicate/i);
});
test('validates monthly data before writing', () => {
  assert.throws(() => validatePayrollMonths([{month:'2026-13',remuneration:1,charges:null,other:null}]), /month/i);
  assert.throws(() => validatePayrollMonths([{month:'2026-10',remuneration:-1,charges:null,other:null}]), /value/i);
  assert.throws(() => validatePayrollMonths([{month:'2026-10',remuneration:1,charges:null,other:null},{month:'2026-10',remuneration:1,charges:null,other:null}]), /duplicate/i);
});
test('local Excel dates retain their month in summer time', () => {
  const old = process.env.TZ; process.env.TZ = 'Europe/Lisbon';
  try { const copy = grid.map((row) => row.slice()); copy[3] = [null,new Date(2026,9,1)]; assert.equal(parseInePayrollGrid(copy)[0].month,'2026-10'); }
  finally { process.env.TZ = old; }
});
