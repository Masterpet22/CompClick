const assert = require('node:assert/strict');
const { randomUUID } = require('node:crypto');
const { readFileSync } = require('node:fs');
const { join } = require('node:path');
const { test } = require('node:test');
const vm = require('node:vm');

const source = readFileSync(join(__dirname, '..', 'app.js'), 'utf8');
const code = source.slice(0, source.indexOf("$('files').addEventListener"));

function analyze(sources) {
  const modes = { id: 'exact', name: 'exact', email: 'exact', phone: 'flexible', address: 'flexible', city: 'exact', date: 'days' };
  const document = {
    getElementById: () => ({ value: '' }),
    querySelectorAll: () => Object.keys(modes).map((compare) => ({ dataset: { compare } })),
    querySelector: (selector) => ({ value: modes[selector.split('"')[1]] })
  };
  const context = vm.createContext({ document, crypto: { randomUUID } });
  const run = vm.runInContext(code + `
    (sources) => {
      state.datasets = sources.map((rows, index) => {
        const csv = ['Documento,Nombre,Correo', ...rows].join('\\n');
        return matrixToDataset(parseCSV(csv), 'Fuente ' + index, { name: index + '.csv', size: csv.length });
      });
      buildRecords();
      groupRecords();
      return JSON.stringify({
        groups: state.groups.map(({ status, canonical, conflictingIds }) => ({ status, canonical, conflictingIds })),
        rows: consolidatedRows()
      });
    }`, context);
  return JSON.parse(run(sources));
}

const first = 'DEMO-1001,Persona uno,compartido@example.invalid';
const second = 'DEMO-2002,Persona dos,compartido@example.invalid';
const bridge = ',,compartido@example.invalid';

for (const roster of [[first, second], [second, first]]) {
  test('shared email with a missing-ID bridge preserves every record: ' + roster[0].split(',')[0], () => {
    const { groups, rows } = analyze([roster, [bridge]]);
    const expected = roster.map((row) => row.split(',')[0]);
    assert.equal(groups.length, 1);
    assert.equal(groups[0].status, 'Conflicto');
    assert.deepEqual(groups[0].conflictingIds, expected);
    assert.equal(groups[0].canonical.id, '');
    assert.deepEqual(rows.map((row) => row.id_cliente), [...expected, '']);
    assert.deepEqual(rows.map((row) => row.nombre), [...roster.map((row) => row.split(',')[1]), '']);
    assert.ok(rows.every((row) => row.estado === 'Conflicto' && row.registros_agrupados === 1));
  });
}

test('direct matches cannot merge IDs that differ by leading zeros', () => {
  const { groups, rows } = analyze([['00123' + first.slice(first.indexOf(','))], ['123' + second.slice(second.indexOf(','))]]);
  assert.equal(groups[0].status, 'Conflicto');
  assert.deepEqual(rows.map((row) => row.id_cliente), ['00123', '123']);
});

test('same ID in both files still consolidates', () => {
  const { groups, rows } = analyze([[first], [first.replace('DEMO-1001', 'DEMO1001')]]);
  assert.equal(groups[0].status, 'Exacto');
  assert.equal(rows.length, 1);
  assert.equal(rows[0].id_cliente, 'DEMO-1001');
  assert.equal(rows[0].registros_agrupados, 2);
});

test('shared email without any IDs still follows the existing matching rule', () => {
  const { groups, rows } = analyze([[bridge], [bridge]]);
  assert.equal(groups[0].status, 'Exacto');
  assert.equal(rows.length, 1);
  assert.equal(rows[0].registros_agrupados, 2);
});
