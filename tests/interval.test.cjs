const { test } = require('node:test');
const assert = require('node:assert/strict');
const { intervalStats } = require('../src/core.js');

test('elapsed time uses hours, minutes and seconds without wrapping after one day and preserves fractional seconds', () => {
  const { formatDuration } = require('../src/core.js');
  assert.equal(formatDuration(0), '00:00:00');
  assert.equal(formatDuration(3661000), '01:01:01');
  assert.equal(formatDuration(90061500), '25:01:01.500');
  assert.equal(formatDuration(-751), '00:00:00.751');
  assert.equal(formatDuration(999.6), '00:00:01');
  assert.equal(formatDuration(NaN), '—');
});

test('inclusive interval statistics retain unsorted rows and duplicate times and skip missing values per series', () => {
  const rows = [
    { x: 4, values: [999, 999] },
    { x: 2, values: [10, null] },
    { x: 1, values: [0, -6] },
    { x: 3, values: [-4, NaN] },
    { x: 2, values: [null, 12] },
    { x: 0, values: [-999, -999] },
    { x: 2, values: [Infinity, undefined] }
  ];
  assert.deepEqual(intervalStats(rows, [0, 1, 2], 1, 3), [
    { count: 3, min: -4, max: 10, mean: 2 },
    { count: 2, min: -6, max: 12, mean: 3 },
    { count: 0, min: null, max: null, mean: null }
  ]);
  assert.deepEqual(intervalStats(rows, [0, 1], 3, 1), intervalStats(rows, [0, 1], 1, 3));
});

test('one-point and empty intervals do not invent samples or interpolate across gaps', () => {
  const rows = [{ x: 0, values: [1] }, { x: 5, values: [7] }, { x: 5, values: [9] }];
  assert.deepEqual(intervalStats(rows, [0], 5, 5), [{ count: 2, min: 7, max: 9, mean: 8 }]);
  assert.deepEqual(intervalStats(rows, [0], 1, 4), [{ count: 0, min: null, max: null, mean: null }]);
  assert.deepEqual(intervalStats(rows, [], 0, 5), []);
});

test('mean uses every finite sample without overflowing the sum of large values', () => {
  const stat = intervalStats([{ x: 0, values: [1e308] }, { x: 1, values: [1e308] }, { x: 2, values: [-1e308] }], [0], 0, 2)[0];
  assert.equal(stat.count, 3); assert.ok(Number.isFinite(stat.mean));
  assert.ok(Math.abs(stat.mean / 1e308 - 1 / 3) < 1e-15);
});
