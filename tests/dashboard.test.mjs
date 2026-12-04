import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const html = fs.readFileSync(new URL('../index.html', import.meta.url), 'utf8');
const code = html.match(/  function invoiceAverageChange\(row\) \{[\s\S]*?\n  \}/)[0];
const context = vm.createContext({});
vm.runInContext(code, context);
const change = context.invoiceAverageChange;

test('average bill growth uses the ratio of sales and transaction growth', () => {
  assert.ok(Math.abs(change({sales:1200,invoices:110,sales_sply:20,invoices_sply:10}) - 9.0909090909) < 1e-9);
  assert.ok(Math.abs(change({sales:13961000,invoices:9467,sales_sply:-0.3,invoices_sply:1.58}) + 1.8507580232) < 1e-9);
});

test('average bill comparison is unavailable without a valid current and prior denominator', () => {
  for (const patch of [{invoices:0},{invoices_sply:-100},{sales_sply:-100},{sales_sply:null},{sales:NaN}]) {
    assert.equal(change({sales:1200,invoices:110,sales_sply:20,invoices_sply:10,...patch}), null);
  }
});

test('build source matches the public dashboard body and keeps report dates data-driven', () => {
  const board = fs.readFileSync(new URL('../board/index.html', import.meta.url), 'utf8');
  const start = html.indexOf('<style>',html.indexOf('<body>'));
  assert.equal(board.trim(), html.slice(start,html.lastIndexOf('</body>')).trim());
  assert.match(html, /id="release-groups"/);
  assert.match(html, /metric=Data date">—<\/b>/);
  assert.doesNotMatch(html.match(/<aside[\s\S]*?<\/aside>/)[0], /grp-o2o/);
});
