import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import ts from 'typescript';

// Exercise the browser-independent formatter without a build or DOM dependency.
const source = readFileSync(new URL('../src/core/format/formatNumber.ts', import.meta.url), 'utf8');
const js = ts.transpileModule(source, { compilerOptions: { target: ts.ScriptTarget.ES2020, module: ts.ModuleKind.ES2020 } }).outputText;
const { formatNumber, getNumberFormat } = await import('data:text/javascript;base64,' + Buffer.from(js).toString('base64'));

test('built-in percentage, currency, grouping and decimal formats', () => {
    assert.equal(formatNumber('0.25', getNumberFormat(9)), '25%');
    assert.equal(formatNumber('0.2545', getNumberFormat(10)), '25.45%');
    assert.equal(formatNumber('1234.5', getNumberFormat(4)), '1,234.50');
    assert.equal(formatNumber('-1234.5', getNumberFormat(7)), '($1,234.50)');
    assert.equal(formatNumber('12', getNumberFormat(2)), '12.00');
    assert.equal(formatNumber('not a number', getNumberFormat(2)), 'not a number');
});

test('custom formats preserve literals, conditions, negative/zero sections and scaling', () => {
    assert.equal(getNumberFormat(164, { 164: '0.000%' }), '0.000%');
    assert.equal(formatNumber('12.5', '[$€-407]#,##0.00'), '€12.50');
    assert.equal(formatNumber('-12', '#,##0.00;[Red](#,##0.00);"-"'), '(12.00)');
    assert.equal(formatNumber('0', '#,##0.00;[Red](#,##0.00);"-"'), '-');
    assert.equal(formatNumber('0', '0;;'), '');
    assert.equal(formatNumber('12', '0"; widgets"'), '12; widgets');
    assert.equal(formatNumber('1200000', '0.0,,"M"'), '1.2M');
    assert.equal(formatNumber('120', '[>=100]0" big";0" small"'), '120 big');
    assert.equal(formatNumber('12', '[>=100]0" big";0" small"'), '12 small');
    assert.equal(formatNumber('1.2', '0.##'), '1.2');
    assert.equal(formatNumber('12', '0000'), '0012');
});

test('dates and times use workbook epoch and avoid timezone changes', () => {
    assert.equal(formatNumber('1', 'yyyy-mm-dd'), '1900-01-01');
    assert.equal(formatNumber('60', 'yyyy-mm-dd'), '1900-02-29');
    assert.equal(formatNumber('61', 'yyyy-mm-dd'), '1900-03-01');
    assert.equal(formatNumber('0', 'yyyy-mm-dd', true), '1904-01-01');
    assert.equal(formatNumber('45292', 'yyyy-mm-dd'), '2024-01-01');
    assert.equal(formatNumber('45292.5', 'm/d/yy h:mm AM/PM'), '1/1/24 12:00 PM');
    assert.equal(formatNumber('0.5', 'h:mm:ss'), '12:00:00');
    assert.equal(formatNumber('1.5', '[h]:mm:ss'), '36:00:00');
});

test('scientific formats and unknown formats have safe results', () => {
    assert.equal(formatNumber('12345', '0.00E+00'), '1.23E+04');
    assert.equal(formatNumber('0.0012', '0.00E+00'), '1.20E-03');
    assert.equal(formatNumber('12.34', undefined), '12.34');
    assert.equal(formatNumber('', '0.00'), '');
    assert.equal(formatNumber('12.34', 'General'), '12.34');
});
