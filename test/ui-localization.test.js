'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { test } = require('node:test');
const { t, date, number } = require('../src/shared/zh-CN');
const { ValidationError } = require('../src/shared/contracts');
const { serializeError } = require('../src/main/ipc/register-ipc');

const renderer = path.join(__dirname, '..', 'src', 'renderer');
const load = name => fs.readFileSync(path.join(renderer, name), 'utf8');

test('formats zh-CN counts, date-only values, and numbers', () => {
  assert.equal(t('selected', { count: 1200 }), '已选择 1,200 条明细');
  assert.equal(t('pages', { page: 3, total: 12 }), '第 3 / 12 页');
  assert.equal(date('2026-11-27', 'YYYY/MM/DD'), '2026/11/27');
  assert.equal(date('2026-11-27'), '2026-11-27');
  assert.equal(number(1200.25), '1,200.25');
  assert.equal(number(1200.25, false), '1200.25');
});

test('localizes validation while retaining structured diagnostics', () => {
  const error = serializeError(new ValidationError('quantity must be a positive number', 'quantity'));
  assert.deepEqual(error, {
    code: 'VALIDATION_ERROR', field: 'quantity', message: '数量必须为正数。'
  });
});

test('defines a single light palette without the historical black and yellow colors', () => {
  const tokens = load('theme.css');
  assert.match(tokens, /color-scheme:\s*light/);
  assert.match(tokens, /--primary:\s*#2563EB/);
  assert.match(tokens, /--app:\s*#F5F7FB/);
  const styles = fs.readdirSync(renderer).filter(name => name.endsWith('.css')).map(load).join('\n');
  assert.doesNotMatch(styles, /#(?:ffd000|fff1ad|080808|0b0b0b)\b|color-scheme:\s*dark/i);
  const otherStyles = fs.readdirSync(renderer).filter(name => name.endsWith('.css') && name !== 'theme.css').map(load).join('\n');
  assert.doesNotMatch(otherStyles, /:\s*#[0-9a-f]{3,8}\b/i);
});

test('ships Chinese navigation and avoids obsolete English UI placeholders', () => {
  const html = load('index.html');
  assert.match(html, /<html lang="zh-CN">/);
  for (const key of ['delivery', 'import', 'templates', 'database', 'settings']) {
    assert.ok(html.includes(`data-message="${key}">${t(key)}<`), key);
  }
  assert.match(html, /data-page="records"[^>]*>.*生成记录/);
  assert.match(html, /data-page="partners"[^>]*>.*往来单位管理/);
  assert.equal((html.match(/class="nav-item/g) || []).length, 7);
  assert.doesNotMatch(html + load('app.js'), /Coming Soon|>Generate (Delivery Note|Labels)<|>Settings & Database<|>Recycle Bin</);
});
