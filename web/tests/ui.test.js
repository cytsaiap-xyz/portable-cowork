import test from 'node:test';
import assert from 'node:assert/strict';
import { escapeHtml, formatSender } from '../js/ui.js';

test('escapeHtml neutralizes angle brackets and ampersands', () => {
  assert.equal(escapeHtml('<script>&"\''), '&lt;script&gt;&amp;&quot;&#39;');
});

test('formatSender shows address, or placeholder when empty', () => {
  assert.equal(formatSender('a@b.com'), 'a@b.com');
  assert.equal(formatSender(''), '(unknown sender)');
});
