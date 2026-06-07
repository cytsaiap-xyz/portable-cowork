import test from 'node:test';
import assert from 'node:assert/strict';
import { buildSummaryPrompt, buildDraftPrompt, parseDraftOutput, buildReplyPrompt } from '../js/features.js';

const msg = { subject: 'Q3 budget', from: 'cfo@co.com', bodyText: 'Please review the numbers.' };

test('buildSummaryPrompt produces system+user messages including body', () => {
  const out = buildSummaryPrompt(msg);
  assert.equal(out.length, 2);
  assert.equal(out[0].role, 'system');
  assert.equal(out[1].role, 'user');
  assert.match(out[1].content, /Q3 budget/);
  assert.match(out[1].content, /Please review the numbers/);
});

test('buildDraftPrompt instructs Subject-first format and carries instruction', () => {
  const out = buildDraftPrompt('ask vendor for quote');
  assert.equal(out[0].role, 'system');
  assert.match(out[0].content, /Subject:/);
  assert.match(out[1].content, /ask vendor for quote/);
});

test('parseDraftOutput splits subject line from body', () => {
  const { subject, body } = parseDraftOutput('Subject: Quote request\n\nHello,\nPlease send a quote.');
  assert.equal(subject, 'Quote request');
  assert.equal(body, 'Hello,\nPlease send a quote.');
});

test('parseDraftOutput falls back to empty subject when no Subject line', () => {
  const { subject, body } = parseDraftOutput('Just a body with no subject line');
  assert.equal(subject, '');
  assert.equal(body, 'Just a body with no subject line');
});

test('buildReplyPrompt includes original and intent', () => {
  const out = buildReplyPrompt(msg, 'decline politely');
  assert.match(out[1].content, /Q3 budget/);
  assert.match(out[1].content, /decline politely/);
});
