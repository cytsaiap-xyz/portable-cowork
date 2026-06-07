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

test('parseDraftOutput handles preamble before the subject line', () => {
  const { subject, body } = parseDraftOutput('Here is your email:\n\nSubject: Hi there\n\nHello team.');
  assert.equal(subject, 'Hi there');
  assert.equal(body, 'Hello team.');
});

test('parseDraftOutput handles markdown-bold Subject label', () => {
  const { subject, body } = parseDraftOutput('**Subject:** Important Update\n\nPlease review.');
  assert.equal(subject, 'Important Update');
  assert.equal(body, 'Please review.');
});

test('parseDraftOutput unwraps a code-fenced draft', () => {
  const { subject, body } = parseDraftOutput('```\nSubject: Quote\n\nPlease send a quote.\n```');
  assert.equal(subject, 'Quote');
  assert.equal(body, 'Please send a quote.');
});

test('buildReplyPrompt includes original and intent', () => {
  const out = buildReplyPrompt(msg, 'decline politely');
  assert.match(out[1].content, /Q3 budget/);
  assert.match(out[1].content, /decline politely/);
});

import { summarizeMessage, draftEmail, replyToMessage } from '../js/features.js';

test('summarizeMessage fetches the message then runs chat', async () => {
  const deps = {
    fetchMessage: async (id) => ({ id, subject: 'S', from: 'a@b.com', bodyText: 'body text' }),
    runChat: async (messages) => `SUMMARY of: ${messages[1].content.includes('body text')}`,
  };
  const out = await summarizeMessage(deps, 'msg-1');
  assert.equal(out, 'SUMMARY of: true');
});

test('draftEmail runs chat and parses subject/body', async () => {
  const deps = { runChat: async () => 'Subject: Hello\n\nThis is the body.' };
  const out = await draftEmail(deps, 'say hello');
  assert.deepEqual(out, { subject: 'Hello', body: 'This is the body.' });
});

test('replyToMessage fetches original then returns reply body', async () => {
  const deps = {
    fetchMessage: async () => ({ subject: 'S', from: 'a@b.com', bodyText: 'orig' }),
    runChat: async () => 'Thanks, sounds good.',
  };
  const out = await replyToMessage(deps, 'id-9', 'confirm');
  assert.equal(out.bodyText, 'Thanks, sounds good.');
  assert.equal(out.original.subject, 'S');
});
