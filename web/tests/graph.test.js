import test from 'node:test';
import assert from 'node:assert/strict';
import {
  buildListInboxRequest,
  parseMessageList,
  buildGetMessageRequest,
  extractMessageBodyText,
  buildSendMailBody,
  buildDraftBody,
  buildReplyBody,
} from '../js/graph.js';

test('buildListInboxRequest hits inbox with $top and $select', () => {
  const req = buildListInboxRequest({ top: 25 });
  assert.match(req.url, /\/me\/mailFolders\/inbox\/messages/);
  assert.match(req.url, /\$top=25/);
  assert.match(req.url, /\$select=/);
  assert.equal(req.method, 'GET');
  assert.equal(req.headers.Prefer, 'outlook.body-content-type="text"');
});

test('buildListInboxRequest adds $search when provided', () => {
  const req = buildListInboxRequest({ top: 10, search: 'invoice' });
  assert.match(req.url, /\$search=%22invoice%22/);
});

test('buildListInboxRequest omits $orderby when searching (Graph rejects $search+$orderby)', () => {
  const req = buildListInboxRequest({ top: 10, search: 'invoice' });
  assert.match(req.url, /\$search=/);
  assert.doesNotMatch(req.url, /\$orderby/);
});

test('buildListInboxRequest includes $orderby when not searching', () => {
  const req = buildListInboxRequest({ top: 10 });
  assert.match(req.url, /\$orderby=receivedDateTime/);
  assert.doesNotMatch(req.url, /\$search/);
});

test('parseMessageList maps to summary shape', () => {
  const json = { value: [{ id: '1', subject: 'Hi', from: { emailAddress: { address: 'a@b.com' } }, receivedDateTime: '2026-01-01T00:00:00Z', bodyPreview: 'p' }] };
  const out = parseMessageList(json);
  assert.deepEqual(out, [{ id: '1', subject: 'Hi', from: 'a@b.com', receivedDateTime: '2026-01-01T00:00:00Z', bodyPreview: 'p', isRead: false }]);
});

test('parseMessageList carries isRead when present', () => {
  const json = { value: [{ id: '2', subject: 'S', from: { emailAddress: { address: 'x@y.com' } }, receivedDateTime: 't', bodyPreview: 'b', isRead: true }] };
  assert.equal(parseMessageList(json)[0].isRead, true);
});

test('buildGetMessageRequest selects body and requests text', () => {
  const req = buildGetMessageRequest('ABC');
  assert.match(req.url, /\/me\/messages\/ABC/);
  assert.match(req.url, /\$select=/);
  assert.equal(req.headers.Prefer, 'outlook.body-content-type="text"');
});

test('extractMessageBodyText returns content for text body', () => {
  assert.equal(extractMessageBodyText({ body: { contentType: 'text', content: 'plain' } }), 'plain');
});

test('extractMessageBodyText strips tags from html body', () => {
  const out = extractMessageBodyText({ body: { contentType: 'html', content: '<p>hello <b>world</b></p>' } });
  assert.equal(out.replace(/\s+/g, ' ').trim(), 'hello world');
});

test('buildSendMailBody wraps message and saves to sent items', () => {
  const body = buildSendMailBody({ to: ['x@y.com'], subject: 'S', bodyText: 'B' });
  assert.equal(body.saveToSentItems, true);
  assert.equal(body.message.subject, 'S');
  assert.equal(body.message.body.contentType, 'Text');
  assert.equal(body.message.body.content, 'B');
  assert.deepEqual(body.message.toRecipients, [{ emailAddress: { address: 'x@y.com' } }]);
});

test('buildDraftBody returns a message object (no wrapper)', () => {
  const msg = buildDraftBody({ to: ['x@y.com'], subject: 'S', bodyText: 'B' });
  assert.equal(msg.subject, 'S');
  assert.deepEqual(msg.toRecipients, [{ emailAddress: { address: 'x@y.com' } }]);
});

test('buildReplyBody includes comment', () => {
  assert.deepEqual(buildReplyBody('Thanks!'), { comment: 'Thanks!' });
});

import { buildGetMeRequest } from '../js/graph.js';

test('buildGetMeRequest targets /me with GET', () => {
  const req = buildGetMeRequest();
  assert.match(req.url, /\/me$/);
  assert.equal(req.method, 'GET');
});
