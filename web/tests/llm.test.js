import test from 'node:test';
import assert from 'node:assert/strict';
import { buildChatRequest, parseChatResponse } from '../js/llm.js';

const vllm = { baseUrl: 'http://gpu1:8000/v1', model: 'my-model', apiKey: '' };

test('buildChatRequest targets /chat/completions on resolved base', () => {
  const req = buildChatRequest([{ role: 'user', content: 'hi' }], {}, vllm);
  assert.equal(req.url, 'http://gpu1:8000/v1/chat/completions');
  assert.equal(req.method, 'POST');
});

test('buildChatRequest sets model, messages, default temperature, no stream', () => {
  const msgs = [{ role: 'user', content: 'hi' }];
  const req = buildChatRequest(msgs, {}, vllm);
  const body = JSON.parse(req.body);
  assert.equal(body.model, 'my-model');
  assert.deepEqual(body.messages, msgs);
  assert.equal(body.temperature, 0.3);
  assert.equal(body.stream, false);
});

test('buildChatRequest honors opts.temperature and adds bearer when apiKey set', () => {
  const req = buildChatRequest([], { temperature: 0.9 }, { ...vllm, apiKey: 'KEY' });
  assert.equal(JSON.parse(req.body).temperature, 0.9);
  assert.equal(req.headers.Authorization, 'Bearer KEY');
});

test('buildChatRequest omits Authorization header when no apiKey', () => {
  const req = buildChatRequest([], {}, vllm);
  assert.equal(req.headers.Authorization, undefined);
});

test('parseChatResponse extracts assistant message content', () => {
  const json = { choices: [{ message: { role: 'assistant', content: 'hello there' } }] };
  assert.equal(parseChatResponse(json), 'hello there');
});

test('parseChatResponse throws on malformed response', () => {
  assert.throws(() => parseChatResponse({ choices: [] }), /no choices/i);
});
