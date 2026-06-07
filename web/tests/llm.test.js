import test from 'node:test';
import assert from 'node:assert/strict';
import { buildChatRequest, parseChatResponse } from '../js/llm.js';
import { parseChatMessage } from '../js/llm.js';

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

test('buildChatRequest includes tools and max_tokens only when provided', () => {
  const vllm = { baseUrl: 'http://h:8000/v1', model: 'm' };
  const plain = JSON.parse(buildChatRequest([], {}, vllm).body);
  assert.equal(plain.tools, undefined);
  assert.equal(plain.max_tokens, undefined);
  const tools = [{ type: 'function', function: { name: 'x', description: 'd', parameters: { type: 'object', properties: {} } } }];
  const withTools = JSON.parse(buildChatRequest([], { tools, tool_choice: 'auto', max_tokens: 5 }, vllm).body);
  assert.deepEqual(withTools.tools, tools);
  assert.equal(withTools.tool_choice, 'auto');
  assert.equal(withTools.max_tokens, 5);
});

test('parseChatMessage returns the full assistant message including tool_calls', () => {
  const msg = { role: 'assistant', content: null, tool_calls: [{ id: 'c1', function: { name: 'list_inbox', arguments: '{}' } }] };
  const out = parseChatMessage({ choices: [{ message: msg }] });
  assert.deepEqual(out, msg);
});

test('parseChatMessage throws when there is no message', () => {
  assert.throws(() => parseChatMessage({ choices: [] }), /no message/i);
});
