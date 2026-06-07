import test from 'node:test';
import assert from 'node:assert/strict';
import { buildToolSchemas, parseToolCalls, AGENT_SYSTEM_PROMPT } from '../js/agent.js';

test('buildToolSchemas exposes the four email tools', () => {
  const names = buildToolSchemas().map((t) => t.function.name).sort();
  assert.deepEqual(names, ['get_message', 'list_inbox', 'propose_email', 'propose_reply']);
});

test('each tool schema is a well-formed function tool', () => {
  for (const t of buildToolSchemas()) {
    assert.equal(t.type, 'function');
    assert.equal(typeof t.function.name, 'string');
    assert.equal(typeof t.function.description, 'string');
    assert.equal(t.function.parameters.type, 'object');
  }
});

test('parseToolCalls parses arguments JSON into objects', () => {
  const message = { tool_calls: [
    { id: 'a', function: { name: 'list_inbox', arguments: '{"search":"invoice","top":5}' } },
    { id: 'b', function: { name: 'get_message', arguments: '{"id":"123"}' } },
  ] };
  assert.deepEqual(parseToolCalls(message), [
    { id: 'a', name: 'list_inbox', args: { search: 'invoice', top: 5 } },
    { id: 'b', name: 'get_message', args: { id: '123' } },
  ]);
});

test('parseToolCalls tolerates missing/invalid arguments and no tool_calls', () => {
  assert.deepEqual(parseToolCalls({}), []);
  const out = parseToolCalls({ tool_calls: [{ id: 'x', function: { name: 'list_inbox', arguments: 'not json' } }] });
  assert.deepEqual(out, [{ id: 'x', name: 'list_inbox', args: {} }]);
});

test('AGENT_SYSTEM_PROMPT forbids claiming an email was sent', () => {
  assert.match(AGENT_SYSTEM_PROMPT, /never/i);
});

import { runAgentTurn } from '../js/agent.js';

test('runAgentTurn returns the assistant reply when there are no tool calls', async () => {
  const deps = { chatWithTools: async () => ({ role: 'assistant', content: 'Hello!' }), executeTool: async () => ({}) };
  const out = await runAgentTurn([{ role: 'user', content: 'hi' }], deps);
  assert.equal(out.reply, 'Hello!');
  assert.equal(out.messages.at(-1).content, 'Hello!');
});

test('runAgentTurn executes a tool call then returns the final reply', async () => {
  const seq = [
    { role: 'assistant', content: null, tool_calls: [{ id: 't1', function: { name: 'list_inbox', arguments: '{}' } }] },
    { role: 'assistant', content: 'You have 1 message.' },
  ];
  let i = 0;
  const executed = [];
  const deps = {
    chatWithTools: async () => seq[i++],
    executeTool: async (name, args) => { executed.push([name, args]); return [{ id: '1', subject: 'Hi' }]; },
  };
  const out = await runAgentTurn([{ role: 'user', content: 'any mail?' }], deps);
  assert.deepEqual(executed, [['list_inbox', {}]]);
  assert.equal(out.reply, 'You have 1 message.');
  // a tool result message was appended with the tool_call_id
  assert.ok(out.messages.some((m) => m.role === 'tool' && m.tool_call_id === 't1'));
});

test('runAgentTurn captures tool errors as tool results instead of throwing', async () => {
  const seq = [
    { role: 'assistant', content: null, tool_calls: [{ id: 't1', function: { name: 'get_message', arguments: '{"id":"x"}' } }] },
    { role: 'assistant', content: 'Sorry, that failed.' },
  ];
  let i = 0;
  const deps = { chatWithTools: async () => seq[i++], executeTool: async () => { throw new Error('boom'); } };
  const out = await runAgentTurn([{ role: 'user', content: 'read x' }], deps);
  const toolMsg = out.messages.find((m) => m.role === 'tool');
  assert.match(toolMsg.content, /boom/);
  assert.equal(out.reply, 'Sorry, that failed.');
});

test('runAgentTurn captures a non-Error throw with a usable message', async () => {
  const seq = [
    { role: 'assistant', content: null, tool_calls: [{ id: 't1', function: { name: 'get_message', arguments: '{}' } }] },
    { role: 'assistant', content: 'done' },
  ];
  let i = 0;
  const deps = { chatWithTools: async () => seq[i++], executeTool: async () => { throw 'plain string failure'; } };
  const out = await runAgentTurn([{ role: 'user', content: 'x' }], deps);
  const toolMsg = out.messages.find((m) => m.role === 'tool');
  assert.match(toolMsg.content, /plain string failure/);
});

test('runAgentTurn serializes an undefined tool result without crashing', async () => {
  const seq = [
    { role: 'assistant', content: null, tool_calls: [{ id: 't1', function: { name: 'list_inbox', arguments: '{}' } }] },
    { role: 'assistant', content: 'ok' },
  ];
  let i = 0;
  const deps = { chatWithTools: async () => seq[i++], executeTool: async () => undefined };
  const out = await runAgentTurn([{ role: 'user', content: 'x' }], deps);
  const toolMsg = out.messages.find((m) => m.role === 'tool');
  assert.equal(typeof toolMsg.content, 'string');
  assert.equal(toolMsg.content, 'null');
});

test('runAgentTurn stops after maxSteps of continuous tool calls', async () => {
  const deps = {
    chatWithTools: async () => ({ role: 'assistant', content: null, tool_calls: [{ id: 'c', function: { name: 'list_inbox', arguments: '{}' } }] }),
    executeTool: async () => ([]),
  };
  const out = await runAgentTurn([{ role: 'user', content: 'loop' }], deps, { maxSteps: 3 });
  assert.match(out.reply, /maximum number of steps/i);
});
