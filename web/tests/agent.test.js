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
