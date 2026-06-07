# Portable Cowork — Phase 2 (Agent Chat) + Connection Test — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax.

**Goal:** Add (1) a one-click **connection test** (vLLM + Microsoft Graph reachability) and (2) a **Phase-2 agent chat**: a free-form chat where the vLLM, via OpenAI-style tool calling, drives the existing email tools (list/search/read) and proposes new emails / replies for the user to review and send.

**Scope decisions (confirmed with user):** Email-only agent — reuses the existing delegated scopes, **no new Azure admin consent required**. The chat is added as a **toggle/tab alongside** the existing Inbox + summarize/draft/reply buttons (both remain). Human-in-the-loop is preserved: the agent NEVER sends; its `propose_email`/`propose_reply` tools open a review dialog the user must confirm.

**Architecture:** Builds on the MVP modules. `llm.js` gains tool-calling support (`tools`/`max_tokens` in the request, a `parseChatMessage` that returns the full assistant message incl. `tool_calls`, and `chatWithTools`/`ping` shells). A new `agent.js` holds the pure tool schemas + tool-call parser + a dependency-injected agent loop (`runAgentTurn`). `graph.js` gains `getMe` (for the Graph connection test). `ui.js` gains a chat renderer + a compose dialog. `app.js` wires the chat tab, the connection-test button, and binds the agent's tools to the live token + vLLM config. Same conventions as Phase 1: pure logic is TDD'd with `node --test`; impure shells (fetch/DOM) are verified by a manual smoke checklist.

**Tech stack:** unchanged — vanilla ES-module JS, vendored MSAL, Microsoft Graph, OpenAI-compatible vLLM (tool calling — confirmed supported by all company models). Tests: `node --test web/tests/*.test.js` (Node built-in, no npm). Baseline before this plan: **37 tests passing.**

**Reference:** MVP plan `docs/superpowers/plans/2026-06-07-portable-cowork-mvp.md`; spec `docs/superpowers/specs/2026-06-07-portable-cowork-design.md` §12.

---

## Post-audit corrections (applied after a whole-project review)

The committed code reflects these fixes (made after Tasks 1–8):
1. **Graph `$search`+`$orderby` 400 (Critical):** `buildListInboxRequest` now omits `$orderby` when a
   `search` term is present (Graph rejects the combination on messages). +2 regression tests. This is
   in the MVP plan's `graph.js`; it directly affects the agent's `list_inbox` search path.
2. **Chat busy-stuck (Important):** `onChatSend` (Task 7) now owns its own `auth.getToken()` inside a
   `try/finally` instead of relying on `withToken`'s callback, so `chatBusy` always resets even when
   token acquisition fails.
3. **Agent toggle desync (Important):** `ui.setAgentActive(false)` is called at the top of
   `openMessage`/`startReply`/`startNewEmail` so the 💬 Agent button state matches the visible pane.
4. **Docs/launcher:** README gained a port-change lockstep note, an apiKey commit caution, and a
   Troubleshooting section; the PowerShell launcher prints a friendly error if the port is unavailable.

Full suite after corrections: **54 tests, 0 failing.**

---

## Conventions (same as Phase 1)
- Pure functions exported + unit-tested; impure shells (fetch/DOM) get complete code, verified in the manual smoke task.
- Run one test file: `node --test web/tests/<name>.test.js`. Full suite: `node --test web/tests/*.test.js`.
- Commit after each task with the exact message shown. A PreToolUse hook may delay/retry commits — retry; never use `--no-verify`.

## Files touched
```
web/js/llm.js        ← Task 1-2  (tools/max_tokens, parseChatMessage, chatWithTools, ping)
web/js/graph.js      ← Task 3    (getMe for Graph connection test)
web/js/agent.js      ← Task 4-5  (NEW: tool schemas, parseToolCalls, runAgentTurn)
web/js/ui.js         ← Task 6    (renderChat, compose dialog, chat/test elements)
web/index.html       ← Task 6    (chat toggle + test button + compose dialog)
web/css/styles.css   ← Task 6    (chat + dialog styles)
web/js/app.js        ← Task 7    (wire connection test + agent chat + tool executor)
web/tests/llm.test.js     ← Task 1
web/tests/graph.test.js   ← Task 3
web/tests/agent.test.js   ← Task 4-5 (NEW)
```

---

## Task 1: `llm.js` — tool-calling request fields + `parseChatMessage` (pure, TDD)

**Files:** Modify `web/js/llm.js`; Modify `web/tests/llm.test.js`.

- [ ] **Step 1: Append failing tests to `web/tests/llm.test.js`**

```javascript
import { parseChatMessage } from '../js/llm.js';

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
```

- [ ] **Step 2: Run to confirm failure**

Run: `node --test web/tests/llm.test.js`
Expected: FAIL — `parseChatMessage` not exported; tools/max_tokens assertions fail.

- [ ] **Step 3: Implement in `web/js/llm.js`**

In `buildChatRequest`, after the `body` object is created and before the `return`, add the optional fields:
```javascript
  if (opts.tools) body.tools = opts.tools;
  if (opts.tool_choice) body.tool_choice = opts.tool_choice;
  if (opts.max_tokens) body.max_tokens = opts.max_tokens;
```

Add `parseChatMessage` right after `parseChatResponse`:
```javascript
export function parseChatMessage(json) {
  const message = json?.choices?.[0]?.message;
  if (!message || typeof message !== 'object') throw new Error('vLLM returned no message');
  return message; // { role, content, tool_calls? }
}
```

- [ ] **Step 4: Run to confirm pass**

Run: `node --test web/tests/llm.test.js`
Expected: PASS — all llm tests green (6 original + 3 new = 9).

- [ ] **Step 5: Commit**

```bash
git add web/js/llm.js web/tests/llm.test.js
git commit -m "feat(llm): support tools/max_tokens in request and add parseChatMessage"
```

---

## Task 2: `llm.js` — `chatWithTools` + `ping` shells (impure)

**Files:** Modify `web/js/llm.js`.

> Verification: manual (uses `fetch`). The existing `chat()` is refactored to share a helper; its pure tests still pass.

- [ ] **Step 1: Refactor the network shell + add the two functions**

Replace the existing `chat()` network-shell section (the part under the `// ---- Network shell ... ----` comment) with:
```javascript
// ---- Network shells (verified via manual smoke test) ----

async function requestCompletions(messages, opts, vllm) {
  const req = buildChatRequest(messages, opts, vllm);
  let res;
  try {
    res = await fetch(req.url, { method: req.method, headers: req.headers, body: req.body });
  } catch (e) {
    throw new Error(`Could not reach the AI service at ${req.url}. Check vLLM URL/CORS. (${e.message})`);
  }
  if (!res.ok) {
    const text = await res.text().catch(() => '');
    throw new Error(`vLLM error ${res.status}: ${text.slice(0, 300)}`);
  }
  return res.json();
}

export async function chat(messages, opts = {}, vllm = {}) {
  return parseChatResponse(await requestCompletions(messages, opts, vllm));
}

export async function chatWithTools(messages, tools, vllm = {}) {
  return parseChatMessage(await requestCompletions(messages, { tools }, vllm));
}

export async function ping(vllm = {}) {
  const json = await requestCompletions([{ role: 'user', content: 'ping' }], { max_tokens: 1, temperature: 0 }, vllm);
  parseChatMessage(json); // throws if the shape is wrong
  return { ok: true };
}
```

- [ ] **Step 2: Confirm no regression + parses**

Run: `node --check web/js/llm.js && node --test web/tests/llm.test.js`
Expected: parses; llm tests still pass (9).

- [ ] **Step 3: Commit**

```bash
git add web/js/llm.js
git commit -m "feat(llm): add chatWithTools and ping shells via shared requestCompletions"
```

---

## Task 3: `graph.js` — `getMe` for the Graph connection test (TDD pure + impure)

**Files:** Modify `web/js/graph.js`; Modify `web/tests/graph.test.js`.

- [ ] **Step 1: Append a failing test to `web/tests/graph.test.js`**

```javascript
import { buildGetMeRequest } from '../js/graph.js';

test('buildGetMeRequest targets /me with GET', () => {
  const req = buildGetMeRequest();
  assert.match(req.url, /\/me$/);
  assert.equal(req.method, 'GET');
});
```

- [ ] **Step 2: Run to confirm failure**

Run: `node --test web/tests/graph.test.js`
Expected: FAIL — `buildGetMeRequest` not exported.

- [ ] **Step 3: Implement in `web/js/graph.js`**

Add a pure builder in the pure section (e.g. after `buildGetMessageRequest`):
```javascript
export function buildGetMeRequest() {
  return { url: `${GRAPH_BASE}/me`, method: 'GET', headers: {} };
}
```
Add the impure shell in the network-shells section (e.g. after `getMessage`):
```javascript
export async function getMe(token) {
  return graphFetch(token, buildGetMeRequest());
}
```

- [ ] **Step 4: Run to confirm pass**

Run: `node --test web/tests/graph.test.js`
Expected: PASS — graph tests green (10 existing + 1 new = 11).

- [ ] **Step 5: Commit**

```bash
git add web/js/graph.js web/tests/graph.test.js
git commit -m "feat(graph): add getMe for the connection test"
```

---

## Task 4: `agent.js` — tool schemas + `parseToolCalls` (pure, TDD)

**Files:** Create `web/js/agent.js`; Create `web/tests/agent.test.js`.

- [ ] **Step 1: Write failing tests `web/tests/agent.test.js`**

```javascript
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
```

- [ ] **Step 2: Run to confirm failure**

Run: `node --test web/tests/agent.test.js`
Expected: FAIL — module `../js/agent.js` not found.

- [ ] **Step 3: Implement the pure parts of `web/js/agent.js`**

```javascript
// agent.js — Phase 2 tool-calling agent over the existing email tools (email-only scope).
// Pure: tool schemas + tool-call parser (unit-tested). Impure: the agent loop (next task).

export const AGENT_SYSTEM_PROMPT =
  'You are an assistant embedded in an Outlook email app. You can call tools to list, search, and ' +
  "read the user's email, and to propose new emails or replies. IMPORTANT: you NEVER send email " +
  'yourself — the propose_email and propose_reply tools only open a draft for the user to review and ' +
  'send. Never claim a message was sent. Be concise. To summarize or answer about a message, call ' +
  'get_message first to read its body, then answer in plain language.';

export function buildToolSchemas() {
  return [
    {
      type: 'function',
      function: {
        name: 'list_inbox',
        description: 'List recent inbox messages, optionally filtered by a search term. Returns id, subject, from, date, and a short preview for each.',
        parameters: {
          type: 'object',
          properties: {
            search: { type: 'string', description: 'Optional search term (matches subject, body, sender).' },
            top: { type: 'integer', description: 'How many messages to return (default 15, max 50).' },
          },
        },
      },
    },
    {
      type: 'function',
      function: {
        name: 'get_message',
        description: 'Get the sender, subject, and full plain-text body of one message by id (use ids returned by list_inbox).',
        parameters: {
          type: 'object',
          properties: { id: { type: 'string', description: 'The message id.' } },
          required: ['id'],
        },
      },
    },
    {
      type: 'function',
      function: {
        name: 'propose_email',
        description: 'Open a NEW email draft for the user to review and send. Does NOT send. Use when the user wants to write/send a new message.',
        parameters: {
          type: 'object',
          properties: {
            to: { type: 'string', description: 'Comma-separated recipient email addresses.' },
            subject: { type: 'string' },
            body: { type: 'string', description: 'Plain-text email body.' },
          },
          required: ['subject', 'body'],
        },
      },
    },
    {
      type: 'function',
      function: {
        name: 'propose_reply',
        description: 'Open a reply draft to a specific message for the user to review and send. Does NOT send.',
        parameters: {
          type: 'object',
          properties: {
            message_id: { type: 'string', description: 'The id of the message being replied to.' },
            body: { type: 'string', description: 'Plain-text reply body.' },
          },
          required: ['message_id', 'body'],
        },
      },
    },
  ];
}

export function parseToolCalls(message) {
  const calls = message?.tool_calls || [];
  return calls.map((c) => {
    let args = {};
    try {
      args = JSON.parse(c.function?.arguments || '{}');
    } catch {
      args = {};
    }
    return { id: c.id, name: c.function?.name, args };
  });
}
```

- [ ] **Step 4: Run to confirm pass**

Run: `node --test web/tests/agent.test.js`
Expected: PASS — 5 tests.

- [ ] **Step 5: Commit**

```bash
git add web/js/agent.js web/tests/agent.test.js
git commit -m "feat(agent): add tool schemas, parseToolCalls, system prompt (pure) with tests"
```

---

## Task 5: `agent.js` — `runAgentTurn` loop (dependency-injected, TDD with fakes)

**Files:** Modify `web/js/agent.js`; Modify `web/tests/agent.test.js`.

- [ ] **Step 1: Append failing tests to `web/tests/agent.test.js`**

```javascript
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

test('runAgentTurn stops after maxSteps of continuous tool calls', async () => {
  const deps = {
    chatWithTools: async () => ({ role: 'assistant', content: null, tool_calls: [{ id: 'c', function: { name: 'list_inbox', arguments: '{}' } }] }),
    executeTool: async () => ([]),
  };
  const out = await runAgentTurn([{ role: 'user', content: 'loop' }], deps, { maxSteps: 3 });
  assert.match(out.reply, /maximum number of steps/i);
});
```

- [ ] **Step 2: Run to confirm the new tests fail**

Run: `node --test web/tests/agent.test.js`
Expected: FAIL — `runAgentTurn` not exported.

- [ ] **Step 3: Append `runAgentTurn` to `web/js/agent.js`**

```javascript

// ---- Agent loop (dependency-injected; wired to llm + graph in app.js) ----
// deps.chatWithTools(messages, tools) -> assistant message ({content, tool_calls?})
// deps.executeTool(name, args) -> JSON-serializable result

// Contract: `history` MUST already include the system message (AGENT_SYSTEM_PROMPT) — the loop does
// not prepend it. The caller should replace its conversation state with the returned `out.messages`.
// `out.reply` may be an empty string if the model returns neither content nor tool calls.
export async function runAgentTurn(history, deps, opts = {}) {
  const maxSteps = opts.maxSteps ?? 5;
  const tools = buildToolSchemas();
  const messages = history.slice();
  for (let step = 0; step < maxSteps; step++) {
    const message = await deps.chatWithTools(messages, tools);
    messages.push(message);
    const calls = parseToolCalls(message);
    if (calls.length === 0) {
      return { messages, reply: message.content || '' };
    }
    for (const call of calls) {
      let result;
      try {
        result = await deps.executeTool(call.name, call.args);
      } catch (e) {
        result = { error: e?.message || String(e) };
      }
      let content;
      try {
        content = JSON.stringify(result ?? null);
      } catch {
        content = JSON.stringify({ error: 'tool result could not be serialized' });
      }
      if (content === undefined) content = 'null';
      messages.push({ role: 'tool', tool_call_id: call.id, content });
    }
  }
  return { messages, reply: 'I reached the maximum number of steps. Please refine your request.' };
}
```

- [ ] **Step 4: Run to confirm pass**

Run: `node --test web/tests/agent.test.js`
Expected: PASS — 9 agent tests.

- [ ] **Step 5: Commit**

```bash
git add web/js/agent.js web/tests/agent.test.js
git commit -m "feat(agent): add dependency-injected runAgentTurn loop with fake-based tests"
```

---

## Task 6: `ui.js` + `index.html` + `styles.css` — chat view, compose dialog, controls (impure)

**Files:** Modify `web/js/ui.js`, `web/index.html`, `web/css/styles.css`.

> Verification: manual (DOM). The existing 2 ui pure tests must still pass.

- [ ] **Step 1: Add controls + compose dialog to `web/index.html`**

In the `.topbar-actions` div, add a **Test connection** button and an **Agent / Inbox** toggle button, before the settings button. Change:
```html
      <button id="btn-signout" hidden>Sign out</button>
      <button id="btn-settings" title="Settings" aria-label="Settings">⚙︎</button>
```
to:
```html
      <button id="btn-signout" hidden>Sign out</button>
      <button id="btn-test" title="Test vLLM + Microsoft connection">Test connection</button>
      <button id="btn-agent" title="Toggle the AI agent chat">💬 Agent</button>
      <button id="btn-settings" title="Settings" aria-label="Settings">⚙︎</button>
```

Add a compose dialog just before the existing `<dialog id="settings-dialog">` line:
```html
  <dialog id="compose-dialog">
    <form method="dialog" id="compose-form">
      <h2 id="compose-title">Review &amp; send</h2>
      <label id="compose-to-row">To <input name="to" /></label>
      <label id="compose-subject-row">Subject <input name="subject" /></label>
      <label>Body <textarea name="body" rows="10"></textarea></label>
      <menu>
        <button value="cancel">Cancel</button>
        <button id="compose-draft" value="draft">Save to Drafts</button>
        <button id="compose-send" value="send">Send</button>
      </menu>
    </form>
  </dialog>
```

- [ ] **Step 2: Add styles to `web/css/styles.css`**

Append:
```css
.chat-log { display: flex; flex-direction: column; gap: 10px; height: calc(100% - 96px); overflow: auto; padding-right: 4px; }
.chat-msg { max-width: 85%; padding: 8px 12px; border-radius: 12px; }
.chat-user { align-self: flex-end; background: #0b5cab; color: #fff; }
.chat-assistant { align-self: flex-start; background: #f1f3f5; color: #1f2328; }
.chat-role { font-size: 11px; opacity: 0.7; margin-bottom: 2px; }
.chat-text { white-space: pre-wrap; word-wrap: break-word; }
.chat-input { display: flex; gap: 8px; margin-top: 10px; align-items: flex-end; }
.chat-input textarea { flex: 1; }
button.active { background: #08407a; color: #fff; }
#compose-to-row[hidden], #compose-subject-row[hidden] { display: none; }
```

- [ ] **Step 3: Add the chat + dialog render API to `web/js/ui.js`**

In the `els` object (in the DOM-rendering section), add these entries:
```javascript
  test: () => $('#btn-test'),
  agent: () => $('#btn-agent'),
  composeDialog: () => $('#compose-dialog'),
  composeForm: () => $('#compose-form'),
```

Append these functions at the end of `web/js/ui.js`:
```javascript

export function setAgentActive(active) {
  els.agent().classList.toggle('active', Boolean(active));
}

export function renderChat(history, onSend, busy = false) {
  const visible = history.filter((m) => m.role === 'user' || (m.role === 'assistant' && m.content));
  const items = visible
    .map((m) =>
      `<div class="chat-msg chat-${m.role}"><div class="chat-role">${m.role === 'user' ? 'You' : 'Agent'}</div>` +
      `<div class="chat-text">${escapeHtml(m.content)}</div></div>`,
    )
    .join('');
  els.detail().innerHTML =
    `<div class="chat-log" id="chat-log">${items || '<div class="muted">Ask the agent to summarize, find, draft, or reply to email.</div>'}</div>` +
    `<div class="chat-input">` +
    `<textarea id="chat-text" rows="3" placeholder="e.g. 'summarize my latest email' or 'reply to Bob that I'll attend'"${busy ? ' disabled' : ''}></textarea>` +
    `<button id="chat-send"${busy ? ' disabled' : ''}>${busy ? 'Working…' : 'Send'}</button>` +
    `</div>`;
  const log = $('#chat-log');
  if (log) log.scrollTop = log.scrollHeight;
  const send = $('#chat-send');
  if (send) {
    send.addEventListener('click', () => {
      const v = $('#chat-text').value.trim();
      if (v) onSend(v);
    });
  }
}

// handlers: { onSend({to,subject,body}), onSaveDraft({to,subject,body}) }
export function openComposeDialog({ mode = 'new', to = '', subject = '', body = '' }, handlers) {
  const form = els.composeForm();
  const dlg = els.composeDialog();
  if (dlg.open) dlg.close(); // avoid InvalidStateError if a prior draft is still open
  $('#compose-title').textContent = mode === 'reply' ? 'Review & send reply' : 'Review & send email';
  form.to.value = to;
  form.subject.value = subject;
  form.body.value = body;
  const isReply = mode === 'reply';
  $('#compose-to-row').hidden = isReply;
  $('#compose-subject-row').hidden = isReply;
  $('#compose-draft').hidden = isReply; // reply has no save-to-draft in MVP
  dlg.onclose = () => {
    const action = dlg.returnValue;
    const data = { to: form.to.value, subject: form.subject.value, body: form.body.value };
    if (action === 'send') handlers.onSend(data);
    else if (action === 'draft' && handlers.onSaveDraft) handlers.onSaveDraft(data);
  };
  dlg.showModal();
}
```

- [ ] **Step 4: Confirm no regression**

Run: `node --check web/js/ui.js && node --test web/tests/ui.test.js`
Expected: parses; ui tests still pass (2).

- [ ] **Step 5: Commit**

```bash
git add web/js/ui.js web/index.html web/css/styles.css
git commit -m "feat(ui): add agent chat view, compose dialog, and test/agent controls"
```

---

## Task 7: `app.js` — wire the connection test + agent chat (impure)

**Files:** Modify `web/js/app.js`.

> Verification: `node --check` + full suite (DOM/live wiring verified in the manual smoke task).

- [ ] **Step 1: Add the agent import**

Change the imports block to also import the agent module. After the existing `import * as features ...` line add:
```javascript
import * as agent from './agent.js';
```

- [ ] **Step 2: Add chat state + helpers near the top of the module (after `let cfg = null;`)**

```javascript
let chatHistory = [{ role: 'system', content: agent.AGENT_SYSTEM_PROMPT }];
let chatBusy = false;

function splitAddrs(s) {
  return (s || '').split(',').map((x) => x.trim()).filter(Boolean);
}
```

- [ ] **Step 3: Add the connection-test handler**

Add this function (anywhere among the other handlers):
```javascript
async function testConnection() {
  ui.showBanner('Testing connections…');
  const results = [];
  // vLLM
  try {
    await llm.ping(cfg.vllm);
    results.push('vLLM: OK');
  } catch (e) {
    results.push(`vLLM: FAILED — ${e.message}`);
  }
  // Microsoft Graph (requires sign-in)
  if (!auth.getAccount()) {
    results.push('Microsoft: sign in first to test Graph');
  } else {
    try {
      const token = await auth.getToken();
      const me = await graph.getMe(token);
      results.push(`Microsoft: OK (${me.userPrincipalName || me.mail || me.displayName || 'signed in'})`);
    } catch (e) {
      results.push(`Microsoft: FAILED — ${e.message}`);
    }
  }
  const failed = results.some((r) => r.includes('FAILED'));
  ui.showBanner(results.join('   |   '), failed);
}
```

- [ ] **Step 4: Add the agent tool executor + chat handlers**

```javascript
function makeToolExecutor(token) {
  return async (name, args) => {
    if (name === 'list_inbox') {
      const top = Math.min(Number(args.top) || 15, 50);
      return graph.listInbox(token, { top, search: args.search });
    }
    if (name === 'get_message') {
      const m = await graph.getMessage(token, args.id);
      return {
        id: m.id,
        subject: m.subject || '(no subject)',
        from: m.from?.emailAddress?.address || '',
        bodyText: graph.extractMessageBodyText(m),
      };
    }
    if (name === 'propose_email') {
      ui.openComposeDialog(
        { mode: 'new', to: args.to || '', subject: args.subject || '', body: args.body || '' },
        {
          onSend: (d) => withToken(async (t) => { await graph.sendMail(t, { to: splitAddrs(d.to), subject: d.subject, bodyText: d.body }); ui.showBanner('Sent (queued by Outlook).'); }),
          onSaveDraft: (d) => withToken(async (t) => { await graph.createDraft(t, { to: splitAddrs(d.to), subject: d.subject, bodyText: d.body }); ui.showBanner('Saved to Outlook Drafts.'); }),
        },
      );
      return { status: 'draft_shown', note: 'A new-email draft was shown to the user to review and send.' };
    }
    if (name === 'propose_reply') {
      ui.openComposeDialog(
        { mode: 'reply', body: args.body || '' },
        {
          onSend: (d) => withToken(async (t) => { await graph.replyToMessage(t, args.message_id, d.body); ui.showBanner('Reply sent (queued by Outlook).'); }),
        },
      );
      return { status: 'draft_shown', note: 'A reply draft was shown to the user to review and send.' };
    }
    return { error: `Unknown tool: ${name}` };
  };
}

function showAgent() {
  ui.setAgentActive(true);
  ui.renderChat(chatHistory, onChatSend, chatBusy);
}

function onChatSend(text) {
  if (chatBusy) return;
  chatHistory.push({ role: 'user', content: text });
  chatBusy = true;
  ui.renderChat(chatHistory, onChatSend, true);
  withToken(async (token) => {
    const deps = {
      chatWithTools: (messages, tools) => llm.chatWithTools(messages, tools, cfg.vllm),
      executeTool: makeToolExecutor(token),
    };
    try {
      const out = await agent.runAgentTurn(chatHistory, deps);
      chatHistory = out.messages;
      // If the turn ended with no visible text (e.g. it opened a compose dialog), give feedback.
      if (!out.reply || !out.reply.trim()) {
        chatHistory.push({ role: 'assistant', content: 'Done — check the draft dialog if one opened, or ask me anything else.' });
      }
    } catch (e) {
      chatHistory.push({ role: 'assistant', content: `Error: ${e.message}` });
    } finally {
      chatBusy = false;
      ui.renderChat(chatHistory, onChatSend, false);
    }
  });
}
```

> Note: `chatWithTools` is bound with `cfg.vllm` per call. The tool executor's send/reply paths use
> `withToken` (defined in the MVP code) so token refresh + error banners are handled consistently.

- [ ] **Step 5: Wire the two new buttons in `main()`**

In `main()`, alongside the other `ui.els.*().addEventListener(...)` lines (after the `refresh`/`newEmail` wiring), add:
```javascript
  ui.els.test().addEventListener('click', testConnection);
  ui.els.agent().addEventListener('click', () => {
    if (ui.els.agent().classList.contains('active')) {
      // toggle back to inbox detail
      ui.setAgentActive(false);
      ui.els.detail().innerHTML = '';
    } else {
      showAgent();
    }
  });
```

> The agent button toggles the chat into the detail pane; clicking it again clears the chat view.
> Opening a message (existing `openMessage`) naturally replaces the detail pane with the message and
> the chat history is preserved in `chatHistory`, so re-clicking 💬 Agent restores the conversation.
> When the agent button is toggled off it also clears the `active` state.

- [ ] **Step 6: Confirm parse + full suite**

Run: `node --check web/js/app.js && echo ok` then `node --test web/tests/*.test.js`
Expected: `ok`; all tests pass, `# fail 0` (37 baseline + 3 llm + 1 graph + 11 agent = 52).

- [ ] **Step 7: Commit**

```bash
git add web/js/app.js
git commit -m "feat(app): wire connection test and Phase-2 agent chat with tool executor"
```

---

## Task 8: Manual smoke test (Phase 2 + connection test)

**Files:** none.

> Requires a configured `web/config.json`, the Azure app registration, and vLLM CORS — same prerequisites as the MVP smoke test. No NEW Azure scopes are needed (email-only agent).

- [ ] **Step 1: Full automated suite green**

Run: `node --test web/tests/*.test.js`
Expected: all pass, `# fail 0` (expected 52).

- [ ] **Step 2: Launch + sign in** (PowerShell or `python -m http.server 5500 --directory web`).

- [ ] **Step 3: Connection test** — click **Test connection**.
Expected: banner shows `vLLM: OK` and `Microsoft: OK (you@company.com)`. If either fails, the message names which and why (use it to fix config/CORS/consent).

- [ ] **Step 4: Agent — read/summarize** — click **💬 Agent**, ask "summarize my latest email."
Expected: the agent calls `list_inbox`/`get_message` under the hood and returns a summary in the chat.

- [ ] **Step 5: Agent — propose reply** — ask "reply to the message from <someone> saying I'll attend."
Expected: a reply compose dialog opens prefilled; on **Send** the banner shows "Reply sent (queued by Outlook)"; verify in Outlook Sent. The chat persists when the dialog closes.

- [ ] **Step 6: Agent — propose new email** — ask "write an email to <addr> asking for the Q3 report."
Expected: a new-email compose dialog opens prefilled (To/Subject/Body); **Send** or **Save to Drafts** works; verify in Outlook.

- [ ] **Step 7: Toggle back** — click **💬 Agent** again (clears chat view) and confirm the Inbox/buttons still work; re-open Agent and confirm the conversation is preserved.

- [ ] **Step 8: Record results / commit any fixes.** When all pass:
```bash
git commit --allow-empty -m "test: complete Phase 2 agent + connection-test smoke checklist"
```

---

## Done — Phase 2 complete

Agent chat (email-only, tool-calling, human-in-the-loop) and the connection test are implemented and
unit-tested where logic is pure. Future increments (Calendar, Files, Teams) follow the same pattern:
add Graph scopes + admin consent, extend `graph.js`, add tool schemas in `agent.js`, and add a tool
branch in `makeToolExecutor`.
