# Portable Cowork MVP Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a portable, zero-install, browser-only web app that connects the company's internal vLLM to Microsoft Outlook (Graph) so a user can summarize inbox mail, draft new mail, and AI-reply to mail.

**Architecture:** Pure client-side SPA (no backend). Vanilla ES-module JS + vendored MSAL.js. Three direct-from-browser integrations: Microsoft Entra (OAuth auth-code + PKCE, no secret), Microsoft Graph (mail), and the company vLLM (OpenAI-compatible chat). Code is split into single-purpose modules; **pure logic is separated from side effects** so it can be unit-tested in Node, while browser/DOM/network shells are verified by a manual smoke checklist. Served locally via a PowerShell `HttpListener` script (primary) or `python -m http.server` (alternative) — no `.exe`, no install for end users.

**Tech Stack:** HTML5, CSS, vanilla JavaScript (ES modules), `@azure/msal-browser` (vendored), Microsoft Graph REST v1.0, OpenAI-compatible vLLM REST. Dev-only test tooling: Node's built-in `node --test` + `node:assert/strict` (no npm packages installed).

**Reference spec:** `docs/superpowers/specs/2026-06-07-portable-cowork-design.md`

---

## Post-implementation corrections (applied during subagent-driven execution)

The code blocks below have already been updated to reflect these review-driven fixes; this note
records them so the plan and the committed code stay in sync:

1. **Test runner:** `npm test` / suite runs use `node --test web/tests/*.test.js` (the glob form);
   the bare directory form errors on Node 24.
2. **`validateConfig` rejects `REPLACE_WITH*` placeholders** (Task 2) via an `isMissing` helper, so
   the shipped `config.json` template routes a first-run user to Settings instead of failing inside
   MSAL. Adds a placeholder regression test (config tests: 6).
3. **`app.js` `withToken` does not re-throw** (Task 15) — prevents unhandled promise rejections in
   fire-and-forget handlers; the unused `getConfig` import was removed.
4. **`parseDraftOutput` hardened** (Task 10) to tolerate preamble, markdown-bold `**Subject:**`, and
   code-fence-wrapped LLM output. Adds 3 regression tests (features tests: 11).
5. **`parseMessageList` surfaces `isRead`** (Task 7) and `renderMessageList` applies the `unread`
   class (Task 14), making the `.message-item.unread` style functional. Adds 1 graph test (graph
   tests: 10).
6. **PowerShell launcher hardened** (Task 16) against percent-encoded path traversal (`GetFullPath` +
   root-prefix containment check) with per-request `try/catch` so one bad request can't stop the server.
7. **`index.html`** (Task 13) gains an explanatory comment for the deliberately-broad CSP
   `connect-src`, plus `role="alert" aria-live="polite"` on the banner and `aria-label="Settings"`
   on the gear button.
8. **`config.json` lives inside `web/`** (Tasks 3/4/16), not the repo root. A browser `fetch`
   resolves against the document base URL (`http://localhost:5500/`), and both launchers serve
   `web/` as the web root — so the file the browser fetches must be `web/config.json` (fetched as
   `config.json`). The PowerShell launcher reads the port from `web/config.json`. Verified live:
   `GET /config.json` → 200. (A root-level `config.json` 404'd under both launchers.)

Full automated suite after all corrections: **37 tests, 0 failing.** First-run serve check verified
(`config.json` and `index.html` both return 200 from `python -m http.server --directory web`).

---

## Conventions used in this plan

- **Pure functions** (no `fetch`, no DOM, no globals) live in the same module as their impure
  siblings but are exported separately so Node can import and test them.
- **Impure shells** (functions that call `fetch`, MSAL, or touch the DOM) get complete code
  but are verified via the **manual smoke checklist** in Task 18, not unit tests, because they
  require live Microsoft/vLLM services or a browser.
- Run a single test file with: `node --test web/tests/<name>.test.js`
- Commit after every task with the exact message shown.
- Default local app port is **5500** (configurable via `config.json` → `app.port`).

---

## File Structure (created across tasks)

```
portable-cowork/
├─ package.json                  ← Task 1  ({"type":"module"} so Node treats .js as ESM; dev-only)
├─ .gitignore                    ← Task 1
├─ README.txt                    ← Task 17
├─ Start (Windows).ps1           ← Task 16 (PowerShell static server launcher; reads web/config.json)
├─ start-python.txt              ← Task 17 (Python launcher command)
└─ web/
   ├─ index.html                 ← Task 13
   ├─ config.json                ← Task 4  (default/template config — MUST be inside web/ so the browser can fetch it)
   ├─ css/styles.css             ← Task 13
   ├─ js/
   │  ├─ config.js               ← Tasks 2-3  (config load + merge + validate)
   │  ├─ llm.js                  ← Tasks 5-6  (vLLM client)
   │  ├─ graph.js                ← Tasks 7-8  (Microsoft Graph client)
   │  ├─ auth.js                 ← Task 9     (MSAL wrapper)
   │  ├─ features.js             ← Tasks 10-11 (summarize/draft/reply orchestration)
   │  ├─ ui.js                   ← Tasks 12-14 (DOM render + helpers)
   │  └─ app.js                  ← Task 15    (bootstrap wiring)
   ├─ vendor/
   │  └─ msal-browser.min.js     ← Task 9     (vendored MSAL, downloaded once)
   └─ tests/
      ├─ smoke.test.js           ← Task 1
      ├─ config.test.js          ← Task 2
      ├─ llm.test.js             ← Task 5
      ├─ graph.test.js           ← Task 7
      ├─ auth.test.js            ← Task 9
      ├─ features.test.js        ← Tasks 10-11
      └─ ui.test.js              ← Task 12
```

---

## Task 1: Project scaffolding + test harness

**Files:**
- Create: `package.json`
- Create: `.gitignore`
- Create: `web/tests/smoke.test.js`
- Create directories: `web/css`, `web/js`, `web/vendor`, `web/tests`

- [ ] **Step 1: Initialize git (if not already a repo)**

Run:
```bash
cd /Users/steventsai/Documents/Claude_Project/portable-cowork
git init
```
Expected: `Initialized empty Git repository...` (or it already exists — fine).

- [ ] **Step 2: Create directory structure**

Run:
```bash
mkdir -p web/css web/js web/vendor web/tests
```
Expected: no output.

- [ ] **Step 3: Create `package.json`**

Create `package.json`:
```json
{
  "name": "portable-cowork",
  "version": "0.1.0",
  "private": true,
  "type": "module",
  "description": "Portable browser-only AI assistant connecting company vLLM to Outlook via Microsoft Graph. Dev-only metadata; not shipped to end users.",
  "scripts": {
    "test": "node --test web/tests/*.test.js"
  }
}
```

- [ ] **Step 4: Create `.gitignore`**

Create `.gitignore`:
```
.DS_Store
node_modules/
*.log
```

- [ ] **Step 5: Write a smoke test to prove `node --test` works**

Create `web/tests/smoke.test.js`:
```javascript
import test from 'node:test';
import assert from 'node:assert/strict';

test('node test runner works', () => {
  assert.equal(1 + 1, 2);
});
```

- [ ] **Step 6: Run the smoke test**

Run: `node --test web/tests/smoke.test.js`
Expected: PASS — output contains `# pass 1` and `# fail 0`.

- [ ] **Step 7: Commit**

```bash
git add package.json .gitignore web/tests/smoke.test.js
git commit -m "chore: scaffold portable-cowork project and node test harness"
```

---

## Task 2: `config.js` — pure config logic (resolve / merge / validate)

**Files:**
- Create: `web/js/config.js`
- Test: `web/tests/config.test.js`

- [ ] **Step 1: Write the failing tests**

Create `web/tests/config.test.js`:
```javascript
import test from 'node:test';
import assert from 'node:assert/strict';
import { resolveVllmBaseUrl, mergeConfig, validateConfig } from '../js/config.js';

test('resolveVllmBaseUrl prefers explicit baseUrl, trims trailing slash', () => {
  assert.equal(resolveVllmBaseUrl({ baseUrl: 'http://h:8000/v1/' }), 'http://h:8000/v1');
});

test('resolveVllmBaseUrl builds from host+port when baseUrl empty', () => {
  assert.equal(resolveVllmBaseUrl({ baseUrl: '', host: 'gpu1', port: 8000 }), 'http://gpu1:8000/v1');
});

test('mergeConfig overrides win and merge per section', () => {
  const file = { microsoft: { tenantId: 'A', clientId: 'B' }, vllm: { model: 'm', port: 8000 } };
  const ov = { microsoft: { clientId: 'OVERRIDE' }, vllm: { model: 'm2' } };
  const out = mergeConfig(file, ov);
  assert.equal(out.microsoft.tenantId, 'A');
  assert.equal(out.microsoft.clientId, 'OVERRIDE');
  assert.equal(out.vllm.model, 'm2');
  assert.equal(out.vllm.port, 8000);
});

test('validateConfig lists missing required fields', () => {
  const missing = validateConfig({ microsoft: { tenantId: '', clientId: 'x', redirectUri: 'y' }, vllm: { baseUrl: '', host: '', port: '', model: '' } });
  assert.ok(missing.some((m) => m.includes('tenantId')));
  assert.ok(missing.some((m) => m.includes('vllm')));
});

test('validateConfig returns empty when complete', () => {
  const ok = validateConfig({
    microsoft: { tenantId: 't', clientId: 'c', redirectUri: 'r' },
    vllm: { baseUrl: 'http://h:8000/v1', model: 'm' },
  });
  assert.deepEqual(ok, []);
});

test('validateConfig treats REPLACE_WITH* placeholders as missing', () => {
  const missing = validateConfig({
    microsoft: { tenantId: 'REPLACE_WITH_TENANT_ID', clientId: 'REPLACE_WITH_CLIENT_ID', redirectUri: 'http://localhost:5500' },
    vllm: { host: 'REPLACE_WITH_VLLM_HOST', port: 8000, baseUrl: '', model: 'REPLACE_WITH_MODEL_ID' },
  });
  assert.ok(missing.some((m) => m.includes('tenantId')));
  assert.ok(missing.some((m) => m.includes('clientId')));
  assert.ok(missing.some((m) => m.includes('vllm')));
  assert.ok(missing.some((m) => m.includes('model')));
});
```

> Note: the placeholder test makes 6 config tests total. `isMissing` (a small helper above
> `validateConfig`) treats values starting with `REPLACE_WITH` as missing so the shipped
> `config.json` template routes a first-run user to the Settings screen instead of failing
> opaquely inside MSAL.

- [ ] **Step 2: Run tests to verify they fail**

Run: `node --test web/tests/config.test.js`
Expected: FAIL — cannot find module `../js/config.js` / exports undefined.

- [ ] **Step 3: Write the pure config functions**

Create `web/js/config.js`:
```javascript
// config.js — single source of truth for runtime configuration.
// Pure helpers (below) are unit-tested; loader/saver (later task) touch fetch + localStorage.

export function resolveVllmBaseUrl(vllm = {}) {
  const explicit = (vllm.baseUrl || '').trim();
  if (explicit) return explicit.replace(/\/+$/, '');
  const host = (vllm.host || '').trim();
  const port = vllm.port;
  return `http://${host}:${port}/v1`;
}

export function mergeConfig(fileConfig = {}, overrides = {}) {
  const out = {};
  const sections = new Set([...Object.keys(fileConfig), ...Object.keys(overrides)]);
  for (const key of sections) {
    const a = fileConfig[key];
    const b = overrides[key];
    if (a && b && typeof a === 'object' && typeof b === 'object' && !Array.isArray(a) && !Array.isArray(b)) {
      out[key] = { ...a, ...b };
    } else {
      out[key] = b !== undefined ? b : a;
    }
  }
  return out;
}

function isMissing(v) {
  return !v || (typeof v === 'string' && v.startsWith('REPLACE_WITH'));
}

export function validateConfig(cfg = {}) {
  const missing = [];
  const ms = cfg.microsoft || {};
  if (isMissing(ms.tenantId)) missing.push('microsoft.tenantId is required');
  if (isMissing(ms.clientId)) missing.push('microsoft.clientId is required');
  if (isMissing(ms.redirectUri)) missing.push('microsoft.redirectUri is required');
  const vllm = cfg.vllm || {};
  const explicit = (vllm.baseUrl || '').trim();
  const base = resolveVllmBaseUrl(vllm);
  const hostMissing = !explicit && isMissing(vllm.host);
  if (hostMissing || !/^https?:\/\/.+/.test(base) || base.includes('://:') || base.includes('REPLACE_WITH')) {
    missing.push('vllm baseUrl (or host+port) is required');
  }
  if (isMissing(vllm.model)) missing.push('vllm.model is required');
  return missing;
}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `node --test web/tests/config.test.js`
Expected: PASS — `# pass 5`, `# fail 0`.

- [ ] **Step 5: Commit**

```bash
git add web/js/config.js web/tests/config.test.js
git commit -m "feat(config): add pure config resolve/merge/validate with tests"
```

---

## Task 3: `config.js` — browser loader/saver (impure)

**Files:**
- Modify: `web/js/config.js` (append loader/saver)

> Verification: manual (uses `fetch` + `localStorage`, exercised in Task 18 smoke test). No unit test.

- [ ] **Step 1: Append the loader/saver to `web/js/config.js`**

Append to `web/js/config.js`:
```javascript

// ---- Browser-only loader/saver (verified via manual smoke test) ----

const OVERRIDES_KEY = 'portable-cowork:config-overrides';
let _cache = null;

export function getOverrides() {
  try {
    return JSON.parse(localStorage.getItem(OVERRIDES_KEY)) || {};
  } catch {
    return {};
  }
}

export function saveOverrides(overrides) {
  localStorage.setItem(OVERRIDES_KEY, JSON.stringify(overrides || {}));
  _cache = null; // force reload on next getConfig
}

export async function loadConfig() {
  const res = await fetch('config.json', { cache: 'no-store' });
  if (!res.ok) throw new Error(`Could not load config.json (HTTP ${res.status})`);
  const fileConfig = await res.json();
  _cache = mergeConfig(fileConfig, getOverrides());
  return _cache;
}

export function getConfig() {
  if (!_cache) throw new Error('Config not loaded yet — call loadConfig() first');
  return _cache;
}
```

> Note: `config.json` MUST live INSIDE the served `web/` directory. A browser `fetch` resolves
> relative to the document base URL (`http://localhost:5500/`), NOT the module's path — so the app
> fetches `config.json` (served from `web/config.json`). A `../config.json` would resolve to the
> server root and 404, since both launchers serve `web/` as the web root.

- [ ] **Step 2: Re-run existing config tests (ensure no regression)**

Run: `node --test web/tests/config.test.js`
Expected: PASS — still `# pass 5`, `# fail 0` (pure tests unaffected by appended impure code).

- [ ] **Step 3: Commit**

```bash
git add web/js/config.js
git commit -m "feat(config): add browser config loader and localStorage overrides"
```

---

## Task 4: Default `config.json`

**Files:**
- Create: `web/config.json`  (MUST be inside the served `web/` dir so the browser can fetch it)

> Verification: manual (a static data file). No unit test.

- [ ] **Step 1: Create `web/config.json`**

Create `web/config.json`:
```json
{
  "microsoft": {
    "tenantId": "REPLACE_WITH_TENANT_ID",
    "clientId": "REPLACE_WITH_CLIENT_ID",
    "redirectUri": "http://localhost:5500",
    "scopes": ["User.Read", "Mail.Read", "Mail.Send", "Mail.ReadWrite"]
  },
  "vllm": {
    "host": "REPLACE_WITH_VLLM_HOST",
    "port": 8000,
    "baseUrl": "",
    "apiKey": "",
    "model": "REPLACE_WITH_MODEL_ID"
  },
  "app": {
    "port": 5500,
    "inboxPageSize": 25
  }
}
```

- [ ] **Step 2: Verify it is valid JSON**

Run: `node -e "JSON.parse(require('fs').readFileSync('web/config.json','utf8')); console.log('valid json')"`
Expected: `valid json`

- [ ] **Step 3: Commit**

```bash
git add web/config.json
git commit -m "feat(config): add default config.json template"
```

---

## Task 5: `llm.js` — pure request builder + response parser

**Files:**
- Create: `web/js/llm.js`
- Test: `web/tests/llm.test.js`

- [ ] **Step 1: Write the failing tests**

Create `web/tests/llm.test.js`:
```javascript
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
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `node --test web/tests/llm.test.js`
Expected: FAIL — module `../js/llm.js` not found.

- [ ] **Step 3: Write the pure functions**

Create `web/js/llm.js`:
```javascript
// llm.js — OpenAI-compatible client for the company vLLM endpoint.
import { resolveVllmBaseUrl } from './config.js';

export function buildChatRequest(messages, opts = {}, vllm = {}) {
  const headers = { 'Content-Type': 'application/json' };
  if (vllm.apiKey) headers.Authorization = `Bearer ${vllm.apiKey}`;
  const body = {
    model: vllm.model,
    messages,
    temperature: opts.temperature ?? 0.3,
    stream: false,
  };
  return {
    url: `${resolveVllmBaseUrl(vllm)}/chat/completions`,
    method: 'POST',
    headers,
    body: JSON.stringify(body),
  };
}

export function parseChatResponse(json) {
  const content = json?.choices?.[0]?.message?.content;
  if (typeof content !== 'string') throw new Error('vLLM returned no choices/content');
  return content;
}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `node --test web/tests/llm.test.js`
Expected: PASS — `# pass 6`, `# fail 0`.

- [ ] **Step 5: Commit**

```bash
git add web/js/llm.js web/tests/llm.test.js
git commit -m "feat(llm): add pure vLLM request builder and response parser with tests"
```

---

## Task 6: `llm.js` — `chat()` network shell (impure)

**Files:**
- Modify: `web/js/llm.js` (append `chat`)

> Verification: manual (uses `fetch`). Exercised in Task 18.

- [ ] **Step 1: Append `chat()` to `web/js/llm.js`**

Append to `web/js/llm.js`:
```javascript

// ---- Network shell (verified via manual smoke test) ----

export async function chat(messages, opts = {}, vllm = {}) {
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
  return parseChatResponse(await res.json());
}
```

- [ ] **Step 2: Re-run llm tests (no regression)**

Run: `node --test web/tests/llm.test.js`
Expected: PASS — still `# pass 6`, `# fail 0`.

- [ ] **Step 3: Commit**

```bash
git add web/js/llm.js
git commit -m "feat(llm): add chat() network shell with friendly error messages"
```

---

## Task 7: `graph.js` — pure request builders + parsers

**Files:**
- Create: `web/js/graph.js`
- Test: `web/tests/graph.test.js`

- [ ] **Step 1: Write the failing tests**

Create `web/tests/graph.test.js`:
```javascript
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

test('parseMessageList maps to summary shape', () => {
  const json = { value: [{ id: '1', subject: 'Hi', from: { emailAddress: { address: 'a@b.com' } }, receivedDateTime: '2026-01-01T00:00:00Z', bodyPreview: 'p' }] };
  const out = parseMessageList(json);
  assert.deepEqual(out, [{ id: '1', subject: 'Hi', from: 'a@b.com', receivedDateTime: '2026-01-01T00:00:00Z', bodyPreview: 'p' }]);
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
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `node --test web/tests/graph.test.js`
Expected: FAIL — module `../js/graph.js` not found.

- [ ] **Step 3: Write the pure functions**

Create `web/js/graph.js`:
```javascript
// graph.js — Microsoft Graph (Outlook mail) client.
// Pure request builders/parsers are unit-tested; network shells (next task) use fetch.

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';
const TEXT_BODY_HEADER = { Prefer: 'outlook.body-content-type="text"' };
const LIST_SELECT = 'id,subject,from,receivedDateTime,bodyPreview,isRead';
const MSG_SELECT = 'id,subject,from,toRecipients,receivedDateTime,body';

function recipients(addresses = []) {
  return addresses
    .map((a) => (a || '').trim())
    .filter(Boolean)
    .map((address) => ({ emailAddress: { address } }));
}

export function buildListInboxRequest({ top = 25, search } = {}) {
  let url = `${GRAPH_BASE}/me/mailFolders/inbox/messages?$top=${top}&$select=${LIST_SELECT}`;
  if (search) {
    // Graph rejects $search combined with $orderby on messages — search returns relevance order.
    url += `&$search=${encodeURIComponent(`"${search}"`)}`;
  } else {
    url += `&$orderby=receivedDateTime%20desc`;
  }
  return { url, method: 'GET', headers: { ...TEXT_BODY_HEADER } };
}

export function parseMessageList(json) {
  return (json?.value || []).map((m) => ({
    id: m.id,
    subject: m.subject || '(no subject)',
    from: m.from?.emailAddress?.address || '',
    receivedDateTime: m.receivedDateTime || '',
    bodyPreview: m.bodyPreview || '',
    isRead: Boolean(m.isRead),
  }));
}

export function buildGetMessageRequest(id) {
  return {
    url: `${GRAPH_BASE}/me/messages/${encodeURIComponent(id)}?$select=${MSG_SELECT}`,
    method: 'GET',
    headers: { ...TEXT_BODY_HEADER },
  };
}

export function extractMessageBodyText(message) {
  const body = message?.body || {};
  const content = body.content || '';
  if (body.contentType === 'html') {
    return content.replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ');
  }
  return content;
}

export function buildSendMailBody({ to = [], cc = [], subject = '', bodyText = '' }) {
  return {
    message: {
      subject,
      body: { contentType: 'Text', content: bodyText },
      toRecipients: recipients(to),
      ...(cc.length ? { ccRecipients: recipients(cc) } : {}),
    },
    saveToSentItems: true,
  };
}

export function buildDraftBody({ to = [], cc = [], subject = '', bodyText = '' }) {
  return {
    subject,
    body: { contentType: 'Text', content: bodyText },
    toRecipients: recipients(to),
    ...(cc.length ? { ccRecipients: recipients(cc) } : {}),
  };
}

export function buildReplyBody(comment) {
  return { comment };
}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `node --test web/tests/graph.test.js`
Expected: PASS — `# pass 9`, `# fail 0`.

- [ ] **Step 5: Commit**

```bash
git add web/js/graph.js web/tests/graph.test.js
git commit -m "feat(graph): add pure Graph request builders and parsers with tests"
```

---

## Task 8: `graph.js` — network shells (impure)

**Files:**
- Modify: `web/js/graph.js` (append fetch wrappers)

> Verification: manual (uses `fetch` + live token). Exercised in Task 18.

- [ ] **Step 1: Append the network shells to `web/js/graph.js`**

Append to `web/js/graph.js`:
```javascript

// ---- Network shells (verified via manual smoke test) ----

async function graphFetch(token, { url, method, headers = {} }, jsonBody) {
  const opts = { method, headers: { ...headers, Authorization: `Bearer ${token}` } };
  if (jsonBody !== undefined) {
    opts.headers['Content-Type'] = 'application/json';
    opts.body = JSON.stringify(jsonBody);
  }
  const res = await fetch(url, opts);
  if (!res.ok) {
    const text = await res.text().catch(() => '');
    throw new Error(`Graph error ${res.status}: ${text.slice(0, 300)}`);
  }
  // 202 (sendMail/reply) and 204 have no JSON body.
  if (res.status === 202 || res.status === 204) return null;
  return res.json();
}

export async function listInbox(token, opts = {}) {
  const json = await graphFetch(token, buildListInboxRequest(opts));
  return parseMessageList(json);
}

export async function getMessage(token, id) {
  return graphFetch(token, buildGetMessageRequest(id));
}

export async function sendMail(token, mail) {
  await graphFetch(token, { url: 'https://graph.microsoft.com/v1.0/me/sendMail', method: 'POST' }, buildSendMailBody(mail));
  return { queued: true };
}

export async function createDraft(token, mail) {
  return graphFetch(token, { url: 'https://graph.microsoft.com/v1.0/me/messages', method: 'POST' }, buildDraftBody(mail));
}

export async function replyToMessage(token, id, comment) {
  await graphFetch(
    token,
    { url: `https://graph.microsoft.com/v1.0/me/messages/${encodeURIComponent(id)}/reply`, method: 'POST' },
    buildReplyBody(comment),
  );
  return { queued: true };
}
```

- [ ] **Step 2: Re-run graph tests (no regression)**

Run: `node --test web/tests/graph.test.js`
Expected: PASS — still `# pass 9`, `# fail 0`.

- [ ] **Step 3: Commit**

```bash
git add web/js/graph.js
git commit -m "feat(graph): add Graph network shells (list/get/send/draft/reply)"
```

---

## Task 9: `auth.js` — MSAL config (pure) + wrapper (impure) + vendor MSAL

**Files:**
- Create: `web/js/auth.js`
- Create: `web/vendor/msal-browser.min.js` (downloaded)
- Test: `web/tests/auth.test.js`

- [ ] **Step 1: Write the failing test for the pure helper**

Create `web/tests/auth.test.js`:
```javascript
import test from 'node:test';
import assert from 'node:assert/strict';
import { buildMsalConfig } from '../js/auth.js';

test('buildMsalConfig maps tenant to authority and uses sessionStorage', () => {
  const cfg = buildMsalConfig({ tenantId: 'TENANT', clientId: 'CLIENT', redirectUri: 'http://localhost:5500' });
  assert.equal(cfg.auth.clientId, 'CLIENT');
  assert.equal(cfg.auth.authority, 'https://login.microsoftonline.com/TENANT');
  assert.equal(cfg.auth.redirectUri, 'http://localhost:5500');
  assert.equal(cfg.cache.cacheLocation, 'sessionStorage');
});
```

- [ ] **Step 2: Run test to verify it fails**

Run: `node --test web/tests/auth.test.js`
Expected: FAIL — module `../js/auth.js` not found.

- [ ] **Step 3: Write `auth.js` (pure helper + impure MSAL wrapper)**

Create `web/js/auth.js`:
```javascript
// auth.js — Microsoft Entra sign-in via MSAL.js (OAuth auth-code + PKCE, no secret).
// MSAL is loaded as a global (window.msal) from the vendored script in index.html.
// buildMsalConfig is pure and unit-tested; the rest are verified via manual smoke test.

export function buildMsalConfig({ tenantId, clientId, redirectUri }) {
  return {
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
      redirectUri,
    },
    cache: {
      cacheLocation: 'sessionStorage',
      storeAuthStateInCookie: false,
    },
  };
}

// ---- MSAL wrapper (verified via manual smoke test) ----

let _pca = null;
let _scopes = [];

export async function initAuth(microsoftConfig) {
  // window.msal comes from web/vendor/msal-browser.min.js (loaded in index.html)
  _pca = new msal.PublicClientApplication(buildMsalConfig(microsoftConfig));
  await _pca.initialize();
  await _pca.handleRedirectPromise();
  _scopes = microsoftConfig.scopes || [];
}

export function getAccount() {
  const accounts = _pca ? _pca.getAllAccounts() : [];
  return accounts[0] || null;
}

export async function signIn() {
  const result = await _pca.loginPopup({ scopes: _scopes });
  if (result?.account) _pca.setActiveAccount(result.account);
  return getAccount();
}

export async function signOut() {
  const account = getAccount();
  await _pca.logoutPopup({ account });
}

export async function getToken() {
  const account = getAccount();
  if (!account) throw new Error('Not signed in');
  try {
    const res = await _pca.acquireTokenSilent({ account, scopes: _scopes });
    return res.accessToken;
  } catch (e) {
    // Silent failed (expired refresh token / consent / conditional access) -> interactive.
    const res = await _pca.acquireTokenPopup({ account, scopes: _scopes });
    return res.accessToken;
  }
}
```

- [ ] **Step 4: Run test to verify it passes**

Run: `node --test web/tests/auth.test.js`
Expected: PASS — `# pass 1`, `# fail 0`.

- [ ] **Step 5: Download and vendor MSAL.js**

MSAL is served from Microsoft's CDN at `https://alcdn.msauth.net/browser/<version>/js/msal-browser.min.js`.
The API used by `auth.js` (`PublicClientApplication`, `initialize`, `handleRedirectPromise`,
`acquireTokenSilent`, `loginPopup`) is stable across MSAL v2/v3/v5, so any recent version works.

Run (try a recent version):
```bash
curl -fL -o web/vendor/msal-browser.min.js https://alcdn.msauth.net/browser/3.27.0/js/msal-browser.min.js
```

Then verify the download is the real library (not a 404/error page) by checking for the
actual API symbol:
```bash
test -s web/vendor/msal-browser.min.js && grep -q "PublicClientApplication" web/vendor/msal-browser.min.js && echo "msal vendored ok"
```
Expected: `msal vendored ok`

> If `curl` fails (`-f` makes it error on HTTP 404) or the grep does not print `msal vendored ok`,
> the version string is wrong/unavailable. Fix by either: (a) retry with another version, e.g.
> `2.38.4` or the current latest from https://www.npmjs.com/package/@azure/msal-browser, or
> (b) on any machine with npm, run `npm pack @azure/msal-browser`, extract, and copy
> `package/lib/msal-browser.min.js` to `web/vendor/msal-browser.min.js`. This is the only network
> download in the build; the file is committed so the app stays fully offline/portable.

- [ ] **Step 6: Commit**

```bash
git add web/js/auth.js web/tests/auth.test.js web/vendor/msal-browser.min.js
git commit -m "feat(auth): add MSAL config helper + sign-in wrapper, vendor msal-browser"
```

---

## Task 10: `features.js` — pure prompt builders + draft parser

**Files:**
- Create: `web/js/features.js`
- Test: `web/tests/features.test.js`

- [ ] **Step 1: Write the failing tests**

Create `web/tests/features.test.js`:
```javascript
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
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `node --test web/tests/features.test.js`
Expected: FAIL — module `../js/features.js` not found.

- [ ] **Step 3: Write the pure functions**

Create `web/js/features.js`:
```javascript
// features.js — orchestration of the 3 MVP actions.
// Pure prompt builders/parsers (unit-tested) + thin async orchestrators that take injected
// dependencies (also unit-tested with fakes, next task).

export function buildSummaryPrompt(message) {
  return [
    { role: 'system', content: 'You are an assistant that summarizes work emails. Reply with 2-4 concise bullet points capturing the key points and any action items. Do not add a preamble.' },
    { role: 'user', content: `Summarize this email.\n\nSubject: ${message.subject}\nFrom: ${message.from}\n\n${message.bodyText}` },
  ];
}

export function buildDraftPrompt(instruction) {
  return [
    { role: 'system', content: 'You write professional work emails. Output the email in exactly this format:\nSubject: <subject line>\n\n<email body>\nDo not add commentary before or after.' },
    { role: 'user', content: `Write an email based on this instruction:\n${instruction}` },
  ];
}

export function parseDraftOutput(text) {
  let cleaned = (text || '').trim();
  // Unwrap a surrounding code fence (``` or ```lang ... ```).
  const fence = cleaned.match(/^```[^\n]*\n([\s\S]*?)\n?```$/);
  if (fence) cleaned = fence[1].trim();
  // Find the first line that looks like a Subject: header, allowing markdown emphasis and
  // dropping any preamble the model added before it. Body is everything after that line.
  const lines = cleaned.split('\n');
  for (let i = 0; i < lines.length; i++) {
    const m = lines[i].match(/^\s*\**\s*subject\s*\**\s*:\s*\**\s*(.*?)\s*\**\s*$/i);
    if (m) {
      return { subject: m[1].trim(), body: lines.slice(i + 1).join('\n').trim() };
    }
  }
  return { subject: '', body: cleaned };
}

export function buildReplyPrompt(originalMessage, intent) {
  const intentLine = intent ? `Your reply should: ${intent}` : 'Write an appropriate reply.';
  return [
    { role: 'system', content: 'You write professional email replies. Output only the reply body text, no subject line and no commentary.' },
    { role: 'user', content: `${intentLine}\n\nReply to this email:\nSubject: ${originalMessage.subject}\nFrom: ${originalMessage.from}\n\n${originalMessage.bodyText}` },
  ];
}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `node --test web/tests/features.test.js`
Expected: PASS — `# pass 5`, `# fail 0`.

- [ ] **Step 5: Commit**

```bash
git add web/js/features.js web/tests/features.test.js
git commit -m "feat(features): add pure prompt builders and draft parser with tests"
```

---

## Task 11: `features.js` — orchestrators (dependency-injected, unit-tested with fakes)

**Files:**
- Modify: `web/js/features.js` (append orchestrators)
- Modify: `web/tests/features.test.js` (append orchestrator tests)

> These orchestrators take a `deps` object of async callbacks, so they are fully unit-testable
> in Node with fakes — no live services needed.

- [ ] **Step 1: Append failing orchestrator tests**

Append to `web/tests/features.test.js`:
```javascript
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
```

- [ ] **Step 2: Run tests to verify the new ones fail**

Run: `node --test web/tests/features.test.js`
Expected: FAIL — `summarizeMessage`/`draftEmail`/`replyToMessage` not exported.

- [ ] **Step 3: Append the orchestrators to `web/js/features.js`**

Append to `web/js/features.js`:
```javascript

// ---- Orchestrators (dependency-injected; wired to graph+llm in app.js) ----
// deps.fetchMessage(id) -> { subject, from, bodyText, ... }
// deps.runChat(messages) -> string

export async function summarizeMessage(deps, messageId) {
  const message = await deps.fetchMessage(messageId);
  return deps.runChat(buildSummaryPrompt(message));
}

export async function draftEmail(deps, instruction) {
  const text = await deps.runChat(buildDraftPrompt(instruction));
  return parseDraftOutput(text);
}

export async function replyToMessage(deps, messageId, intent) {
  const original = await deps.fetchMessage(messageId);
  const bodyText = await deps.runChat(buildReplyPrompt(original, intent));
  return { bodyText, original };
}
```

- [ ] **Step 4: Run tests to verify all pass**

Run: `node --test web/tests/features.test.js`
Expected: PASS — `# pass 8`, `# fail 0`.

- [ ] **Step 5: Commit**

```bash
git add web/js/features.js web/tests/features.test.js
git commit -m "feat(features): add dependency-injected orchestrators with fake-based tests"
```

---

## Task 12: `ui.js` — pure DOM helpers (escape + format)

**Files:**
- Create: `web/js/ui.js`
- Test: `web/tests/ui.test.js`

- [ ] **Step 1: Write the failing tests**

Create `web/tests/ui.test.js`:
```javascript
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
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `node --test web/tests/ui.test.js`
Expected: FAIL — module `../js/ui.js` not found.

- [ ] **Step 3: Write the pure helpers (top of `ui.js`)**

Create `web/js/ui.js`:
```javascript
// ui.js — all DOM rendering and event wiring. Pure helpers are unit-tested; the render
// functions (next task) are verified via manual smoke test in a browser.

export function escapeHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export function formatSender(address) {
  return address && address.trim() ? address : '(unknown sender)';
}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `node --test web/tests/ui.test.js`
Expected: PASS — `# pass 2`, `# fail 0`.

- [ ] **Step 5: Commit**

```bash
git add web/js/ui.js web/tests/ui.test.js
git commit -m "feat(ui): add pure DOM helpers (escapeHtml, formatSender) with tests"
```

---

## Task 13: `index.html` + `styles.css` (layout, CSP, MSAL script tag)

**Files:**
- Create: `web/index.html`
- Create: `web/css/styles.css`

> Verification: manual (rendered in browser, Task 18). No unit test.

- [ ] **Step 1: Create `web/index.html`**

Create `web/index.html`:
```html
<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <meta http-equiv="Content-Security-Policy"
        content="default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline'; connect-src 'self' https://graph.microsoft.com https://login.microsoftonline.com http: https:; frame-src https://login.microsoftonline.com;" />
  <title>Portable Cowork — Outlook AI Assistant</title>
  <link rel="stylesheet" href="css/styles.css" />
  <script src="vendor/msal-browser.min.js"></script>
</head>
<body>
  <header class="topbar">
    <h1>Portable Cowork</h1>
    <div class="topbar-actions">
      <span id="account-label" class="muted"></span>
      <button id="btn-signin">Sign in</button>
      <button id="btn-signout" hidden>Sign out</button>
      <button id="btn-settings" title="Settings">⚙︎</button>
    </div>
  </header>

  <div id="banner" class="banner" hidden></div>

  <main class="layout">
    <section class="pane pane-list">
      <div class="pane-head">
        <h2>Inbox</h2>
        <button id="btn-refresh">Refresh</button>
        <button id="btn-new">New email with AI</button>
      </div>
      <ul id="message-list" class="message-list"></ul>
    </section>

    <section class="pane pane-detail">
      <div id="detail" class="detail"></div>
    </section>
  </main>

  <dialog id="settings-dialog">
    <form method="dialog" id="settings-form">
      <h2>Settings</h2>
      <label>Tenant ID <input name="tenantId" /></label>
      <label>Client ID <input name="clientId" /></label>
      <label>Redirect URI <input name="redirectUri" /></label>
      <label>vLLM Base URL <input name="vllmBaseUrl" placeholder="http://host:8000/v1" /></label>
      <label>vLLM API Key (optional) <input name="vllmApiKey" /></label>
      <label>vLLM Model <input name="vllmModel" /></label>
      <menu>
        <button value="cancel">Cancel</button>
        <button id="settings-save" value="save">Save</button>
      </menu>
    </form>
  </dialog>

  <script type="module" src="js/app.js"></script>
</body>
</html>
```

- [ ] **Step 2: Create `web/css/styles.css`**

Create `web/css/styles.css`:
```css
* { box-sizing: border-box; }
body { margin: 0; font-family: system-ui, "Segoe UI", sans-serif; color: #1f2328; }
.topbar { display: flex; justify-content: space-between; align-items: center; padding: 10px 16px; background: #0b5cab; color: #fff; }
.topbar h1 { font-size: 18px; margin: 0; }
.topbar-actions { display: flex; gap: 8px; align-items: center; }
.muted { opacity: 0.85; font-size: 13px; }
button { cursor: pointer; border: 1px solid #c7ced6; background: #fff; border-radius: 6px; padding: 6px 10px; }
.topbar button { background: #ffffff22; color: #fff; border-color: #ffffff55; }
.banner { padding: 10px 16px; background: #fff3cd; border-bottom: 1px solid #ffe69c; }
.banner.error { background: #f8d7da; border-color: #f1aeb5; }
.layout { display: grid; grid-template-columns: 360px 1fr; height: calc(100vh - 52px); }
.pane { overflow: auto; padding: 12px; }
.pane-list { border-right: 1px solid #e4e8ec; }
.pane-head { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; margin-bottom: 8px; }
.pane-head h2 { font-size: 15px; margin: 0 auto 0 0; }
.message-list { list-style: none; margin: 0; padding: 0; }
.message-item { padding: 10px; border: 1px solid #e4e8ec; border-radius: 8px; margin-bottom: 8px; cursor: pointer; }
.message-item:hover { background: #f3f6f9; }
.message-item.unread { border-left: 3px solid #0b5cab; }
.message-subject { font-weight: 600; }
.message-meta { font-size: 12px; color: #57606a; }
.detail h3 { margin-top: 0; }
.detail pre { white-space: pre-wrap; word-wrap: break-word; background: #f6f8fa; padding: 10px; border-radius: 8px; }
.actions { display: flex; gap: 8px; margin: 10px 0; flex-wrap: wrap; }
textarea, input { width: 100%; padding: 8px; border: 1px solid #c7ced6; border-radius: 6px; font: inherit; }
label { display: block; margin: 8px 0; font-size: 13px; }
dialog { border: none; border-radius: 12px; padding: 20px; width: min(520px, 92vw); }
menu { display: flex; gap: 8px; justify-content: flex-end; padding: 0; }
.summary-box { background: #eef6ff; border: 1px solid #cfe3fb; border-radius: 8px; padding: 10px; margin-top: 10px; }
```

- [ ] **Step 3: Verify HTML/CSS exist and are non-empty**

Run: `test -s web/index.html && test -s web/css/styles.css && echo "ui files ok"`
Expected: `ui files ok`

- [ ] **Step 4: Commit**

```bash
git add web/index.html web/css/styles.css
git commit -m "feat(ui): add index.html (with CSP) and styles.css"
```

---

## Task 14: `ui.js` — render functions + event hooks (impure)

**Files:**
- Modify: `web/js/ui.js` (append rendering API)

> Verification: manual (DOM, Task 18). No unit test.

- [ ] **Step 1: Append the rendering API to `web/js/ui.js`**

Append to `web/js/ui.js`:
```javascript

// ---- DOM rendering (verified via manual smoke test) ----

const $ = (sel) => document.querySelector(sel);

export const els = {
  signin: () => $('#btn-signin'),
  signout: () => $('#btn-signout'),
  settings: () => $('#btn-settings'),
  refresh: () => $('#btn-refresh'),
  newEmail: () => $('#btn-new'),
  accountLabel: () => $('#account-label'),
  list: () => $('#message-list'),
  detail: () => $('#detail'),
  banner: () => $('#banner'),
  settingsDialog: () => $('#settings-dialog'),
  settingsForm: () => $('#settings-form'),
};

export function showBanner(message, isError = false) {
  const b = els.banner();
  b.textContent = message;
  b.classList.toggle('error', isError);
  b.hidden = !message;
}

export function setSignedIn(account) {
  const signedIn = Boolean(account);
  els.signin().hidden = signedIn;
  els.signout().hidden = !signedIn;
  els.accountLabel().textContent = signedIn ? (account.username || account.name || '') : '';
}

export function renderMessageList(messages, onSelect) {
  const ul = els.list();
  ul.innerHTML = '';
  for (const m of messages) {
    const li = document.createElement('li');
    li.className = m.isRead === false ? 'message-item unread' : 'message-item';
    li.innerHTML = `<div class="message-subject">${escapeHtml(m.subject)}</div>
      <div class="message-meta">${escapeHtml(formatSender(m.from))} · ${escapeHtml(m.receivedDateTime)}</div>
      <div class="message-meta">${escapeHtml(m.bodyPreview)}</div>`;
    li.addEventListener('click', () => onSelect(m));
    ul.appendChild(li);
  }
}

export function renderMessageDetail(message, bodyText, handlers) {
  const d = els.detail();
  d.innerHTML = `<h3>${escapeHtml(message.subject)}</h3>
    <div class="message-meta">From: ${escapeHtml(formatSender(message.from))}</div>
    <div class="actions">
      <button id="act-summarize">Summarize</button>
      <button id="act-reply">AI reply</button>
    </div>
    <pre>${escapeHtml(bodyText)}</pre>
    <div id="result"></div>`;
  $('#act-summarize').addEventListener('click', () => handlers.onSummarize(message));
  $('#act-reply').addEventListener('click', () => handlers.onReply(message));
}

export function renderSummary(text) {
  $('#result').innerHTML = `<div class="summary-box">${escapeHtml(text)}</div>`;
}

export function renderComposer(prefill, onSend, onSaveDraft) {
  els.detail().innerHTML = `<h3>Compose</h3>
    <label>To <input id="c-to" value="${escapeHtml(prefill.to || '')}" /></label>
    <label>Subject <input id="c-subject" value="${escapeHtml(prefill.subject || '')}" /></label>
    <label>Body <textarea id="c-body" rows="12">${escapeHtml(prefill.body || '')}</textarea></label>
    <div class="actions">
      <button id="c-send">Send</button>
      <button id="c-draft">Save to Drafts</button>
    </div>`;
  const collect = () => ({
    to: $('#c-to').value.split(',').map((s) => s.trim()).filter(Boolean),
    subject: $('#c-subject').value,
    bodyText: $('#c-body').value,
  });
  $('#c-send').addEventListener('click', () => onSend(collect()));
  $('#c-draft').addEventListener('click', () => onSaveDraft(collect()));
}

export function renderReplyComposer(message, prefillBody, onSend) {
  els.detail().innerHTML = `<h3>Reply: ${escapeHtml(message.subject)}</h3>
    <label>Reply body <textarea id="r-body" rows="12">${escapeHtml(prefillBody)}</textarea></label>
    <div class="actions"><button id="r-send">Send reply</button></div>`;
  $('#r-send').addEventListener('click', () => onSend($('#r-body').value));
}
```

- [ ] **Step 2: Re-run ui tests (no regression)**

Run: `node --test web/tests/ui.test.js`
Expected: PASS — still `# pass 2`, `# fail 0`.

- [ ] **Step 3: Commit**

```bash
git add web/js/ui.js
git commit -m "feat(ui): add render functions for list, detail, composer, reply"
```

---

## Task 15: `app.js` — bootstrap & wiring

**Files:**
- Create: `web/js/app.js`

> Verification: manual (browser, Task 18). No unit test.

- [ ] **Step 1: Create `web/js/app.js`**

Create `web/js/app.js`:
```javascript
// app.js — entry point. Loads config, wires auth + graph + llm + features into the UI.
import { loadConfig, validateConfig, resolveVllmBaseUrl, getOverrides, saveOverrides } from './config.js';
import * as auth from './auth.js';
import * as graph from './graph.js';
import * as llm from './llm.js';
import * as features from './features.js';
import * as ui from './ui.js';

let cfg = null;

// Build the deps object features.js orchestrators expect, bound to the live token + config.
function makeDeps(token) {
  return {
    fetchMessage: async (id) => {
      const m = await graph.getMessage(token, id);
      return {
        id: m.id,
        subject: m.subject || '(no subject)',
        from: m.from?.emailAddress?.address || '',
        bodyText: graph.extractMessageBodyText(m),
        receivedDateTime: m.receivedDateTime || '',
      };
    },
    runChat: (messages) => llm.chat(messages, {}, cfg.vllm),
  };
}

async function withToken(fn) {
  try {
    const token = await auth.getToken();
    return await fn(token);
  } catch (e) {
    ui.showBanner(e.message, true);
    // Do not re-throw: handlers are fire-and-forget; the banner is the only intended effect.
  }
}

async function refreshInbox() {
  await withToken(async (token) => {
    ui.showBanner('Loading inbox…');
    const messages = await graph.listInbox(token, { top: cfg.app.inboxPageSize });
    ui.renderMessageList(messages, openMessage);
    ui.showBanner('');
  });
}

async function openMessage(summary) {
  await withToken(async (token) => {
    const full = await graph.getMessage(token, summary.id);
    const bodyText = graph.extractMessageBodyText(full);
    ui.renderMessageDetail(summary, bodyText, {
      onSummarize: doSummarize,
      onReply: startReply,
    });
  });
}

async function doSummarize(message) {
  await withToken(async (token) => {
    ui.showBanner('Summarizing…');
    const summary = await features.summarizeMessage(makeDeps(token), message.id);
    ui.renderSummary(summary);
    ui.showBanner('');
  });
}

function startReply(message) {
  const intent = window.prompt('How should the reply read? (optional, e.g. "decline politely")', '') || '';
  withToken(async (token) => {
    ui.showBanner('Drafting reply…');
    const { bodyText } = await features.replyToMessage(makeDeps(token), message.id, intent);
    ui.showBanner('');
    ui.renderReplyComposer(message, bodyText, (finalBody) =>
      withToken(async (t2) => {
        await graph.replyToMessage(t2, message.id, finalBody);
        ui.showBanner('Reply sent (queued by Outlook).');
      }),
    );
  });
}

function startNewEmail() {
  const instruction = window.prompt('What should this email say?', '');
  if (!instruction) return;
  withToken(async (token) => {
    ui.showBanner('Drafting…');
    const { subject, body } = await features.draftEmail(makeDeps(token), instruction);
    ui.showBanner('');
    ui.renderComposer(
      { to: '', subject, body },
      (mail) => withToken(async (t) => { await graph.sendMail(t, mail); ui.showBanner('Sent (queued by Outlook).'); }),
      (mail) => withToken(async (t) => { await graph.createDraft(t, mail); ui.showBanner('Saved to Outlook Drafts.'); }),
    );
  });
}

function openSettings() {
  const form = ui.els.settingsForm();
  form.tenantId.value = cfg.microsoft.tenantId || '';
  form.clientId.value = cfg.microsoft.clientId || '';
  form.redirectUri.value = cfg.microsoft.redirectUri || '';
  form.vllmBaseUrl.value = resolveVllmBaseUrl(cfg.vllm) || '';
  form.vllmApiKey.value = cfg.vllm.apiKey || '';
  form.vllmModel.value = cfg.vllm.model || '';
  ui.els.settingsDialog().showModal();
}

function saveSettings() {
  const form = ui.els.settingsForm();
  const overrides = {
    microsoft: { tenantId: form.tenantId.value, clientId: form.clientId.value, redirectUri: form.redirectUri.value },
    vllm: { baseUrl: form.vllmBaseUrl.value, apiKey: form.vllmApiKey.value, model: form.vllmModel.value },
  };
  saveOverrides({ ...getOverrides(), ...overrides });
  window.location.reload();
}

async function main() {
  try {
    cfg = await loadConfig();
  } catch (e) {
    ui.showBanner(`Config error: ${e.message}. Open Settings to configure.`, true);
    ui.els.settings().addEventListener('click', openSettings);
    return;
  }

  // wire static buttons
  ui.els.settings().addEventListener('click', openSettings);
  ui.els.settingsForm().addEventListener('submit', (ev) => {
    if (ev.submitter && ev.submitter.value === 'save') saveSettings();
  });
  ui.els.refresh().addEventListener('click', refreshInbox);
  ui.els.newEmail().addEventListener('click', startNewEmail);

  const missing = validateConfig(cfg);
  if (missing.length) {
    ui.showBanner(`Please complete setup in Settings: ${missing.join('; ')}`, true);
    return;
  }

  await auth.initAuth(cfg.microsoft);
  ui.els.signin().addEventListener('click', async () => {
    try {
      const account = await auth.signIn();
      ui.setSignedIn(account);
      await refreshInbox();
    } catch (e) { ui.showBanner(e.message, true); }
  });
  ui.els.signout().addEventListener('click', async () => {
    await auth.signOut();
    ui.setSignedIn(null);
  });

  const account = auth.getAccount();
  ui.setSignedIn(account);
  if (account) await refreshInbox();
}

main();
```

- [ ] **Step 2: Verify all module imports resolve syntactically (Node parse check)**

Run:
```bash
node --check web/js/app.js && node --check web/js/ui.js && node --check web/js/features.js && node --check web/js/graph.js && node --check web/js/llm.js && node --check web/js/auth.js && node --check web/js/config.js && echo "all modules parse ok"
```
Expected: `all modules parse ok`

- [ ] **Step 3: Run the full test suite (no regressions)**

Run: `node --test web/tests/*.test.js`
Expected: PASS — all tests green, `# fail 0`.

- [ ] **Step 4: Commit**

```bash
git add web/js/app.js
git commit -m "feat(app): wire config+auth+graph+llm+features into the UI"
```

---

## Task 16: PowerShell launcher (`Start (Windows).ps1`)

**Files:**
- Create: `Start (Windows).ps1`

> Verification: manual on Windows (Task 18). The macOS dev machine can sanity-check syntax only.

- [ ] **Step 1: Create `Start (Windows).ps1`**

Create `Start (Windows).ps1`:
```powershell
# Portable Cowork - local static file server (no install, no exe).
# Right-click -> "Run with PowerShell", or:
#   powershell -ExecutionPolicy Bypass -File "Start (Windows).ps1"
$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$webDir = Join-Path $root 'web'
$configPath = Join-Path $webDir 'config.json'

$port = 5500
if (Test-Path $configPath) {
  try {
    $cfg = Get-Content $configPath -Raw | ConvertFrom-Json
    if ($cfg.app.port) { $port = [int]$cfg.app.port }
  } catch { }
}

$prefix = "http://localhost:$port/"
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add($prefix)
$listener.Start()
Write-Host "Portable Cowork serving '$webDir' at $prefix  (Ctrl+C to stop)"
Start-Process $prefix

$mime = @{
  '.html' = 'text/html; charset=utf-8'
  '.js'   = 'text/javascript; charset=utf-8'
  '.css'  = 'text/css; charset=utf-8'
  '.json' = 'application/json; charset=utf-8'
  '.svg'  = 'image/svg+xml'
  '.ico'  = 'image/x-icon'
  '.png'  = 'image/png'
  '.map'  = 'application/json'
  '.txt'  = 'text/plain; charset=utf-8'
}

$rootFull = [System.IO.Path]::GetFullPath($webDir) + [System.IO.Path]::DirectorySeparatorChar

try {
  while ($listener.IsListening) {
    $ctx = $listener.GetContext()
    # Per-request try/catch so one bad request can't kill the server.
    try {
      $rel = [System.Uri]::UnescapeDataString($ctx.Request.Url.AbsolutePath).TrimStart('/')
      if ([string]::IsNullOrWhiteSpace($rel)) { $rel = 'index.html' }
      $path = Join-Path $webDir $rel

      # Path-traversal guard: resolve the full path and require it stays inside web/.
      # Neutralizes percent-encoded '..' (e.g. /..%2f..%2fconfig.json) that survives URL
      # normalization and is only decoded by UnescapeDataString above.
      $full = [System.IO.Path]::GetFullPath($path)

      if (-not $full.StartsWith($rootFull, [System.StringComparison]::OrdinalIgnoreCase)) {
        $ctx.Response.StatusCode = 403
        $msg = [System.Text.Encoding]::UTF8.GetBytes('403 Forbidden')
        $ctx.Response.OutputStream.Write($msg, 0, $msg.Length)
      } elseif ((Test-Path $full) -and -not (Get-Item $full).PSIsContainer) {
        $ext = [System.IO.Path]::GetExtension($full).ToLower()
        $ct = $mime[$ext]; if (-not $ct) { $ct = 'application/octet-stream' }
        $bytes = [System.IO.File]::ReadAllBytes($full)
        $ctx.Response.ContentType = $ct
        $ctx.Response.ContentLength64 = $bytes.Length
        $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
      } else {
        $ctx.Response.StatusCode = 404
        $msg = [System.Text.Encoding]::UTF8.GetBytes('404 Not Found')
        $ctx.Response.OutputStream.Write($msg, 0, $msg.Length)
      }
    } catch {
      try { $ctx.Response.StatusCode = 500 } catch { }
    } finally {
      try { $ctx.Response.OutputStream.Close() } catch { }
    }
  }
} finally {
  $listener.Stop()
}
```

- [ ] **Step 2: Sanity check the file exists and references the port from config**

Run: `test -s "Start (Windows).ps1" && grep -q 'HttpListener' "Start (Windows).ps1" && grep -q 'app.port' "Start (Windows).ps1" && echo "ps1 ok"`
Expected: `ps1 ok`

- [ ] **Step 3: Commit**

```bash
git add "Start (Windows).ps1"
git commit -m "feat(launcher): add PowerShell HttpListener static server"
```

---

## Task 17: Python launcher + README

**Files:**
- Create: `start-python.txt`
- Create: `README.txt`

> Verification: manual. The Python command is testable on the dev machine (Step 2).

- [ ] **Step 1: Create `start-python.txt`**

Create `start-python.txt`:
```
Portable Cowork — alternative launcher (machines that have Python 3)

Open a terminal in this folder and run:

    python -m http.server 5500 --directory web

Then open:  http://localhost:5500

If you changed "app.port" in config.json, use that port number in BOTH the command
above and the redirect URI registered in Azure.
(On some systems the command is "python3" instead of "python".)
```

- [ ] **Step 2: Verify the Python static server actually serves the app (dev machine)**

Run:
```bash
python3 -m http.server 5500 --directory web &
SERVER_PID=$!
sleep 1
curl -s -o /dev/null -w "%{http_code} %{content_type}\n" http://localhost:5500/index.html
curl -s -o /dev/null -w "%{http_code} %{content_type}\n" http://localhost:5500/js/app.js
kill $SERVER_PID
```
Expected: first line `200 text/html`, second line `200 text/javascript` (or `200 application/javascript`). Either JS content-type is accepted by browsers as a module.

- [ ] **Step 3: Create `README.txt`**

Create `README.txt`:
```
Portable Cowork — AI assistant for Outlook (portable, no installation)

WHAT IT DOES
  Summarize inbox email, draft new email, and AI-reply to email, using your company's
  internal vLLM. Email content stays on the company network.

FIRST-TIME SETUP (admin / one-time)
  1) Register an app in Microsoft Entra (Azure AD):
       - Redirect URI, platform type "Single-page application (SPA)" = http://localhost:5500
       - API permissions (delegated): User.Read, Mail.Read, Mail.Send, Mail.ReadWrite
       - Grant admin consent if your tenant requires it
       - Copy the Application (client) ID and Directory (tenant) ID
  2) Edit web/config.json:
       - microsoft.tenantId, microsoft.clientId
       - vllm.host + vllm.port (or vllm.baseUrl), vllm.model, vllm.apiKey (if needed)
  3) Make sure the vLLM server allows CORS from http://localhost:5500

RUN IT
  Windows (recommended): right-click "Start (Windows).ps1" -> Run with PowerShell.
  Any PC with Python:     see start-python.txt.
  Your browser opens http://localhost:5500. Click "Sign in", then use the Inbox.

NOTES
  - Nothing is installed. This whole folder is portable (copy it / run from USB).
  - "Sent" means Outlook accepted the message for delivery (HTTP 202), not yet delivered.
  - You may be asked to sign in again about once a day (token lifetime).
  - Settings (gear icon) lets you change tenant/client/vLLM values without editing files.
```

- [ ] **Step 4: Commit**

```bash
git add start-python.txt README.txt
git commit -m "docs: add Python launcher instructions and README"
```

---

## Task 18: End-to-end manual smoke test

**Files:** none (verification task)

> This task validates the impure shells (auth, Graph, vLLM, DOM) that cannot be unit-tested.
> Requires: a configured `config.json` (real tenantId/clientId/vLLM), the Azure app
> registration done, and vLLM CORS allowing the app origin.

- [ ] **Step 1: Confirm the full automated suite is green**

Run: `node --test web/tests/*.test.js`
Expected: all tests pass, `# fail 0`.

- [ ] **Step 2: Launch the app**

On Windows: right-click `Start (Windows).ps1` → Run with PowerShell.
On dev machine: `python3 -m http.server 5500 --directory web` then open `http://localhost:5500`.
Expected: the app loads; no red error banner (if config is incomplete, the banner lists what's missing — fill it via the gear/Settings).

- [ ] **Step 3: Sign in**

Click **Sign in** → complete the Microsoft popup.
Expected: account email appears top-right; inbox list loads.

- [ ] **Step 4: Summarize**

Click a message → click **Summarize**.
Expected: a summary box appears with bullet points from your vLLM.

- [ ] **Step 5: AI reply**

In an open message, click **AI reply**, give an intent (e.g. "thank them briefly"), review the draft, click **Send reply**.
Expected: banner shows "Reply sent (queued by Outlook)"; the reply appears in Outlook Sent.

- [ ] **Step 6: Draft a new email**

Click **New email with AI**, enter an instruction, review subject/body, set a To address, click **Send** (or **Save to Drafts**).
Expected: banner confirms sent/queued (or saved to Drafts); verify in Outlook.

- [ ] **Step 7: Settings round-trip**

Open the gear → change the vLLM model → Save (page reloads) → confirm the new value persists (it's stored in localStorage and overrides config.json).
Expected: value persists across reload.

- [ ] **Step 8: Record results & commit any fixes**

If any step fails, debug using superpowers:systematic-debugging, fix, re-run the relevant unit tests, and commit. When all steps pass:
```bash
git commit --allow-empty -m "test: complete MVP end-to-end smoke checklist"
```

---

## Done — MVP complete

At this point the MVP from the spec (read & summarize, draft, AI reply) is implemented,
unit-tested where logic is pure, and smoke-tested end to end. **Phase 2** (agent-style chat
with tool calling + Calendar/Files/Word/Teams) is documented in spec §12 and should get its
own spec → plan cycle when the MVP is validated.
