# Portable Cowork — Browser-Based AI Assistant for Outlook

**Design / Spec document**
**Date:** 2026-06-07
**Status:** Draft for review
**Author:** Steven Tsai (with Claude)

---

## 1. Summary

**Portable Cowork** is a portable, browser-based AI assistant that connects a company's
internal LLM (served by **vLLM**) to **Microsoft Outlook / Office 365**, so a user can
**summarize incoming email**, **draft new email**, and **reply to email** with AI help —
all without installing anything.

The user opens a self-contained folder (copyable to any PC or USB stick), double-clicks a
launcher script, the browser opens to `http://localhost:5500`, they sign in with their
company Microsoft account, and the assistant is ready.

**Key principle: totally portable, zero installation.** No `.exe`, no admin rights, no
package manager. The app is plain static files; the only thing that "runs" is a one-line
static file server using tools already present on a corporate Windows PC (PowerShell), with
a Python alternative.

---

## 2. Goals & Non-Goals

### Goals
- Pure **client-side** web app (no backend server, no server-side secrets).
- **Portable**: a folder you can copy anywhere; nothing to install.
- Connect to **company-internal vLLM** (OpenAI-compatible API) — email content never leaves
  the company network.
- Connect to **Microsoft 365 work/school accounts** via Microsoft Graph.
- MVP features: **read & summarize inbox**, **draft email**, **AI reply** to a selected email.
- All environment-specific values (tenant, client ID, vLLM URL, etc.) are **configurable**.

### Non-Goals (for MVP)
- No autonomous agent that decides actions on its own (that's Phase 2).
- No Office services beyond Outlook mail (Calendar/Word/Teams/OneDrive are Phase 2).
- No multi-user server, no shared database, no cloud hosting.
- No `.exe` binaries or installed runtimes.

---

## 3. Confirmed Decisions

| Area | Decision | Rationale |
|---|---|---|
| App type | **Pure client-side SPA** — no backend | Maximum portability; no secrets to host |
| Build tooling | **No-build vanilla** HTML/CSS/JS (ES modules) | Zero tooling even for the builder; no npm/Node required |
| MS auth | **MSAL.js v5 + OAuth Authorization Code + PKCE**, no client secret | Microsoft's intended path for browser SPAs |
| Office API | **Microsoft Graph** `graph.microsoft.com` (v1.0) | Official API for Outlook mail; CORS-enabled for browser JS |
| LLM | **Company vLLM**, OpenAI-compatible `/v1/chat/completions` | Internal; email content stays on company network |
| Hosting | **`http://localhost:5500`** (configurable), served locally | Stable origin for OAuth redirect; no external hosting |
| Launchers | **PowerShell `.ps1` (primary)** + **Python command (alternative)** | Guaranteed-present tools; no `.exe`, no install |
| MSAL library | **Vendored** as a local `.js` file (no CDN) | Works offline; fully portable |
| Token storage | **`sessionStorage`** | Safer default; cleared on tab close |
| Config storage | **`config.json`** (defaults) + **`localStorage`** (user overrides) | Editable per environment |

---

## 4. Architecture

### 4.1 High-level

```
┌──────────────────────────── User's PC (no install) ────────────────────────────┐
│                                                                                  │
│   Launcher (PowerShell .ps1  OR  python -m http.server)                          │
│        │  serves static files on                                                 │
│        ▼                                                                          │
│   Browser  →  http://localhost:5500  (the SPA: HTML/CSS/vanilla JS + MSAL.js)     │
│        │                  │                                                       │
│        │ (1) OAuth PKCE   │ (2) Graph REST            (3) vLLM chat               │
└────────┼──────────────────┼──────────────────────────────┼──────────────────────┘
         ▼                  ▼                               ▼
  login.microsoftonline   graph.microsoft.com        Company vLLM server
  .com (Microsoft Entra)  (Outlook mail)             (OpenAI-compatible /v1)
```

All three outbound calls are made **directly from the browser**:
1. **Auth** → Microsoft Entra ID (login) returns an access token via PKCE (no secret).
2. **Mail** → Microsoft Graph, using the access token (Bearer).
3. **AI** → company vLLM, for summarize / draft / reply generation.

The local "server" only serves static files. It never sees tokens, mail, or LLM traffic.

### 4.2 Folder layout (the portable package)

```
portable-cowork/
├─ Start (Windows).ps1          ← right-click → Run with PowerShell (primary launcher)
├─ start-python.txt             ← one-line Python command (alternative launcher)
├─ README.txt                   ← how to launch + first-time setup
└─ web/
   ├─ index.html
   ├─ config.json               ← tenantId / clientId / redirectUri / scopes / vLLM URL
   │                              (inside web/ so the browser can fetch it)
   ├─ css/
   │  └─ styles.css
   ├─ js/
   │  ├─ config.js              ← loads config.json + localStorage overrides
   │  ├─ auth.js                ← MSAL wrapper: login, token acquisition, logout
   │  ├─ graph.js               ← Microsoft Graph calls (list/get/draft/send/reply)
   │  ├─ llm.js                 ← vLLM client (OpenAI-compatible chat completions)
   │  ├─ features.js            ← summarize / draft / reply orchestration
   │  ├─ ui.js                  ← rendering, event handlers, state
   │  └─ app.js                 ← entry point, wires everything together
   └─ vendor/
      └─ msal-browser.min.js    ← vendored MSAL library (no CDN)
```

### 4.3 Module responsibilities (single, clear purpose each)

- **config.js** — Load `config.json`, merge with any `localStorage` overrides from the
  settings screen. Exposes a single `getConfig()`. No other module reads config directly.
- **auth.js** — Wrap MSAL `PublicClientApplication`. Functions: `signIn()`, `signOut()`,
  `getToken(scopes)`, `getAccount()`. Handles silent renewal + interactive fallback.
- **graph.js** — Thin Microsoft Graph client. Functions: `listInbox({top,search})`,
  `getMessage(id)`, `createDraft(msg)`, `sendMail(msg)`, `replyToMessage(id, body)`.
  Takes a token from `auth.js`; knows nothing about the UI.
- **llm.js** — vLLM client. Single function `chat(messages, opts)` → returns text.
  OpenAI-compatible POST to `{vllmBaseUrl}/chat/completions`. Knows nothing about Graph.
- **features.js** — Orchestrates the three MVP actions by combining `graph` + `llm`
  (e.g. summarize = getMessage → build prompt → llm.chat → return summary).
- **ui.js** — All DOM rendering and event handling. Calls `features.js`; never calls Graph
  or vLLM directly.
- **app.js** — Bootstraps config, auth, and UI on page load.

This separation means each piece can be understood and tested on its own, and the LLM,
Graph, and auth layers can change independently.

---

## 5. MVP Features (detailed)

### Feature A — Read & Summarize Inbox
1. After sign-in, `graph.listInbox({ top: 25, select: 'subject,from,receivedDateTime,bodyPreview' })`
   loads recent messages into a list.
2. User clicks a message (or selects several).
3. App fetches full body via `graph.getMessage(id)` (requesting plain-text body via the
   `Prefer: outlook.body-content-type="text"` header).
4. `features.summarize()` builds a prompt and calls `llm.chat()`.
5. Summary is shown in a side panel. (Optional: "summarize all unread" batches several.)

### Feature B — Draft a New Email
1. User clicks "New email with AI."
2. User types an instruction (e.g. "Ask the vendor for an updated quote, polite, short").
3. `features.draft()` calls `llm.chat()` to produce subject + body.
4. User reviews/edits in an editable form (To, Subject, Body).
5. On confirm: either `graph.sendMail()` (send now) or `graph.createDraft()` (save to
   Outlook Drafts for later). User chooses.

### Feature C — AI Reply to a Selected Email
1. User opens a message, clicks "AI reply."
2. Optional: user gives intent ("decline politely", "confirm Tuesday 3pm").
3. `features.reply()` sends the original message + intent to `llm.chat()`.
4. Draft reply shown for review/edit (quoted original included).
5. On confirm: `graph.replyToMessage(id, body)` (send) or `createReply` then save as draft.

### Cross-cutting UX
- **Human-in-the-loop always:** AI never sends without explicit user confirmation in MVP.
- **Sent ≠ delivered:** Graph `sendMail`/`reply` return `202 Accepted` (queued). UI says
  "Sent (queued by Outlook)", not "delivered."
- **Settings screen:** edit tenantId, clientId, redirectUri, scopes, vLLM base URL, vLLM
  API key (optional), model name. Saved to `localStorage`, overrides `config.json`.

---

## 6. Configuration

`config.json` (shipped defaults; admin edits once per environment). **Everything
environment-specific is configurable here** — app port, vLLM host/port/URL, and Microsoft
identifiers:

```json
{
  "microsoft": {
    "tenantId": "<your-tenant-id-or-'organizations'>",
    "clientId": "<your-app-registration-client-id>",
    "redirectUri": "http://localhost:5500",
    "scopes": ["User.Read", "Mail.Read", "Mail.Send", "Mail.ReadWrite"]
  },
  "vllm": {
    "host": "<company-vllm-host>",
    "port": 8000,
    "baseUrl": "http://<company-vllm-host>:8000/v1",
    "apiKey": "",
    "model": "<model-name-served-by-vllm>"
  },
  "app": {
    "port": 5500,
    "inboxPageSize": 25
  }
}
```

**Configurable port design (resolves the clash risk):**
- **`app.port`** — the local port the SPA is served on. **Default `5500`**, deliberately
  different from vLLM's typical `8000` so the two never collide, even on one machine.
- **`vllm.host` / `vllm.port` / `vllm.baseUrl`** — the vLLM endpoint. You may set `host`+`port`
  (the app builds `http://{host}:{port}/v1`) **or** set `baseUrl` directly to override. This
  covers any deployment (different host, different port, https, reverse-proxy path).
- The **launcher reads `app.port`** so the served port, the in-app config, and the launch are
  always consistent.
- The **`app.port` must match the `redirectUri`** registered in Azure (default
  `http://localhost:5500`). If you change the app port, update both the redirect URI in
  `config.json` and the SPA redirect URI in the Azure app registration.

- All values can also be edited in-app via the **Settings** screen (stored in `localStorage`,
  which takes precedence over `config.json`).

---

## 7. One-Time Setup (per company environment)

### 7.1 Azure / Microsoft Entra app registration
1. In Entra admin center → **App registrations** → **New registration**.
2. Add a **Redirect URI** of platform type **Single-page application (SPA)** =
   `http://localhost:5500` (must match `app.port` / `redirectUri` in `config.json`).
   *(The `spa` type is mandatory — it's what enables the
   no-secret PKCE flow and CORS token redemption. A wrong type causes CORS/`invalid_request`
   errors.)*
3. **No client secret** is created (and must not be — Entra blocks secrets from browser
   origins).
4. Under **API permissions**, add delegated Microsoft Graph permissions:
   `User.Read`, `Mail.Read`, `Mail.Send`, `Mail.ReadWrite`.
5. If the tenant restricts user consent, a **Global Admin grants tenant-wide admin consent**
   once (Enterprise applications → Permissions → Grant admin consent).
6. Copy the **Application (client) ID** and **Directory (tenant) ID** into `config.json`.

### 7.2 vLLM server
- vLLM must **allow CORS** from `http://localhost:5500` (the app origin; e.g. set
  `--allowed-origins` / appropriate CORS middleware) so the browser can call it directly.
- Note the **base URL**, **model name**, and **API key** (if the server requires one).

### 7.3 End-user launch (no install)
- **Primary (Windows):** right-click `Start (Windows).ps1` → **Run with PowerShell**
  (or `powershell -ExecutionPolicy Bypass -File "Start (Windows).ps1"`). The script reads
  `app.port` from `config.json`, starts a built-in `HttpListener` static server on that port
  (default `5500`), and opens the browser.
- **Alternative (any PC with Python):** run the command in `start-python.txt`:
  `python -m http.server 5500 --directory web` then open `http://localhost:5500`.

---

## 8. Security & Data Governance

- **Email content stays internal.** Because the LLM is the **company's own vLLM**, mail
  bodies are sent only to an internal endpoint — they never leave the company network. This
  removes the single biggest objection enterprise security raises against AI email tools.
- **No secrets in the app.** PKCE flow uses no client secret. Tokens live in
  `sessionStorage` (cleared on tab close).
- **XSS is the primary threat** for any token-in-browser app. Mitigations: no `innerHTML`
  with untrusted content (render email bodies as text or sanitized), strict Content-Security
  -Policy `<meta>` in `index.html`, vendored libraries (no third-party CDN).
- **Human-in-the-loop.** MVP never sends mail without explicit user confirmation.
- **Least privilege scopes.** Only the four delegated scopes above are requested.

---

## 9. Known Constraints & Gotchas (from Microsoft Graph research)

- **Daily re-auth:** SPA refresh tokens expire after **24 hours**; renewal is usually silent
  but plan for an occasional interactive re-login.
- **`spa` redirect type is mandatory** (see §7.1) — the most common setup mistake.
- **Conditional Access** is the most likely enterprise blocker (MFA / managed-device /
  network policies). The app must handle `interaction_required` by re-prompting interactively.
- **Admin consent** may be required before standard users can use the app.
- **`202 Accepted`** from send/reply means *queued*, not *delivered* — reflect this in UI.
- **vLLM CORS** must be enabled for the localhost origin, or browser calls are blocked.
- **PowerShell execution policy** may need `-ExecutionPolicy Bypass` on locked-down PCs.
- **4 MB** write limit on Graph requests (relevant only if attachments are added later).

---

## 10. Error Handling

- **Auth errors** (`interaction_required`, expired token) → trigger interactive sign-in;
  show a clear "Please sign in again" banner.
- **Graph errors** (403 consent, 429 throttling, 5xx) → human-readable messages; on 429,
  respect `Retry-After`.
- **vLLM errors** (network/CORS, non-200, timeout) → "Could not reach the AI service" with
  the configured base URL shown, and a link to Settings.
- **Config errors** (missing tenantId/clientId/vLLM URL) → on startup, detect and route the
  user to the Settings screen with what's missing highlighted.

---

## 11. Testing Strategy

Given no-build vanilla JS, keep tests lightweight and dependency-free:
- **Pure-logic unit tests** for prompt-building and response-parsing in `features.js` and the
  request-shaping in `graph.js` / `llm.js` (run in the browser via a simple test page, or
  with a minimal runner — no npm required).
- **Manual smoke checklist** for the OAuth + Graph + vLLM round trips (these depend on live
  services and tenant config, so they're validated manually against a real account):
  sign in → list inbox → summarize → draft → reply → send.
- **Mock mode:** `llm.js` and `graph.js` support an injectable fake so the UI can be exercised
  without live services during development.

---

## 12. Phase 2 (Planned — documented, not built in MVP)

### 12.1 Agent-style chat
A single chat box where the user talks naturally and an **agent decides** which action to
take (summarize, search, draft, reply, etc.), using the vLLM with **tool/function calling**:
- Define tools mapping to `graph.js` functions (`list_inbox`, `get_message`, `send_mail`,
  `reply`, `search_mail`, ...).
- The agent loop: user message → vLLM picks a tool → app executes it → result back to vLLM →
  natural-language answer. Still human-in-the-loop for any send action.
- **Confirmed feasible:** all company vLLM models support OpenAI-style tool calling.

### 12.2 More Office services
Extend `graph.js` (and add tools) for:
- **Calendar** (read/create events, find meeting times).
- **OneDrive / SharePoint files** (read/summarize documents).
- **Word** (draft/edit documents), **Teams** (messages), **To Do / Tasks**.
Each added incrementally behind the same auth + module pattern, with its own Graph scopes.

### 12.3 Possible later enhancements
- Saved prompt templates / tone presets.
- Multi-account support.
- Optional packaged single-file static server (still no install) if PowerShell/Python both
  prove unavailable on some machines.

---

## 13. Open Questions / To Confirm Before/During Build

1. ~~vLLM tool-calling support~~ — **Confirmed:** all company vLLM models support tool
   calling, so the Phase 2 agent is viable. Still need the specific **model id** for config.
2. **vLLM CORS** — can the server be configured to allow the app origin
   (`http://localhost:5500`)?
3. **Azure app registration** — who creates it, and is admin consent obtainable?
4. **Conditional Access** — any device-compliance/MFA policies that affect browser SPAs?
5. ~~Fixed port~~ — **Resolved:** ports are configurable; app defaults to `5500`, vLLM stays
   on its own port (e.g. `8000`), so no clash. Confirm `5500` is free on user machines.

---

## 14. Build Order (high level — detailed plan to follow)

1. Project skeleton + `config.json` + launchers (PowerShell `.ps1` + Python command).
2. `config.js` + Settings screen.
3. `auth.js` (MSAL sign-in) — verify token acquisition end to end.
4. `graph.js` — list inbox + get message (read path first).
5. `llm.js` — vLLM chat round trip.
6. Feature A (summarize) → Feature C (reply) → Feature B (draft).
7. Error handling, CSP, polish.
8. Manual smoke test against a real tenant + vLLM.
9. Phase 2 (separate spec when MVP is validated).
