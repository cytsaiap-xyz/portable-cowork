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
