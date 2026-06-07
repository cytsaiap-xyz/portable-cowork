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

export function buildGetMeRequest() {
  return { url: `${GRAPH_BASE}/me`, method: 'GET', headers: {} };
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

export async function getMe(token) {
  return graphFetch(token, buildGetMeRequest());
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
