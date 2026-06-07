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
  let url = `${GRAPH_BASE}/me/mailFolders/inbox/messages?$top=${top}&$select=${LIST_SELECT}&$orderby=receivedDateTime%20desc`;
  if (search) url += `&$search=${encodeURIComponent(`"${search}"`)}`;
  return { url, method: 'GET', headers: { ...TEXT_BODY_HEADER } };
}

export function parseMessageList(json) {
  return (json?.value || []).map((m) => ({
    id: m.id,
    subject: m.subject || '(no subject)',
    from: m.from?.emailAddress?.address || '',
    receivedDateTime: m.receivedDateTime || '',
    bodyPreview: m.bodyPreview || '',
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
