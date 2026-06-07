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
  const trimmed = (text || '').trim();
  const match = trimmed.match(/^Subject:\s*(.*?)\s*\n([\s\S]*)$/i);
  if (match) {
    return { subject: match[1].trim(), body: match[2].trim() };
  }
  return { subject: '', body: trimmed };
}

export function buildReplyPrompt(originalMessage, intent) {
  const intentLine = intent ? `Your reply should: ${intent}` : 'Write an appropriate reply.';
  return [
    { role: 'system', content: 'You write professional email replies. Output only the reply body text, no subject line and no commentary.' },
    { role: 'user', content: `${intentLine}\n\nReply to this email:\nSubject: ${originalMessage.subject}\nFrom: ${originalMessage.from}\n\n${originalMessage.bodyText}` },
  ];
}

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
