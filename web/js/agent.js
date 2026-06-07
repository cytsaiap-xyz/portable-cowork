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
