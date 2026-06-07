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
  if (opts.tools) body.tools = opts.tools;
  if (opts.tool_choice) body.tool_choice = opts.tool_choice;
  if (opts.max_tokens) body.max_tokens = opts.max_tokens;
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

export function parseChatMessage(json) {
  const message = json?.choices?.[0]?.message;
  if (!message || typeof message !== 'object') throw new Error('vLLM returned no message');
  return message; // { role, content, tool_calls? }
}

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
