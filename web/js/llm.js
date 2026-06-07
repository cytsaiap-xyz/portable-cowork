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
