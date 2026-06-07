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

export function validateConfig(cfg = {}) {
  const missing = [];
  const ms = cfg.microsoft || {};
  if (!ms.tenantId) missing.push('microsoft.tenantId is required');
  if (!ms.clientId) missing.push('microsoft.clientId is required');
  if (!ms.redirectUri) missing.push('microsoft.redirectUri is required');
  const vllm = cfg.vllm || {};
  const base = resolveVllmBaseUrl(vllm);
  if (!/^https?:\/\/.+/.test(base) || base.includes('://:')) {
    missing.push('vllm baseUrl (or host+port) is required');
  }
  if (!vllm.model) missing.push('vllm.model is required');
  return missing;
}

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
  const res = await fetch('../config.json', { cache: 'no-store' });
  if (!res.ok) throw new Error(`Could not load config.json (HTTP ${res.status})`);
  const fileConfig = await res.json();
  _cache = mergeConfig(fileConfig, getOverrides());
  return _cache;
}

export function getConfig() {
  if (!_cache) throw new Error('Config not loaded yet — call loadConfig() first');
  return _cache;
}
