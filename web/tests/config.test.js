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

test('validateConfig returns empty when complete', () => {
  const ok = validateConfig({
    microsoft: { tenantId: 't', clientId: 'c', redirectUri: 'r' },
    vllm: { baseUrl: 'http://h:8000/v1', model: 'm' },
  });
  assert.deepEqual(ok, []);
});
