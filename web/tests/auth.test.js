import test from 'node:test';
import assert from 'node:assert/strict';
import { buildMsalConfig } from '../js/auth.js';

test('buildMsalConfig maps tenant to authority and uses sessionStorage', () => {
  const cfg = buildMsalConfig({ tenantId: 'TENANT', clientId: 'CLIENT', redirectUri: 'http://localhost:5500' });
  assert.equal(cfg.auth.clientId, 'CLIENT');
  assert.equal(cfg.auth.authority, 'https://login.microsoftonline.com/TENANT');
  assert.equal(cfg.auth.redirectUri, 'http://localhost:5500');
  assert.equal(cfg.cache.cacheLocation, 'sessionStorage');
});
