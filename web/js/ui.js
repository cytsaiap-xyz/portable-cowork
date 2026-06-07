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
