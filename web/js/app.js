// app.js — entry point. Loads config, wires auth + graph + llm + features into the UI.
import { loadConfig, validateConfig, resolveVllmBaseUrl, getOverrides, saveOverrides } from './config.js';
import * as auth from './auth.js';
import * as graph from './graph.js';
import * as llm from './llm.js';
import * as features from './features.js';
import * as agent from './agent.js';
import * as ui from './ui.js';

let cfg = null;

let chatHistory = [{ role: 'system', content: agent.AGENT_SYSTEM_PROMPT }];
let chatBusy = false;

function splitAddrs(s) {
  return (s || '').split(',').map((x) => x.trim()).filter(Boolean);
}

// Build the deps object features.js orchestrators expect, bound to the live token + config.
function makeDeps(token) {
  return {
    fetchMessage: async (id) => {
      const m = await graph.getMessage(token, id);
      return {
        id: m.id,
        subject: m.subject || '(no subject)',
        from: m.from?.emailAddress?.address || '',
        bodyText: graph.extractMessageBodyText(m),
        receivedDateTime: m.receivedDateTime || '',
      };
    },
    runChat: (messages) => llm.chat(messages, {}, cfg.vllm),
  };
}

async function withToken(fn) {
  try {
    const token = await auth.getToken();
    return await fn(token);
  } catch (e) {
    ui.showBanner(e.message, true);
    // Do not re-throw: handlers are fire-and-forget; the banner is the only intended effect.
  }
}

async function refreshInbox() {
  await withToken(async (token) => {
    ui.showBanner('Loading inbox…');
    const messages = await graph.listInbox(token, { top: cfg.app.inboxPageSize });
    ui.renderMessageList(messages, openMessage);
    ui.showBanner('');
  });
}

async function openMessage(summary) {
  ui.setAgentActive(false);
  await withToken(async (token) => {
    const full = await graph.getMessage(token, summary.id);
    const bodyText = graph.extractMessageBodyText(full);
    ui.renderMessageDetail(summary, bodyText, {
      onSummarize: doSummarize,
      onReply: startReply,
    });
  });
}

async function doSummarize(message) {
  await withToken(async (token) => {
    ui.showBanner('Summarizing…');
    const summary = await features.summarizeMessage(makeDeps(token), message.id);
    ui.renderSummary(summary);
    ui.showBanner('');
  });
}

function startReply(message) {
  ui.setAgentActive(false);
  const intent = window.prompt('How should the reply read? (optional, e.g. "decline politely")', '') || '';
  withToken(async (token) => {
    ui.showBanner('Drafting reply…');
    const { bodyText } = await features.replyToMessage(makeDeps(token), message.id, intent);
    ui.showBanner('');
    ui.renderReplyComposer(message, bodyText, (finalBody) =>
      withToken(async (t2) => {
        await graph.replyToMessage(t2, message.id, finalBody);
        ui.showBanner('Reply sent (queued by Outlook).');
      }),
    );
  });
}

function startNewEmail() {
  ui.setAgentActive(false);
  const instruction = window.prompt('What should this email say?', '');
  if (!instruction) return;
  withToken(async (token) => {
    ui.showBanner('Drafting…');
    const { subject, body } = await features.draftEmail(makeDeps(token), instruction);
    ui.showBanner('');
    ui.renderComposer(
      { to: '', subject, body },
      (mail) => withToken(async (t) => { await graph.sendMail(t, mail); ui.showBanner('Sent (queued by Outlook).'); }),
      (mail) => withToken(async (t) => { await graph.createDraft(t, mail); ui.showBanner('Saved to Outlook Drafts.'); }),
    );
  });
}

async function testConnection() {
  ui.showBanner('Testing connections…');
  const results = [];
  // vLLM
  try {
    await llm.ping(cfg.vllm);
    results.push('vLLM: OK');
  } catch (e) {
    results.push(`vLLM: FAILED — ${e.message}`);
  }
  // Microsoft Graph (requires sign-in)
  if (!auth.getAccount()) {
    results.push('Microsoft: sign in first to test Graph');
  } else {
    try {
      const token = await auth.getToken();
      const me = await graph.getMe(token);
      results.push(`Microsoft: OK (${me.userPrincipalName || me.mail || me.displayName || 'signed in'})`);
    } catch (e) {
      results.push(`Microsoft: FAILED — ${e.message}`);
    }
  }
  const failed = results.some((r) => r.includes('FAILED'));
  ui.showBanner(results.join('   |   '), failed);
}

function makeToolExecutor(token) {
  return async (name, args) => {
    if (name === 'list_inbox') {
      const top = Math.min(Number(args.top) || 15, 50);
      return graph.listInbox(token, { top, search: args.search });
    }
    if (name === 'get_message') {
      const m = await graph.getMessage(token, args.id);
      return {
        id: m.id,
        subject: m.subject || '(no subject)',
        from: m.from?.emailAddress?.address || '',
        bodyText: graph.extractMessageBodyText(m),
      };
    }
    if (name === 'propose_email') {
      ui.openComposeDialog(
        { mode: 'new', to: args.to || '', subject: args.subject || '', body: args.body || '' },
        {
          onSend: (d) => withToken(async (t) => { await graph.sendMail(t, { to: splitAddrs(d.to), subject: d.subject, bodyText: d.body }); ui.showBanner('Sent (queued by Outlook).'); }),
          onSaveDraft: (d) => withToken(async (t) => { await graph.createDraft(t, { to: splitAddrs(d.to), subject: d.subject, bodyText: d.body }); ui.showBanner('Saved to Outlook Drafts.'); }),
        },
      );
      return { status: 'draft_shown', note: 'A new-email draft was shown to the user to review and send.' };
    }
    if (name === 'propose_reply') {
      ui.openComposeDialog(
        { mode: 'reply', body: args.body || '' },
        {
          onSend: (d) => withToken(async (t) => { await graph.replyToMessage(t, args.message_id, d.body); ui.showBanner('Reply sent (queued by Outlook).'); }),
        },
      );
      return { status: 'draft_shown', note: 'A reply draft was shown to the user to review and send.' };
    }
    return { error: `Unknown tool: ${name}` };
  };
}

function showAgent() {
  ui.setAgentActive(true);
  ui.renderChat(chatHistory, onChatSend, chatBusy);
}

async function onChatSend(text) {
  if (chatBusy) return;
  chatHistory.push({ role: 'user', content: text });
  chatBusy = true;
  ui.renderChat(chatHistory, onChatSend, true);
  try {
    const token = await auth.getToken();
    const deps = {
      chatWithTools: (messages, tools) => llm.chatWithTools(messages, tools, cfg.vllm),
      executeTool: makeToolExecutor(token),
    };
    const out = await agent.runAgentTurn(chatHistory, deps);
    chatHistory = out.messages;
    // If the turn ended with no visible text (e.g. it opened a compose dialog), give feedback.
    if (!out.reply || !out.reply.trim()) {
      chatHistory.push({ role: 'assistant', content: 'Done — check the draft dialog if one opened, or ask me anything else.' });
    }
  } catch (e) {
    ui.showBanner(e.message, true);
    chatHistory.push({ role: 'assistant', content: `Error: ${e.message}` });
  } finally {
    chatBusy = false;
    ui.renderChat(chatHistory, onChatSend, false);
  }
}

function openSettings() {
  const form = ui.els.settingsForm();
  form.tenantId.value = cfg.microsoft.tenantId || '';
  form.clientId.value = cfg.microsoft.clientId || '';
  form.redirectUri.value = cfg.microsoft.redirectUri || '';
  form.vllmBaseUrl.value = resolveVllmBaseUrl(cfg.vllm) || '';
  form.vllmApiKey.value = cfg.vllm.apiKey || '';
  form.vllmModel.value = cfg.vllm.model || '';
  ui.els.settingsDialog().showModal();
}

function saveSettings() {
  const form = ui.els.settingsForm();
  const overrides = {
    microsoft: { tenantId: form.tenantId.value, clientId: form.clientId.value, redirectUri: form.redirectUri.value },
    vllm: { baseUrl: form.vllmBaseUrl.value, apiKey: form.vllmApiKey.value, model: form.vllmModel.value },
  };
  saveOverrides({ ...getOverrides(), ...overrides });
  window.location.reload();
}

async function main() {
  try {
    cfg = await loadConfig();
  } catch (e) {
    ui.showBanner(`Config error: ${e.message}. Open Settings to configure.`, true);
    ui.els.settings().addEventListener('click', openSettings);
    return;
  }

  // wire static buttons
  ui.els.settings().addEventListener('click', openSettings);
  ui.els.settingsForm().addEventListener('submit', (ev) => {
    if (ev.submitter && ev.submitter.value === 'save') saveSettings();
  });
  ui.els.refresh().addEventListener('click', refreshInbox);
  ui.els.newEmail().addEventListener('click', startNewEmail);
  ui.els.test().addEventListener('click', testConnection);
  ui.els.agent().addEventListener('click', () => {
    if (ui.els.agent().classList.contains('active')) {
      // toggle back to inbox detail
      ui.setAgentActive(false);
      ui.els.detail().innerHTML = '';
    } else {
      showAgent();
    }
  });

  const missing = validateConfig(cfg);
  if (missing.length) {
    ui.showBanner(`Please complete setup in Settings: ${missing.join('; ')}`, true);
    return;
  }

  await auth.initAuth(cfg.microsoft);
  ui.els.signin().addEventListener('click', async () => {
    try {
      const account = await auth.signIn();
      ui.setSignedIn(account);
      await refreshInbox();
    } catch (e) { ui.showBanner(e.message, true); }
  });
  ui.els.signout().addEventListener('click', async () => {
    await auth.signOut();
    ui.setSignedIn(null);
  });

  const account = auth.getAccount();
  ui.setSignedIn(account);
  if (account) await refreshInbox();
}

main();
