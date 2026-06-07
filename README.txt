Portable Cowork — AI assistant for Outlook (portable, no installation)

WHAT IT DOES
  Summarize inbox email, draft new email, and AI-reply to email, using your company's
  internal vLLM. Email content stays on the company network.

FIRST-TIME SETUP (admin / one-time)
  1) Register an app in Microsoft Entra (Azure AD):
       - Redirect URI, platform type "Single-page application (SPA)" = http://localhost:5500
       - API permissions (delegated): User.Read, Mail.Read, Mail.Send, Mail.ReadWrite
       - Grant admin consent if your tenant requires it
       - Copy the Application (client) ID and Directory (tenant) ID
  2) Edit config.json in this folder:
       - microsoft.tenantId, microsoft.clientId
       - vllm.host + vllm.port (or vllm.baseUrl), vllm.model, vllm.apiKey (if needed)
  3) Make sure the vLLM server allows CORS from http://localhost:5500

RUN IT
  Windows (recommended): right-click "Start (Windows).ps1" -> Run with PowerShell.
  Any PC with Python:     see start-python.txt.
  Your browser opens http://localhost:5500. Click "Sign in", then use the Inbox.

NOTES
  - Nothing is installed. This whole folder is portable (copy it / run from USB).
  - "Sent" means Outlook accepted the message for delivery (HTTP 202), not yet delivered.
  - You may be asked to sign in again about once a day (token lifetime).
  - Settings (gear icon) lets you change tenant/client/vLLM values without editing files.
