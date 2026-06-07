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
  2) Edit web/config.json:
       - microsoft.tenantId, microsoft.clientId
       - vllm.host + vllm.port (or vllm.baseUrl), vllm.model, vllm.apiKey (if needed)
     PORT NOTE: app.port defaults to 5500. If you change it, you MUST update these four
     in lockstep, or sign-in fails with a redirect-URI-mismatch error:
       - app.port in web/config.json
       - the port in microsoft.redirectUri in web/config.json
       - the port in the Python command (see start-python.txt)
       - the SPA redirect URI in the Azure app registration
     CAUTION: do not commit a web/config.json that contains a real vllm.apiKey.
     (clientId and tenantId are not secrets, but an API key is.)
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

TROUBLESHOOTING
  - Click "Test connection" first; it isolates vLLM vs Microsoft so you know which side failed.
  - vLLM line shows FAILED -> the vLLM server must allow CORS from http://localhost:5500,
    and the base URL/model in config must be correct.
  - Microsoft sign-in says "needs admin approval" / AADSTS65001 -> an admin must grant
    tenant-wide consent for the app's permissions.
  - Sign-in popup is blocked -> allow popups for http://localhost:5500 in your browser.
  - Redirect-URI mismatch (AADSTS50011) -> the Azure SPA redirect URI must exactly equal
    http://localhost:5500 (or your changed port).
