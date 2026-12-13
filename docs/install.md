# Install Pi for Excel

> 中文用户:简要中文安装与模型配置指南见 [README.zh-CN.md](../README.zh-CN.md)。

Start with the hosted add-in if you want to try Pi without installing Node.js or running commands.

## Install in Excel on the web

1. **[Download the Excel add-in file](https://pi-for-excel.vercel.app/manifest.prod.xml)** and save it as `manifest.prod.xml`.
2. Open a blank workbook in [Excel on the web](https://www.office.com/launch/excel). Choose **Home → Add-ins → More Settings → Upload My Add-in** and select the file. Some versions put **Upload My Add-in** under **My Add-ins → Manage My Add-ins**.
3. Choose **Open Pi** in the ribbon or Add-ins menu.

If **Upload My Add-in** is missing, your organization may block custom add-ins. Ask your Microsoft 365 admin rather than disabling security settings. [Microsoft's web install guide](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing#manually-sideload-an-add-in-to-office-on-the-web) shows where to find the upload. The add-in is registered in this browser, not added to the workbook.

**Testing changes from this fork?** The hosted manifest opens upstream's hosted release. Use a manifest pointing to the fork's exact test build instead; the [developer setup](../README.md#developer-quick-start) is separate.

## Or install on desktop

### Mac

1. Download the file above. In Finder, press **Cmd + Shift + G** and open `~/Library/Containers/com.microsoft.Excel/Data/Documents/`.
2. Copy the file into the **wef** folder. If the folder is missing, create it in Finder.
3. Quit Excel completely (**Cmd + Q**), reopen it, and choose **Insert → My Add-ins → Pi for Excel**. See [Microsoft's Mac instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac).

### Windows

Excel on the web is simpler. For desktop, follow [Microsoft's Windows instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/create-a-network-shared-folder-catalog-for-task-pane-and-content-add-ins) to register a dedicated network folder you control under **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs**. Put the file there, restart Excel, then choose **Home → Add-ins → Advanced → Shared Folder → Pi for Excel**. On a managed computer, ask IT. **XML Expansion Packs** is not the add-in installer.

## Connect a model and try it

### OpenRouter or another API-key provider

1. On Pi's welcome screen choose **OpenRouter**, or find it in **Settings → Model providers**. Create a key in [OpenRouter](https://openrouter.ai/settings/keys) if you don't have one.
2. Paste the key into the provider's key field and save. Don't paste it into a chat or workbook.
3. Pick a model. For an initial test with no model charges, choose an explicitly free model. A provider account or key does not make paid models free.
4. In a blank workbook, ask **“What sheets do I have?”** Check that Pi names your sheet rather than relying on a generic greeting.

Most API-key models do not need the optional proxy. If Pi says a particular OpenRouter model needs it, pick a different model or follow the proxy instructions below.

### Ollama Cloud

You do not need to install Ollama to use its cloud service. Create an [Ollama API key](https://ollama.com/settings/keys), then choose the Ollama Cloud preset under custom gateways in Pi. Paste the key into the preset, enter a tool-capable cloud model ID, and save. The cloud service receives the prompts for that model and may have usage limits. See [Ollama’s comparison of local and cloud authentication](https://docs.ollama.com/api/authentication).

### Ollama on this computer

1. [Install and open Ollama](https://ollama.com/download) and make sure a tool-capable model is downloaded on the same computer as Excel.
2. In Pi, find the custom gateway settings and choose **Use Ollama on this computer**. Select or enter the installed model's exact name and save the gateway. Then choose its model in Pi.
3. Leave the key field blank for a local Ollama server. For a remote OpenAI-compatible gateway that requires credentials, use its assigned HTTPS address and key instead.

If your Excel host blocks access to a local app, use a supported desktop setup or an administrator-approved gateway. Don't expose Ollama to the internet or open it to every website.

### Custom OpenAI-compatible gateway (company or local)

Use this when your org exposes an OpenAI-compatible endpoint (or for local OpenAI-compatible servers).

1. In Pi, open `/settings`
2. Under **Custom OpenAI-compatible gateways**, set:
   - **Endpoint** (base URL)
   - **Model** (model ID)
   - **API key** (optional for some local servers)
3. Save the gateway, then choose its model from `/model`

Notes:
- If your gateway is publicly reachable over HTTPS, you can usually connect directly (no proxy).
- For localhost/private endpoints via the local proxy, you may need to configure proxy host policy env vars (for example `ALLOWED_TARGET_HOSTS`, `ALLOW_LOOPBACK_TARGETS`, or `ALLOW_PRIVATE_TARGETS`) when starting `pi-for-excel-proxy`.

### OAuth / account login (Anthropic, OpenAI ChatGPT, Google Code Assist/Antigravity, GitHub Copilot)

1. In `/login`, click **Login with …**
2. Complete login in the browser window that opens
3. Return to Excel and complete any prompt shown
   - With the local proxy running, ChatGPT, Anthropic, and Google OAuth should continue automatically after the browser redirects to localhost.
   - If automatic capture is unavailable, your browser may land on a page that says **"can't be reached"** — that's normal! Copy the full URL from the browser address bar and paste it when prompted in Pi for Excel.
   - Some Google workspace tiers may also ask for a Google Cloud project ID during setup

If login fails with a CORS/network error, follow the next section.

---

## OAuth logins and CORS proxy

Some OAuth/token endpoints are blocked by CORS inside Office webviews (especially on macOS WKWebView).

Typical symptoms:
- `Login was blocked by browser CORS`
- `Load failed`
- `Failed to fetch`

> **Managed / org rollout?** Instead of a proxy on every machine, IT can host one central proxy for everyone — see [Org-hosted central CORS proxy](./central-proxy.md).

### What to do

1. Run a local HTTPS proxy on the same machine as Excel (defaults to `https://localhost:3003`):

> ⚠️ **You may be asked for your Mac password** during this step. The proxy creates a local security certificate so Excel can talk to it securely. This is a one-time setup. If you are not an admin on this machine, ask your IT team to run this step for you.

If you already have Node.js:

```bash
npx -y pi-for-excel-proxy@latest
```

If you do not have Node.js (or are unsure):

```bash
curl -fsSL https://piforexcel.com/proxy | sh
```

2. In Pi, open `/settings` → **Proxy**:
   - enable **Proxy**
   - set URL to the URL printed by the proxy (normally `https://localhost:3003`; if 3003 is busy for another service, it will choose a random free port and print that URL)

3. Retry OAuth login

Quick proxy sanity check (advanced):
- In Terminal, run:

```bash
curl -k -i -s \
  'https://localhost:3141/api-proxy/google-cloudcode/v1internal:streamGenerateContent?alt=sse' \
  -X POST -H 'content-type: application/json' -d '{}' | head
```

- `401` means proxy routing is working (request reached Google, but without auth token).
- `404` usually means a proxy/path issue.
- Use single quotes around the URL in zsh so `?alt=sse` is not treated as a glob.

Notes:
- Keep the proxy URL on **HTTPS** (`https://...`), not HTTP.
- API-key providers generally work without proxy.
- While a browser OAuth login is in progress, the local proxy binds a loopback-only callback listener so ChatGPT (`http://localhost:1455/auth/callback`), Anthropic (`http://localhost:53692/callback`), Google Code Assist (`http://localhost:8085/oauth2callback`), and Google Antigravity (`http://localhost:51121/oauth-callback`) can capture browser callbacks automatically. The listener is released once the callback is captured or about a minute after the login stops waiting, so other apps (such as the Codex CLI on port 1455) can use these ports the rest of the time. If a port is busy, the affected login still works via the manual URL paste fallback.
- `3141` is the add-in/dev-server port; the local proxy normally uses `3003`.
- GPT-5.6 Luna on the ChatGPT provider requires the current proxy's Codex WebSocket bridge. `https://localhost:3003/healthz` must advertise both `X-Pi-For-Excel-Proxy: 1` and `X-Pi-For-Excel-Codex-WebSocket-Bridge: 1`.
- If an older proxy is running, stop that process and rerun `npx -y pi-for-excel-proxy@latest`; the current CLI intentionally refuses to reuse an outdated listener.
- If a healthy compatible proxy is already running on `3003`, the CLI reports that and exits instead of starting a duplicate.
- If port `3003` is busy for some other reason, the CLI automatically chooses a random free port. Copy the printed `https://localhost:<port>` URL into `/settings` → **Proxy**.
- To force a specific port, set `PORT` and use that same URL in settings:

```bash
PORT=3005 npx pi-for-excel-proxy
```

---

## Updates

A hosted manifest loads the URL inside that file; it does not load a particular Git branch. To pick up updates at the same URL, close and reopen Pi.

- Normal case: close/reopen Excel taskpane to pick up latest version.
- Rare case (manifest changes): download the new `manifest.prod.xml` and upload it again in Excel.

---

## Troubleshooting

### Pi does not appear in My Add-ins
- Re-open Excel and try again
- Ensure you uploaded `manifest.prod.xml` (not the localhost dev manifest)

### Windows mentions XML Expansion Packs
- That is the wrong installer. Use the web upload or the Windows trusted add-in catalog described above.

### Taskpane opens but is blank
- Your network may block `https://pi-for-excel.vercel.app`
- Try a different network / VPN setting

### I installed, but changes are not visible
- Close and reopen Excel to clear cached taskpane state

### Do I need to install a separate Office.js bridge?
- No — Office.js support comes from Excel itself when you install Pi with `manifest.prod.xml`
- You do **not** need `generator-office`, Yeoman, or any extra Office.js package to use the hosted add-in
- The optional local helper services are only for OAuth proxying, native Python / LibreOffice, and tmux

### OAuth login still fails
- Confirm proxy is running and reachable at the exact URL in `/settings`
- Confirm proxy URL is `https://localhost:<port>` (not `http://`)
- Try API key auth as a fallback

---

## Developer setup (separate)

If you want to run from source (`localhost`, Vite, mkcert), use the root README: [Developer Quick Start](../README.md#developer-quick-start).
