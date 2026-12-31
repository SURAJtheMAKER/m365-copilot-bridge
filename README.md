# Microsoft 365 Copilot Bridge (v1.1.0 — Native GitHub Copilot Chat Provider)

A lightweight, zero-UI Visual Studio Code extension that discovers and exposes the **exact Microsoft 365 Copilot models enabled on your M365 license** natively inside **GitHub Copilot Chat** — designed specifically for machines where the **Microsoft 365 Copilot** app uses a **different Microsoft 365 username and password** than the Windows OS login, while coexisting side-by-side with **Harvard AI Sandbox Copilot**.

---

## 🌟 Key Capabilities

1. **Real Microsoft 365 Copilot Web Sign-On (`copilot.cloud.microsoft/chat/`)**:
   - Opens Microsoft's real M365 Copilot web app in an isolated Chromium profile (`~/.m365-copilot-bridge/browser-profile`) over hardened OS pipes (`--remote-debugging-pipe`, zero open localhost ports, Windows SSO disabled via `--auth-server-allowlist=_`) so Conditional Access, MFA, and separate M365 accounts work cleanly without hitting `nativeclient` `access_denied`.
   - Captures your live Sydney credentials, FOCI `refresh_token` (or headless silent profile renewal), and `OhpAuth` web session cookies strictly inside OS-encrypted `vscode.SecretStorage`.
2. **Exact License-Tagged Live Model Picker Sync**:
   - Reads your account's live M365 Copilot model selector directly from `window.__staticRouterHydrationData`, `GET /chat/` HTML bootstrap, and `RefreshNavPane` (`availableModelSelectionOptions`), strictly excluding tenant-disabled or unlicensed models and matching the exact titles shown in your M365 Copilot app.
3. **Native Dual-Surface GitHub Copilot Chat Integration**:
   - Registers both native `vscode.LanguageModelChatProvider` (`vendor: "m365-copilot"`) and a dedicated loopback OpenAI `/v1` bridge on `127.0.0.1:11437` (`customendpoint/Microsoft 365 Copilot/*` in `chatLanguageModels.json`), running cleanly alongside Harvard AI Sandbox (`127.0.0.1:11436`) without conflict.
   - Supports **Ask**, **Edit**, **Plan**, and **Agent** modes, inline code diffs, Keep/Undo checkpoints, MCP tools, and collapsible reasoning (`ChainOfThoughtSummary`).

---

## 📦 Installation & Quick Start

1. Install the packaged VSIX in VS Code:
   - **VS Code UI**: Open **Extensions** (`Ctrl+Shift+X`) → **`...`** → **Install from VSIX...** → select `dist/m365-copilot-bridge-1.1.0.vsix`.
   - **CLI**:
     ```powershell
     code --install-extension "m365-copilot-bridge\dist\m365-copilot-bridge-1.1.0.vsix"
     ```
2. Reload VS Code (`Ctrl+Shift+P` → **Developer: Reload Window**).
3. Run **`Microsoft 365 Copilot Bridge: Sign In with Microsoft 365 Account (Isolated Sign-On)`**, sign in with your separate M365 username, password, and MFA, and wait until the Copilot chat box finishes loading — the window will capture your live licensed models and close automatically.
