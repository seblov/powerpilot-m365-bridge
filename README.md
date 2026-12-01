# PowerPilot M365 Bridge

A **zero-build Chrome & Microsoft Edge (Manifest V3) browser extension** that bridges **Microsoft 365 Copilot** (`m365.cloud.microsoft`, `copilot.cloud.microsoft`, Teams, or Edge Copilot sidebar) with **Power Apps Canvas Studio** (`make.powerapps.com`) — **no MCP server, no API key, and no Cowork browser agent required**.

Built specifically for makers creating **Desktop & Mobile Canvas Apps** on a **baseline Microsoft 365 ("free-tier") subscription** (SharePoint Lists, Office 365 Users, Outlook, Microsoft Teams, OneDrive/Excel, Planner).

---

## Key Capabilities

1. **Direct M365 Copilot ↔ Power Apps Studio Bridge**
   - Detects `powerpilot` JSON Action Plans, Power Apps `Paste code` YAML blocks, and Power Fx snippets right inside M365 Copilot chat and attaches an inline **⚡ Send to Power Apps Studio** button.
   - Injects tailored system prompts or Studio error feedback directly into your open M365 Copilot tab (or copies to clipboard if you use Edge Sidebar / Teams Desktop).
2. **Real Browser Automation Inside `make.powerapps.com`**
   - Automatically discovers the active Power Apps Studio authoring iframe (handling multi-iframe Studio shells).
   - **YAML Paste Code (`paste_yaml`)**: Creates whole responsive screens, AutoLayout containers, galleries, inputs, and buttons via Studio's native Paste Code mechanism — and automatically validates/fixes YAML syntax (`=`, indentation, multiline `|` for `{ Key: Val }` records, and splits root `Screen` YAML into `create_screen` + `paste_yaml`!).
   - **Direct Monaco Formula Bar Bridge (`set_property` / `set_formula`)**: Uses a `MAIN`-world Monaco editor hook (preserving `Ctrl+Z` Undo and reading live Power Fx diagnostic squiggles!) with automatic `textarea.inputarea` paste fallback.
   - **Tree View & Property Automation**: Selects controls (auto-expanding collapsed containers), picks properties from the Property Dropdown, creates & renames screens, inserts controls, and reads existing control YAML (`View code`).
   - **Human-in-the-Loop Pause (`manual_step`)**: Cleanly pauses with a checklist when you need to connect an org-specific SharePoint list in the Data pane.
3. **Baseline M365 Free-Tier & SharePoint Delegation Linter**
   - Pre-scans every Copilot-generated plan BEFORE execution and flags:
     - **Premium Connectors** (Dataverse, SQL Server, HTTP / Entra HTTP, Custom Connectors, AI Builder, third-party connectors) with baseline M365 alternatives.
     - **SharePoint Non-Delegable Power Fx** (`Search()`, `in`, `Lower()`/`Upper()`/`Len()` inside `Filter()`, `CountRows(Filter(...))`) with exact delegable rewrites.
     - **Responsive Desktop/Mobile & Canvas Best Practices** (e.g., deprecated `Navigate()` in `App.OnStart`, hardcoded widths).
4. **Built-in Selector Self-Test & Visual Calibrator**
   - If Microsoft changes Power Apps Studio's DOM, open the **⚙ Calibrate** tab, run **Self-Test**, and click **🎯 Pick** to click any Studio UI element and save a durable override.

---

## Install in Microsoft Edge or Google Chrome (30 seconds)

No build step or `npm install` is required to use the extension.

1. Open **`edge://extensions`** (Microsoft Edge) or **`chrome://extensions`** (Google Chrome).
2. Turn on **Developer mode** (toggle in the left sidebar on Edge, or top-right on Chrome).
3. Click **Load unpacked**.
4. Select the **`extension`** folder inside this project:
   ```text
   C:\Users\selo02\.gemini\antigravity\scratch\powerpilot-m365-bridge\extension
   ```
5. Pin **PowerPilot M365 Bridge** to your toolbar and click its icon to open the Side Panel.

> **Important browser permission:** The first time you run a `paste_yaml` step on `make.powerapps.com`, your browser will ask to allow clipboard access for Power Apps Studio. Click **Allow** so Studio's native **Paste code** feature can read the validated YAML.

---

## Recommended Workflow

### Option A: One-Time Reusable M365 Copilot Agent (Best Experience!)
1. Open `https://m365.cloud.microsoft` (or `https://copilot.cloud.microsoft`).
2. Click **Create Agent** (Agent Builder) and paste the instructions from `copilot-agent-instructions/M365_COPILOT_AGENT_INSTRUCTIONS.md` (or click **🤖 Copy Agent Setup** in the Side Panel's **💬 Copilot** tab).
3. Now you can simply ask your agent: *"Build a responsive Asset Checkout app on SharePoint list `Assets` with barcode scanning on mobile and an admin table on desktop."*
4. Click **⚡ Send to Power Apps Studio** directly on Copilot's response!

### Option B: Ad-Hoc Chat in Any M365 Copilot Surface
1. Open your Canvas App in **`https://make.powerapps.com`** (wait for Studio to finish loading).
2. Open the **PowerPilot M365** Side Panel → **💬 Copilot** tab.
3. Choose **Responsive (Both)**, **Desktop 16:9**, or **Mobile 9:16**, tick your baseline M365 connectors (e.g., SharePoint + Office 365 Users + Outlook), describe what you want, and click **🚀 Send Prompt to M365 Copilot Tab** (or **📋 Copy Prompt** for Edge Sidebar / Teams Desktop).
4. When Copilot replies, click **⚡ Send to Power Apps Studio** (or **📋 Clipboard** in the **⚡ Execute** tab).
5. Review the **Baseline M365 Free-Tier & Delegation Lint** report, then click **▶ Run All** or **⏭ Next Step**!
6. If Power Apps Studio shows any formula errors, open the **🔍 Studio** tab → **🔄 Inspect** → **🔁 Fix in Copilot** to send the exact errors + Tree View back to Copilot for a one-click patch!

---

## Running Automated Tests

Requires Node.js 20+ (zero external npm packages needed):

```powershell
npm test
npm run verify:manifest
```
