# PowerPilot M365 Bridge — Quick Start

**PowerPilot M365 Bridge** is a Chrome / Edge / Brave browser extension that lets **Microsoft 365 Copilot** build **Power Apps Canvas Apps**, **SharePoint Lists & Columns**, and **Power Automate Cloud Flows** directly in your browser — using only **baseline Microsoft 365 (standard/free-tier)** connectors, with no MCP server or API keys required.

---

## 1. Install & Enable (30 seconds)

1. **Unzip** this folder somewhere permanent on your computer (e.g., `Documents\PowerPilot-M365-Bridge`). *(Don't delete or move the folder after loading it.)*
2. Open your browser's extensions page:
   - **Edge:** `edge://extensions`
   - **Chrome:** `chrome://extensions`
   - **Brave:** `brave://extensions`
3. Turn on **Developer mode**.
4. Click **Load unpacked** and select the **`extension`** subfolder inside the unzipped package.
5. Click the extensions (puzzle) icon in your toolbar and **pin** **PowerPilot M365 Bridge**.

---

## 2. One-Time Setup in Microsoft 365 Copilot (Recommended)

1. Open **Microsoft 365 Copilot** (desktop app or `m365.cloud.microsoft`).
2. Click **Create Agent** (Agent Builder) and paste the contents of `M365_COPILOT_AGENT_INSTRUCTIONS.md` into the **Instructions** field (or click **🤖 Copy Agent Setup** inside the extension's **💬 Copilot** tab).
3. Save your agent — it will now automatically output ready-to-run PowerPilot plans for SharePoint, Power Automate, and Power Apps.

---

## 3. How to Use It

1. Open the tabs you need in your browser:
   - **Power Apps Studio:** `make.powerapps.com` (open a blank or existing Canvas App)
   - **SharePoint site** *(optional, for auto-creating lists/columns)*: open your target `https://<org>.sharepoint.com/sites/<site>`
   - **Power Automate** *(optional, for auto-importing flows)*: open `make.powerautomate.com`
2. Click the **PowerPilot M365 Bridge** toolbar icon to open the **Side Panel** and check the green status dots at the top (click **↻** to refresh).
3. Ask your **M365 Copilot** agent to build or update an app (or generate a prompt from the **💬 Copilot** tab → **📋 Copy Prompt**).
4. Copy Copilot's reply (or click **⚡ Send to Power Apps Studio** if using Copilot in a browser tab), then in the **⚡ Execute** tab click **📋 Clipboard** → **Parse & Validate**.
5. Review the **Baseline M365 Free-Tier & Delegation Lint** check, then click **▶ Run All** (or run step-by-step with **▶**):
   - **SharePoint steps** create your list, custom columns, views, and sample rows automatically on your open SharePoint tab (or click **📋 Console** for a DevTools fallback).
   - **Power Automate steps** compile and upload an official `.zip` Legacy Import package into `make.powerautomate.com` (or download the `.zip` via **📦 .zip**).
   - **Power Apps steps** create/rename screens, write `App.Formulas` / control formulas into Monaco, and paste responsive YAML layouts. *(Click **Allow** when the browser asks for clipboard access on `make.powerapps.com`.)*
   - **Manual pause steps** pause with a checklist (e.g., connecting a newly created SharePoint list in Studio's Data pane) — click **✓ Done — Continue** when ready.
6. **Fixing errors:** Open the **🔍 Studio** tab → **🔄 Inspect** → **🔁 Fix in Copilot** to copy live errors and Tree View context straight back into Copilot.
