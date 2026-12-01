# Chrome Web Store & Microsoft Edge Add-ons Submission Guide

## 1. Upload File
Use the store-formatted ZIP (with `manifest.json` at the root):
`dist/PowerPilot-M365-Bridge-store-v1.0.0.zip`

*(You do **not** sign the ZIP yourself — Google/Microsoft automatically signs the extension upon approval.)*

---

## 2. Store Listing Copy (Ready to Paste)

- **Name:** `PowerPilot M365 Bridge`
- **Summary (≤ 132 chars):**
  `Bridge Microsoft 365 Copilot with Power Apps Studio, SharePoint Lists, and Power Automate using baseline M365 connectors.`
- **Category:** `Developer Tools` (or `Productivity`)
- **Visibility:**
  - Choose **Unlisted** if you only want colleagues with the direct link to install it (recommended for internal/team sharing).
  - Choose **Public** if you want it searchable on the store.

### Detailed Description
```text
PowerPilot M365 Bridge connects Microsoft 365 Copilot with Microsoft Power Apps Canvas Studio (make.powerapps.com), SharePoint Online, and Power Automate (make.powerautomate.com) directly in your browser — with no MCP server, API keys, or external backend required.

Key Features:
• Power Apps Canvas Studio Automation: Creates screens, writes Power Fx formulas directly into the Monaco formula bar, selects controls/properties, and pastes validated responsive YAML layouts.
• SharePoint List & Column Automation: Automatically creates SharePoint lists, custom columns, default views, and optional sample rows on your open SharePoint site (plus a 1-click DevTools console fallback).
• Power Automate Cloud Flow Builder: Compiles baseline M365 standard flows into official Power Automate Legacy Import (.zip) packages and uploads them into make.powerautomate.com.
• Baseline M365 Free-Tier & Delegation Linter: Pre-checks plans for Premium connectors (Dataverse, SQL, HTTP) and non-delegable SharePoint Power Fx before execution.
• 100% Local & Private: Runs entirely in your browser with zero external servers or telemetry.
```

---

## 3. Chrome Web Store Privacy Tab — Permission Justifications (Ready to Paste)

- **Single Purpose Description:**
  `Allows users to execute structured Microsoft 365 Copilot build plans in their open Power Apps Canvas Studio, SharePoint Online, and Power Automate browser tabs.`
- **`sidePanel`:**
  `Displays the PowerPilot control workspace alongside Power Apps Studio so users can review, lint, and step through build plans.`
- **`storage`:**
  `Stores user-calibrated DOM selector overrides locally (chrome.storage.local) and tracks active tab/frame references during the session (chrome.storage.session).`
- **`tabs`:**
  `Detects open Power Apps Studio, SharePoint, Power Automate, and M365 Copilot tabs so the user can choose which tab to target.`
- **`activeTab` / `scripting`:**
  `Identifies the active Power Apps Studio authoring iframe and injects the content script into already-open Microsoft 365 tabs when triggered by the user.`
- **`clipboardWrite`:**
  `Places validated Power Apps YAML onto the clipboard so Power Apps Studio's native "Paste code" feature can instantiate controls, and lets users copy prompts or console scripts.`
- **`clipboardRead`:**
  `Allows users to click the "Clipboard" button in the Side Panel to import a plan copied from the desktop Microsoft 365 Copilot app.`
- **Host Permissions (`*.powerapps.com`, `*.powerplatform.com`, `*.sharepoint.*`, `*.powerautomate.com`, `m365.cloud.microsoft`, `copilot.cloud.microsoft`, `*.microsoft365.com`, `www.office.com`, `teams.microsoft.com`, `teams.cloud.microsoft`):**
  `Required solely to interact with Power Apps Canvas Studio UI, create SharePoint lists on the user's open SharePoint site, upload flow packages in Power Automate, and optionally relay prompts/code blocks with M365 Copilot web chat.`
- **Remote Code:** `No, I am not using remote code.` (All code is bundled inside the extension package.)
- **Data Usage Certification:** Check that you do **not** collect or sell user data.

---

## 4. Publishing Steps

### Option A: Chrome Web Store (Works on Chrome, Brave, and Edge)
1. Sign in at `https://chrome.google.com/webstore/devconsole` ($5 one-time developer registration fee).
2. Click **New Item** → upload `dist/PowerPilot-M365-Bridge-store-v1.0.0.zip`.
3. Paste the listing copy, permission justifications, a hosted link to `store/PRIVACY_POLICY.md` (e.g., GitHub/Gist), and at least one `1280x800` screenshot of the Side Panel next to Power Apps Studio.
4. Under **Distribution → Visibility**, select **Unlisted** (or **Public**) and click **Submit for Review** (typically 1–3 business days).
5. Share the resulting `https://chromewebstore.google.com/detail/...` link with your colleague.

### Option B: Microsoft Edge Add-ons (Free — $0)
1. Sign in at `https://partner.microsoft.com/dashboard/microsoftedge` (free developer account).
2. Upload the exact same `dist/PowerPilot-M365-Bridge-store-v1.0.0.zip` and paste the same listing copy & justifications.
3. Choose **Hidden** (link-only) or **Public** and submit for review.

> **Enterprise IT Note:** If your colleague's tenant uses a strict **extension allowlist** (blocking all store extensions by default), share the published **Extension ID** with their IT admin so they can add it to the browser allowlist policy.
