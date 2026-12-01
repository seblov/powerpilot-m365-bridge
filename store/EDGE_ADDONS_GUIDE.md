# Microsoft Edge Add-ons Submission Walkthrough (Free / $0)

Follow these exact steps in **Microsoft Partner Center** to publish **PowerPilot M365 Bridge** as an officially Microsoft-signed Edge extension (either **Hidden** for link-only sharing with colleagues, or **Public**).

---

## Step 1: Register for Edge Add-ons Partner Center (Free)
1. Go to `https://partner.microsoft.com/dashboard/microsoftedge` and sign in with a Microsoft account (personal MSA or work account).
2. Complete the free **Microsoft Edge** program registration (takes ~2 minutes, no fee).

---

## Step 2: Create New Extension & Upload Package
1. In the Partner Center dashboard, click **Create new extension**.
2. Upload:
   `dist\PowerPilot-M365-Bridge-store-v1.0.0.zip`
3. Wait a few seconds for Partner Center to validate `manifest.json` (Manifest V3). Click **Continue**.

---

## Step 3: Availability
- **Visibility:** Select **Hidden** *(recommended for sharing with colleagues via direct link — still officially Microsoft-signed!)* or **Public**.
- **Markets:** Leave default (**All markets**).

---

## Step 4: Properties
- **Category:** `Developer Tools`
- **Privacy Policy URL:** Host `store\PRIVACY_POLICY.md` at a public URL (e.g. a public GitHub Gist raw/page link) and paste the URL here.
- **Website URL (optional):** Your repo or team page (can leave blank if optional).

---

## Step 5: Store Listings → English (United States)
- **Extension name:** `PowerPilot M365 Bridge`
- **Short description:**
  `Bridge Microsoft 365 Copilot with Power Apps Studio, SharePoint Lists, and Power Automate using baseline M365 connectors.`
- **Description:**
  ```text
  PowerPilot M365 Bridge connects Microsoft 365 Copilot with Microsoft Power Apps Canvas Studio (make.powerapps.com), SharePoint Online, and Power Automate (make.powerautomate.com) directly in your browser — with no MCP server, API keys, or external backend required.

  Key Features:
  • Power Apps Canvas Studio Automation: Creates screens, writes Power Fx formulas directly into the Monaco formula bar, selects controls and properties, and pastes validated responsive YAML layouts.
  • SharePoint List & Column Automation: Automatically creates SharePoint lists, custom columns, default views, and optional sample rows on your open SharePoint site (plus a 1-click DevTools console fallback).
  • Power Automate Cloud Flow Builder: Compiles baseline M365 standard flows into official Power Automate Legacy Import (.zip) packages and uploads them into make.powerautomate.com.
  • Baseline M365 Free-Tier & Delegation Linter: Pre-checks plans for Premium connectors (Dataverse, SQL, HTTP) and non-delegable SharePoint Power Fx before execution.
  • 100% Local & Private: Runs entirely in your browser with zero external servers or telemetry.
  ```
- **Extension logo (`300x300` PNG):** Upload `store\assets\logo-300x300.png`
- **Screenshots (`1280x800` or `640x400` PNG):** Take 1 screenshot of Edge/Brave with Power Apps Studio open on the left and the PowerPilot Side Panel open on the right, and upload it here.

---

## Step 6: Notes for Certification (Paste This!)
Microsoft Edge reviewers use this box to test your extension quickly without getting stuck on M365 tenant login:

```text
PowerPilot M365 Bridge is a 100% local developer productivity extension (no external servers, no telemetry, no remote code).

How to test without a paid Microsoft 365 Copilot license:
1. Click the PowerPilot M365 Bridge toolbar icon to open the Side Panel.
2. On the "Execute" tab, click the built-in "Sample" button to load a sample WMS Ticket System plan (SharePoint list creation, Power Automate standard flow package, and Power Apps Studio YAML/formulas).
3. Observe the built-in Baseline M365 Free-Tier & SharePoint Delegation Linter report and step queue.
4. Click the ".zip" button on the Power Automate step to verify local Legacy Import .zip generation, or click "Console" on the SharePoint step to verify local script generation.
5. On the "Copilot" tab, verify local prompt generation for Responsive/Desktop/Mobile Canvas Apps.

When the user has an authenticated Power Apps Studio (make.powerapps.com), SharePoint Online (*.sharepoint.com), or Power Automate (make.powerautomate.com) tab open, clicking "Run" executes those validated steps directly in the user's own browser tabs.
```

---

## Step 7: Publish & Share
1. Click **Publish** (Microsoft Edge Add-ons review typically takes 1–5 business days).
2. Once approved, Partner Center gives you a direct **Edge Add-ons Store URL** (`https://microsoftedge.microsoft.com/addons/detail/...`) and an official **Extension ID**.
3. Send that Store URL to your colleague — they can click **Get** in Microsoft Edge with **Developer Mode turned OFF**.
4. *(If their IT uses a strict extension allowlist, send their IT admin the Extension ID from Partner Center to approve.)*
