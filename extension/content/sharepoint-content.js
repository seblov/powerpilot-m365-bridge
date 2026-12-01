(() => {
  if (window.__POWERPILOT_SHAREPOINT_CONTENT_INSTALLED__) return;
  window.__POWERPILOT_SHAREPOINT_CONTENT_INSTALLED__ = true;

  function detectWebUrl() {
    // Match /sites/<SiteName>, /teams/<TeamName>, or /personal/<User>
    const match = location.pathname.match(/^\/(sites|teams|personal)\/[^/]+/i);
    if (match) return `${location.origin}${match[0]}`;
    return location.origin;
  }

  async function fetchRequestDigest(webUrl) {
    const res = await fetch(`${webUrl}/_api/contextinfo`, {
      method: 'POST',
      credentials: 'same-origin',
      headers: {
        Accept: 'application/json;odata=verbose'
      }
    });
    if (!res.ok) {
      const txt = await res.text().catch(() => '');
      throw new Error(`SharePoint auth/digest error (${res.status}). Make sure you are signed into this SharePoint site. ${txt.slice(0, 140)}`);
    }
    const json = await res.json();
    const digest = json?.d?.GetContextWebInformation?.FormDigestValue;
    if (!digest) throw new Error('SharePoint returned an empty FormDigestValue.');
    return digest;
  }

  async function createOrUpdateSharePointList(action) {
    const listName = String(action.listName || '').trim();
    if (!listName) {
      return { ok: false, error: 'listName is required for create_sharepoint_list.' };
    }

    const webUrl = detectWebUrl();
    const safeTitle = listName.replace(/'/g, "''");
    const digest = await fetchRequestDigest(webUrl);

    const headers = {
      Accept: 'application/json;odata=verbose',
      'Content-Type': 'application/json;odata=verbose',
      'X-RequestDigest': digest
    };

    // 1. Check if list already exists (idempotent)
    let listMeta = null;
    let listCreated = false;

    const existingRes = await fetch(
      `${webUrl}/_api/web/lists/getbytitle('${encodeURIComponent(safeTitle)}')?$select=Id,Title,ListItemEntityTypeFullName`,
      {
        credentials: 'same-origin',
        headers: { Accept: 'application/json;odata=verbose' }
      }
    );

    if (existingRes.ok) {
      listMeta = (await existingRes.json())?.d;
    } else if (existingRes.status === 404) {
      const createRes = await fetch(`${webUrl}/_api/web/lists`, {
        method: 'POST',
        credentials: 'same-origin',
        headers,
        body: JSON.stringify({
          __metadata: { type: 'SP.List' },
          BaseTemplate: 100,
          Title: listName,
          Description: action.description || ''
        })
      });
      if (!createRes.ok) {
        const errText = await createRes.text().catch(() => '');
        return {
          ok: false,
          error: `Failed to create list '${listName}' (${createRes.status}): ${errText.slice(0, 220)}`
        };
      }
      listMeta = (await createRes.json())?.d;
      listCreated = true;
    } else {
      const errText = await existingRes.text().catch(() => '');
      return {
        ok: false,
        error: `Could not inspect list '${listName}' (${existingRes.status}): ${errText.slice(0, 200)}`
      };
    }

    // 2. Fetch existing columns so we only create missing ones
    const fieldsRes = await fetch(
      `${webUrl}/_api/web/lists/getbytitle('${encodeURIComponent(safeTitle)}')/fields?$select=InternalName,Title`,
      {
        credentials: 'same-origin',
        headers: { Accept: 'application/json;odata=verbose' }
      }
    );
    const existingFields = new Set();
    if (fieldsRes.ok) {
      const fieldsJson = await fieldsRes.json();
      for (const f of fieldsJson?.d?.results || []) {
        if (f.InternalName) existingFields.add(f.InternalName.toLowerCase());
        if (f.Title) existingFields.add(f.Title.toLowerCase());
      }
    }

    const createdColumns = [];
    const skippedColumns = [];
    const failedColumns = [];
    const columnPayloads = Array.isArray(action.columnPayloads) ? action.columnPayloads : [];

    for (const col of columnPayloads) {
      const colName = col.name || col.payload?.Title;
      if (!colName) continue;

      if (existingFields.has(colName.toLowerCase())) {
        skippedColumns.push(colName);
        continue;
      }

      const addRes = await fetch(
        `${webUrl}/_api/web/lists/getbytitle('${encodeURIComponent(safeTitle)}')/fields`,
        {
          method: 'POST',
          credentials: 'same-origin',
          headers,
          body: JSON.stringify(col.payload)
        }
      );

      if (!addRes.ok) {
        const errTxt = await addRes.text().catch(() => '');
        failedColumns.push(`${colName} (${addRes.status}: ${errTxt.slice(0, 100)})`);
        continue;
      }

      const createdField = (await addRes.json())?.d;
      const internalName = createdField?.InternalName || colName;
      createdColumns.push(internalName);

      if (action.addToDefaultView !== false) {
        await fetch(
          `${webUrl}/_api/web/lists/getbytitle('${encodeURIComponent(safeTitle)}')/DefaultView/ViewFields/AddViewField('${encodeURIComponent(internalName)}')`,
          {
            method: 'POST',
            credentials: 'same-origin',
            headers
          }
        ).catch(() => {});
      }
    }

    // 3. Optional seed sample items (only when list is empty so re-running never duplicates)
    let seededCount = 0;
    const seedItems = Array.isArray(action.seedItems) ? action.seedItems : [];
    if (seedItems.length > 0 && listMeta?.ListItemEntityTypeFullName) {
      const checkItemsRes = await fetch(
        `${webUrl}/_api/web/lists/getbytitle('${encodeURIComponent(safeTitle)}')/items?$top=1&$select=Id`,
        {
          credentials: 'same-origin',
          headers: { Accept: 'application/json;odata=verbose' }
        }
      );
      const hasRows = checkItemsRes.ok && (((await checkItemsRes.json())?.d?.results || []).length > 0);

      if (!hasRows || action.forceSeed) {
        for (const row of seedItems) {
          const itemRes = await fetch(
            `${webUrl}/_api/web/lists/getbytitle('${encodeURIComponent(safeTitle)}')/items`,
            {
              method: 'POST',
              credentials: 'same-origin',
              headers,
              body: JSON.stringify({
                __metadata: { type: listMeta.ListItemEntityTypeFullName },
                ...row
              })
            }
          );
          if (itemRes.ok) seededCount++;
        }
      }
    }

    const listUrl = `${webUrl}/Lists/${encodeURIComponent(listName)}`;
    const parts = [
      listCreated ? `Created list '${listName}'` : `Updated existing list '${listName}'`,
      createdColumns.length > 0 ? `+${createdColumns.length} column(s) (${createdColumns.join(', ')})` : null,
      skippedColumns.length > 0 ? `${skippedColumns.length} already existed` : null,
      seededCount > 0 ? `seeded ${seededCount} sample row(s)` : null,
      failedColumns.length > 0 ? `failed: ${failedColumns.join('; ')}` : null
    ].filter(Boolean);

    return {
      ok: failedColumns.length === 0,
      webUrl,
      listUrl,
      listCreated,
      createdColumns,
      skippedColumns,
      failedColumns,
      seededCount,
      note: parts.join(' • '),
      error: failedColumns.length > 0 ? `Some columns failed: ${failedColumns.join('; ')}` : undefined
    };
  }

  // Register open SharePoint tab with background.js
  chrome.runtime.sendMessage({
    type: 'POWERPILOT_SHAREPOINT_REGISTER',
    url: location.href,
    webUrl: detectWebUrl()
  }).catch(() => {});

  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    if (!msg || !msg.type) return false;

    (async () => {
      try {
        if (msg.type === 'POWERPILOT_SHAREPOINT_GET_SITE_INFO') {
          sendResponse({ ok: true, webUrl: detectWebUrl(), url: location.href, title: document.title });
          return;
        }
        if (msg.type === 'POWERPILOT_SHAREPOINT_EXECUTE_ACTION') {
          sendResponse(await createOrUpdateSharePointList(msg.action || {}));
          return;
        }
        sendResponse({ ok: false, error: `Unhandled SharePoint message: ${msg.type}` });
      } catch (err) {
        sendResponse({ ok: false, error: err?.message || 'Unexpected SharePoint automation error.' });
      }
    })();

    return true;
  });
})();
