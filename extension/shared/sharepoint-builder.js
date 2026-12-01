/**
 * SharePoint Online REST API List & Column Builder.
 * Generates exact SP.Field* payloads and a fallback DevTools Console paste script
 * for baseline M365 SharePoint Lists (zero premium connectors).
 */

const COLUMN_TYPE_MAP = Object.freeze({
  text: 'Text',
  string: 'Text',
  singleline: 'Text',
  singlelineoftext: 'Text',
  note: 'Note',
  multiline: 'Note',
  multilinetext: 'Note',
  textarea: 'Note',
  choice: 'Choice',
  dropdown: 'Choice',
  multichoice: 'MultiChoice',
  number: 'Number',
  int: 'Number',
  integer: 'Number',
  decimal: 'Number',
  currency: 'Currency',
  money: 'Currency',
  datetime: 'DateTime',
  date: 'Date',
  boolean: 'Boolean',
  yesno: 'Boolean',
  bool: 'Boolean',
  url: 'URL',
  hyperlink: 'URL',
  link: 'URL',
  user: 'Person',
  person: 'Person',
  people: 'Person'
});

/**
 * Clean a column name so SharePoint creates a clean InternalName without _x0020_ encoding.
 */
export function sanitizeInternalName(name) {
  return String(name || '')
    .trim()
    .replace(/[^A-Za-z0-9_]/g, '');
}

export function normalizeColumnType(rawType) {
  const key = String(rawType || 'Text')
    .toLowerCase()
    .replace(/[\s_-]+/g, '');
  return COLUMN_TYPE_MAP[key] || 'Text';
}

export function normalizeSharePointListSpec(raw = {}) {
  const listName = String(raw.listName || raw.name || raw.list || '').trim();
  const description = String(raw.description || '').trim();
  const rawCols = Array.isArray(raw.columns) ? raw.columns : [];

  const columns = [];
  const seen = new Set(['title']); // Title always exists on SharePoint BaseTemplate 100

  for (const col of rawCols) {
    if (!col) continue;
    const rawName = typeof col === 'string' ? col : col.name || col.title || col.internalName || '';
    const cleanName = sanitizeInternalName(rawName);
    if (!cleanName || seen.has(cleanName.toLowerCase())) continue;
    seen.add(cleanName.toLowerCase());

    const type = normalizeColumnType(typeof col === 'string' ? 'Text' : col.type);
    const displayName = typeof col === 'string' ? cleanName : String(col.displayName || col.title || cleanName).trim();
    const choices = Array.isArray(col.choices)
      ? col.choices.map((c) => String(c).trim()).filter(Boolean)
      : [];

    columns.push({
      name: cleanName,
      displayName,
      type,
      required: Boolean(col.required),
      choices: type === 'Choice' || type === 'MultiChoice' ? (choices.length > 0 ? choices : ['Option 1', 'Option 2']) : [],
      defaultValue: col.defaultValue !== undefined && col.defaultValue !== null ? String(col.defaultValue) : '',
      maxLength: Number(col.maxLength) || 255,
      indexed: Boolean(col.indexed)
    });
  }

  const seedItems = Array.isArray(raw.seedItems)
    ? raw.seedItems.filter((item) => item && typeof item === 'object' && !Array.isArray(item))
    : [];

  return {
    listName,
    description,
    columns,
    seedItems,
    addToDefaultView: raw.addToDefaultView !== false
  };
}

/**
 * Build the SharePoint Online REST API JSON payload (`odata=verbose`) for creating a column.
 */
export function buildSharePointFieldPayload(col) {
  const base = {
    Title: col.name,
    Required: Boolean(col.required),
    Indexed: Boolean(col.indexed)
  };

  switch (col.type) {
    case 'Text':
      return {
        __metadata: { type: 'SP.FieldText' },
        ...base,
        FieldTypeKind: 2,
        MaxLength: col.maxLength || 255,
        ...(col.defaultValue ? { DefaultValue: col.defaultValue } : {})
      };

    case 'Note':
      return {
        __metadata: { type: 'SP.FieldMultiLineText' },
        ...base,
        FieldTypeKind: 3,
        RichText: false,
        NumberOfLines: 6,
        Indexed: false // SharePoint does not allow indexing Note fields
      };

    case 'Date':
      return {
        __metadata: { type: 'SP.FieldDateTime' },
        ...base,
        FieldTypeKind: 4,
        DisplayFormat: 0 // DateOnly
      };

    case 'DateTime':
      return {
        __metadata: { type: 'SP.FieldDateTime' },
        ...base,
        FieldTypeKind: 4,
        DisplayFormat: 1 // DateTime
      };

    case 'Choice':
      return {
        __metadata: { type: 'SP.FieldChoice' },
        ...base,
        FieldTypeKind: 6,
        Choices: {
          __metadata: { type: 'Collection(Edm.String)' },
          results: col.choices.length > 0 ? col.choices : ['Option 1', 'Option 2']
        },
        ...(col.defaultValue ? { DefaultValue: col.defaultValue } : {})
      };

    case 'MultiChoice':
      return {
        __metadata: { type: 'SP.FieldMultiChoice' },
        ...base,
        FieldTypeKind: 15,
        Indexed: false,
        Choices: {
          __metadata: { type: 'Collection(Edm.String)' },
          results: col.choices.length > 0 ? col.choices : ['Option 1', 'Option 2']
        }
      };

    case 'Boolean':
      return {
        __metadata: { type: 'SP.Field' },
        ...base,
        FieldTypeKind: 8,
        DefaultValue: col.defaultValue === 'true' || col.defaultValue === '1' ? '1' : '0'
      };

    case 'Number':
      return {
        __metadata: { type: 'SP.FieldNumber' },
        ...base,
        FieldTypeKind: 9,
        ...(col.defaultValue ? { DefaultValue: col.defaultValue } : {})
      };

    case 'Currency':
      return {
        __metadata: { type: 'SP.FieldCurrency' },
        ...base,
        FieldTypeKind: 10
      };

    case 'URL':
      return {
        __metadata: { type: 'SP.FieldUrl' },
        ...base,
        FieldTypeKind: 11,
        Indexed: false
      };

    case 'Person':
      return {
        __metadata: { type: 'SP.FieldUser' },
        ...base,
        FieldTypeKind: 20,
        SelectionMode: 0 // PeopleOnly
      };

    default:
      return {
        __metadata: { type: 'SP.FieldText' },
        ...base,
        FieldTypeKind: 2,
        MaxLength: 255
      };
  }
}

/**
 * Generate a clean, self-contained browser DevTools Console script that can be pasted
 * directly into F12 -> Console on any SharePoint Online site page.
 */
export function generateSharePointConsoleScript(rawSpec) {
  const spec = normalizeSharePointListSpec(rawSpec);
  const payloads = spec.columns.map((col) => ({
    name: col.name,
    payload: buildSharePointFieldPayload(col)
  }));

  return `(async () => {
  const spec = ${JSON.stringify({ listName: spec.listName, description: spec.description, columns: payloads, seedItems: spec.seedItems, addToDefaultView: spec.addToDefaultView }, null, 2)};
  const m = location.pathname.match(/^\\/(sites|teams)\\/[^/]+/i);
  const webUrl = location.origin + (m ? m[0] : '');
  const safeTitle = spec.listName.replace(/'/g, "''");

  const digestRes = await fetch(webUrl + '/_api/contextinfo', {
    method: 'POST',
    headers: { Accept: 'application/json;odata=verbose' }
  });
  if (!digestRes.ok) throw new Error('Could not get SharePoint RequestDigest. Open your SharePoint site first.');
  const digest = (await digestRes.json()).d.GetContextWebInformation.FormDigestValue;

  const headers = {
    Accept: 'application/json;odata=verbose',
    'Content-Type': 'application/json;odata=verbose',
    'X-RequestDigest': digest
  };

  let listMeta;
  const checkRes = await fetch(webUrl + "/_api/web/lists/getbytitle('" + encodeURIComponent(safeTitle) + "')?$select=Id,Title,ListItemEntityTypeFullName", {
    headers: { Accept: 'application/json;odata=verbose' }
  });

  if (checkRes.ok) {
    listMeta = (await checkRes.json()).d;
    console.log('Reusing existing list:', listMeta.Title);
  } else {
    const createRes = await fetch(webUrl + '/_api/web/lists', {
      method: 'POST',
      headers,
      body: JSON.stringify({
        __metadata: { type: 'SP.List' },
        BaseTemplate: 100,
        Title: spec.listName,
        Description: spec.description || ''
      })
    });
    if (!createRes.ok) throw new Error('Failed to create list: ' + (await createRes.text()));
    listMeta = (await createRes.json()).d;
    console.log('Created SharePoint list:', listMeta.Title);
  }

  const fieldsRes = await fetch(webUrl + "/_api/web/lists/getbytitle('" + encodeURIComponent(safeTitle) + "')/fields?$select=InternalName,Title", {
    headers: { Accept: 'application/json;odata=verbose' }
  });
  const existingFields = new Set(
    ((await fieldsRes.json()).d?.results || []).flatMap((f) => [f.InternalName?.toLowerCase(), f.Title?.toLowerCase()])
  );

  for (const col of spec.columns) {
    if (existingFields.has(col.name.toLowerCase())) {
      console.log('Column already exists (skipped):', col.name);
      continue;
    }
    const fRes = await fetch(webUrl + "/_api/web/lists/getbytitle('" + encodeURIComponent(safeTitle) + "')/fields", {
      method: 'POST',
      headers,
      body: JSON.stringify(col.payload)
    });
    if (!fRes.ok) {
      console.error('Failed column:', col.name, await fRes.text());
      continue;
    }
    const created = (await fRes.json()).d;
    console.log('Added column:', created.InternalName);
    if (spec.addToDefaultView) {
      await fetch(webUrl + "/_api/web/lists/getbytitle('" + encodeURIComponent(safeTitle) + "')/DefaultView/ViewFields/AddViewField('" + encodeURIComponent(created.InternalName) + "')", {
        method: 'POST',
        headers
      });
    }
  }

  if (spec.seedItems.length > 0 && listMeta?.ListItemEntityTypeFullName) {
    const countRes = await fetch(webUrl + "/_api/web/lists/getbytitle('" + encodeURIComponent(safeTitle) + "')/items?$top=1&$select=Id", {
      headers: { Accept: 'application/json;odata=verbose' }
    });
    const hasRows = ((await countRes.json()).d?.results || []).length > 0;
    if (!hasRows) {
      for (const row of spec.seedItems) {
        const iRes = await fetch(webUrl + "/_api/web/lists/getbytitle('" + encodeURIComponent(safeTitle) + "')/items", {
          method: 'POST',
          headers,
          body: JSON.stringify({ __metadata: { type: listMeta.ListItemEntityTypeFullName }, ...row })
        });
        if (iRes.ok) console.log('Seeded row:', row.Title || '(item)');
      }
    }
  }

  console.log('Done! List ready:', webUrl + '/Lists/' + encodeURIComponent(spec.listName));
})();`;
}
