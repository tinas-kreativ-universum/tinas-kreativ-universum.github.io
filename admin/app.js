const STORAGE_KEY = 'tku_admin_config';
const SCOPES = [
  'https://www.googleapis.com/auth/spreadsheets',
  'https://www.googleapis.com/auth/drive',
].join(' ');

let accessToken = null;
let tokenClient = null;
let items = [];

const els = {
  authStatus: document.getElementById('auth-status'),
  btnSignin: document.getElementById('btn-signin'),
  btnSignout: document.getElementById('btn-signout'),
  btnSettings: document.getElementById('btn-settings'),
  btnCloseSettings: document.getElementById('btn-close-settings'),
  settingsPanel: document.getElementById('settings-panel'),
  settingsForm: document.getElementById('settings-form'),
  cfgClientId: document.getElementById('cfg-client-id'),
  cfgSpreadsheetId: document.getElementById('cfg-spreadsheet-id'),
  cfgDriveFolderId: document.getElementById('cfg-drive-folder-id'),
  workspace: document.getElementById('workspace'),
  welcomePanel: document.getElementById('welcome-panel'),
  searchInput: document.getElementById('search-input'),
  filterMissing: document.getElementById('filter-missing'),
  btnRefresh: document.getElementById('btn-refresh'),
  statusBanner: document.getElementById('status-banner'),
  itemsBody: document.getElementById('items-body'),
};

function getConfig() {
  try {
    return JSON.parse(localStorage.getItem(STORAGE_KEY) || '{}');
  } catch {
    return {};
  }
}

function saveConfig(cfg) {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(cfg));
}

function loadConfigIntoForm() {
  const cfg = getConfig();
  els.cfgClientId.value = cfg.clientId || '';
  els.cfgSpreadsheetId.value = cfg.spreadsheetId || '';
  els.cfgDriveFolderId.value = cfg.driveFolderId || '';
}

function showBanner(message, type = 'success') {
  els.statusBanner.textContent = message;
  els.statusBanner.className = `banner banner-${type}`;
  els.statusBanner.classList.remove('hidden');
}

function hideBanner() {
  els.statusBanner.classList.add('hidden');
}

function setSignedInUI(signedIn) {
  els.btnSignin.classList.toggle('hidden', signedIn);
  els.btnSignout.classList.toggle('hidden', !signedIn);
  els.workspace.classList.toggle('hidden', !signedIn);
  els.welcomePanel.classList.toggle('hidden', signedIn);
  els.authStatus.textContent = signedIn ? 'Angemeldet' : 'Nicht angemeldet';
  els.authStatus.className = signedIn ? 'badge badge-success' : 'badge';
}

function initTokenClient() {
  const { clientId } = getConfig();
  if (!clientId || !window.google?.accounts?.oauth2) return null;

  tokenClient = google.accounts.oauth2.initTokenClient({
    client_id: clientId,
    scope: SCOPES,
    callback: (resp) => {
      if (resp.error) {
        showBanner(`Anmeldung fehlgeschlagen: ${resp.error}`, 'error');
        return;
      }
      accessToken = resp.access_token;
      setSignedInUI(true);
      loadItems();
    },
  });
  return tokenClient;
}

async function apiFetch(url, options = {}) {
  const res = await fetch(url, {
    ...options,
    headers: {
      Authorization: `Bearer ${accessToken}`,
      ...(options.headers || {}),
    },
  });
  if (!res.ok) {
    const errText = await res.text();
    throw new Error(`HTTP ${res.status}: ${errText}`);
  }
  return res.json();
}

async function loadItems() {
  const { spreadsheetId } = getConfig();
  if (!spreadsheetId) {
    showBanner('Bitte zuerst die Spreadsheet ID in den Einstellungen hinterlegen.', 'error');
    return;
  }

  hideBanner();
  els.itemsBody.innerHTML = '<tr><td colspan="5">Lade Artikel...</td></tr>';

  try {
    const range = encodeURIComponent('Items!A:G');
    const data = await apiFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${range}`
    );
    const rows = data.values || [];
    items = rows.slice(1).map((row, idx) => ({
      rowNumber: idx + 2,
      categoryId: (row[0] || '').trim(),
      name: (row[1] || '').trim(),
      src: (row[6] || '').trim(),
    })).filter((item) => item.name !== '');

    renderItems();
  } catch (err) {
    showBanner(`Fehler beim Laden der Tabelle: ${err.message}`, 'error');
    els.itemsBody.innerHTML = '';
  }
}

function renderItems() {
  const query = els.searchInput.value.trim().toLowerCase();
  const onlyMissing = els.filterMissing.checked;

  const filtered = items.filter((item) => {
    if (onlyMissing && item.src !== '') return false;
    if (!query) return true;
    return (
      item.name.toLowerCase().includes(query) ||
      item.categoryId.toLowerCase().includes(query)
    );
  });

  if (filtered.length === 0) {
    els.itemsBody.innerHTML = '<tr><td colspan="5">Keine passenden Artikel gefunden.</td></tr>';
    return;
  }

  els.itemsBody.innerHTML = '';
  for (const item of filtered) {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${item.rowNumber}</td>
      <td>${escapeHtml(item.categoryId || '—')}</td>
      <td>${escapeHtml(item.name)}</td>
      <td class="src-list">${escapeHtml(item.src || '—')}</td>
      <td>
        <div class="upload-cell">
          <input type="file" accept="image/*">
          <button type="button" class="btn btn-primary">Hochladen</button>
        </div>
      </td>
    `;

    const fileInput = tr.querySelector('input[type="file"]');
    const uploadBtn = tr.querySelector('button');
    uploadBtn.addEventListener('click', () => handleUpload(item, fileInput, uploadBtn));
    els.itemsBody.appendChild(tr);
  }
}

function escapeHtml(str) {
  return str
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');
}

async function getOrCreateCategoryFolder(categoryId, rootFolderId) {
  const q = [
    `name = '${categoryId.replaceAll("'", "\\'")}'`,
    `'${rootFolderId}' in parents`,
    "mimeType = 'application/vnd.google-apps.folder'",
    'trashed = false',
  ].join(' and ');

  const searchUrl = `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(q)}&fields=files(id,name)`;
  const searchRes = await apiFetch(searchUrl);
  if (searchRes.files && searchRes.files.length > 0) {
    return searchRes.files[0].id;
  }

  const created = await apiFetch('https://www.googleapis.com/drive/v3/files', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      name: categoryId,
      mimeType: 'application/vnd.google-apps.folder',
      parents: [rootFolderId],
    }),
  });
  return created.id;
}

async function uploadFileToDrive(file, folderId) {
  const metadata = {
    name: file.name,
    parents: [folderId],
  };

  const form = new FormData();
  form.append('metadata', new Blob([JSON.stringify(metadata)], { type: 'application/json' }));
  form.append('file', file);

  return apiFetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name', {
    method: 'POST',
    body: form,
  });
}

async function updateSheetSrc(rowNumber, newSrc) {
  const { spreadsheetId } = getConfig();
  const range = encodeURIComponent(`Items!G${rowNumber}`);
  return apiFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${range}?valueInputOption=USER_ENTERED`,
    {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ values: [[newSrc]] }),
    }
  );
}

async function handleUpload(item, fileInput, uploadBtn) {
  const file = fileInput.files?.[0];
  if (!file) {
    showBanner('Bitte zuerst eine Bilddatei auswählen.', 'error');
    return;
  }

  const { driveFolderId } = getConfig();
  if (!driveFolderId) {
    showBanner('Bitte zuerst die Google Drive Hauptordner ID in den Einstellungen hinterlegen.', 'error');
    return;
  }

  if (!item.categoryId) {
    showBanner(`Artikel "${item.name}" hat keine Category ID.`, 'error');
    return;
  }

  uploadBtn.disabled = true;
  uploadBtn.textContent = 'Lädt...';
  hideBanner();

  try {
    const folderId = await getOrCreateCategoryFolder(item.categoryId, driveFolderId);
    const uploaded = await uploadFileToDrive(file, folderId);

    const updatedSrc = item.src ? `${item.src}, ${uploaded.name}` : uploaded.name;
    await updateSheetSrc(item.rowNumber, updatedSrc);

    item.src = updatedSrc;
    renderItems();
    showBanner(`"${uploaded.name}" in Ordner "${item.categoryId}" hochgeladen und in Zeile ${item.rowNumber} eingetragen.`);
  } catch (err) {
    showBanner(`Upload fehlgeschlagen: ${err.message}`, 'error');
    uploadBtn.disabled = false;
    uploadBtn.textContent = 'Hochladen';
  }
}

// Event listeners
els.btnSettings.addEventListener('click', () => {
  loadConfigIntoForm();
  els.settingsPanel.classList.toggle('hidden');
});

els.btnCloseSettings.addEventListener('click', () => {
  els.settingsPanel.classList.add('hidden');
});

els.settingsForm.addEventListener('submit', (e) => {
  e.preventDefault();
  saveConfig({
    clientId: els.cfgClientId.value.trim(),
    spreadsheetId: els.cfgSpreadsheetId.value.trim(),
    driveFolderId: els.cfgDriveFolderId.value.trim(),
  });
  els.settingsPanel.classList.add('hidden');
  showBanner('Einstellungen gespeichert.');
  initTokenClient();
});

els.btnSignin.addEventListener('click', () => {
  const { clientId } = getConfig();
  if (!clientId) {
    loadConfigIntoForm();
    els.settingsPanel.classList.remove('hidden');
    showBanner('Bitte zuerst die OAuth Client ID eintragen.', 'error');
    return;
  }
  if (!tokenClient && !initTokenClient()) {
    showBanner('Google Identity Services noch nicht geladen. Bitte kurz warten.', 'error');
    return;
  }
  tokenClient.requestAccessToken({ prompt: 'consent' });
});

els.btnSignout.addEventListener('click', () => {
  if (accessToken && window.google?.accounts?.oauth2) {
    google.accounts.oauth2.revoke(accessToken);
  }
  accessToken = null;
  items = [];
  setSignedInUI(false);
  hideBanner();
});

els.searchInput.addEventListener('input', renderItems);
els.filterMissing.addEventListener('change', renderItems);
els.btnRefresh.addEventListener('click', loadItems);
