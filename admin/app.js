const STORAGE_KEY = 'tku_admin_config';
const TOKEN_STORAGE_KEY = 'tku_admin_token';
const SCOPES = [
  'https://www.googleapis.com/auth/spreadsheets',
  'https://www.googleapis.com/auth/drive',
].join(' ');

let accessToken = null;
let tokenClient = null;
let items = [];
let categories = [];
let categoryFolders = {};
let categoryNames = {};

const els = {
  authStatus: document.getElementById('auth-status'),
  btnSignin: document.getElementById('btn-signin'),
  btnSignout: document.getElementById('btn-signout'),
  btnPublish: document.getElementById('btn-publish'),
  btnSettings: document.getElementById('btn-settings'),
  btnCloseSettings: document.getElementById('btn-close-settings'),
  settingsPanel: document.getElementById('settings-panel'),
  settingsForm: document.getElementById('settings-form'),
  cfgClientId: document.getElementById('cfg-client-id'),
  cfgSpreadsheetId: document.getElementById('cfg-spreadsheet-id'),
  cfgDriveFolderId: document.getElementById('cfg-drive-folder-id'),
  cfgGithubRepo: document.getElementById('cfg-github-repo'),
  cfgGithubPat: document.getElementById('cfg-github-pat'),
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
  els.cfgGithubRepo.value = cfg.githubRepo || '';
  els.cfgGithubPat.value = cfg.githubPat || '';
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
  els.btnPublish.classList.toggle('hidden', !signedIn);
  els.workspace.classList.toggle('hidden', !signedIn);
  els.welcomePanel.classList.toggle('hidden', signedIn);
  els.authStatus.textContent = signedIn ? 'Angemeldet' : 'Nicht angemeldet';
  els.authStatus.className = signedIn ? 'badge badge-success' : 'badge';
}

function saveToken(token, expiresInSeconds) {
  const expiresAt = Date.now() + (Number(expiresInSeconds) || 3600) * 1000;
  localStorage.setItem(TOKEN_STORAGE_KEY, JSON.stringify({ accessToken: token, expiresAt }));
}

function loadCachedToken() {
  try {
    const raw = localStorage.getItem(TOKEN_STORAGE_KEY);
    if (!raw) return null;
    const { accessToken: token, expiresAt } = JSON.parse(raw);
    if (!token || !expiresAt || Date.now() >= expiresAt - 60_000) {
      localStorage.removeItem(TOKEN_STORAGE_KEY);
      return null;
    }
    return token;
  } catch {
    return null;
  }
}

function clearCachedToken() {
  localStorage.removeItem(TOKEN_STORAGE_KEY);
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
      saveToken(resp.access_token, resp.expires_in);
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
  if (res.status === 401) {
    clearCachedToken();
    accessToken = null;
    setSignedInUI(false);
    throw new Error('Sitzung abgelaufen. Bitte erneut anmelden.');
  }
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
    const itemsRange = encodeURIComponent('Items!A:G');
    const categoriesRange = encodeURIComponent('Categories!A:Z');
    const [itemsData, categoriesData] = await Promise.all([
      apiFetch(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${itemsRange}`),
      apiFetch(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${categoriesRange}`),
    ]);

    const parsed = parseCategories(categoriesData.values || []);
    categories = parsed.list;
    categoryFolders = parsed.folders;
    categoryNames = parsed.names;

    const rows = itemsData.values || [];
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

function parseCategories(rows) {
  if (rows.length < 2) return { list: [], folders: {}, names: {} };
  const headers = rows[0].map((h) => (h || '').trim().toLowerCase());
  const idIdx = headers.findIndex((h) => h === 'id' || h === 'category id');
  const nameIdx = headers.findIndex((h) => h === 'name');
  const folderIdx = headers.findIndex((h) => h === 'image folder');

  if (idIdx === -1 || folderIdx === -1) {
    throw new Error('Spalten "ID" oder "Image Folder" im Tabellenblatt "Categories" nicht gefunden.');
  }

  const list = [];
  const folders = {};
  const names = {};
  for (const row of rows.slice(1)) {
    const id = (row[idIdx] || '').trim();
    const folder = (row[folderIdx] || '').trim();
    const name = nameIdx !== -1 ? (row[nameIdx] || '').trim() : folder;
    if (id && folder) {
      list.push({ id, name: name || folder, folder });
      folders[id] = folder;
      names[id] = name || folder;
    }
  }
  return { list, folders, names };
}

function renderItems() {
  const query = els.searchInput.value.trim().toLowerCase();
  const onlyMissing = els.filterMissing.checked;

  const filtered = items.filter((item) => {
    if (onlyMissing && item.src !== '') return false;
    if (!query) return true;
    const catName = (categoryNames[item.categoryId] || '').toLowerCase();
    return (
      item.name.toLowerCase().includes(query) ||
      item.categoryId.toLowerCase().includes(query) ||
      catName.includes(query)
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
      <td class="cat-cell"></td>
      <td>${escapeHtml(item.name)}</td>
      <td class="src-cell"></td>
      <td>
        <div class="upload-cell">
          <input type="file" accept="image/*">
          <button type="button" class="btn btn-primary">Hochladen</button>
        </div>
      </td>
    `;

    const select = document.createElement('select');
    select.className = 'category-select';
    if (!categoryFolders[item.categoryId]) {
      const opt = document.createElement('option');
      opt.value = item.categoryId;
      opt.textContent = item.categoryId ? `${item.categoryId} (?)` : '—';
      select.appendChild(opt);
    }
    for (const cat of categories) {
      const opt = document.createElement('option');
      opt.value = cat.id;
      opt.textContent = cat.name;
      if (cat.id === item.categoryId) opt.selected = true;
      select.appendChild(opt);
    }
    select.addEventListener('change', () => handleCategoryChange(item, select));
    tr.querySelector('.cat-cell').appendChild(select);

    renderSrcCell(tr.querySelector('.src-cell'), item);

    const fileInput = tr.querySelector('input[type="file"]');
    const uploadBtn = tr.querySelector('.upload-cell button');
    uploadBtn.addEventListener('click', () => handleUpload(item, fileInput, uploadBtn));
    els.itemsBody.appendChild(tr);
  }
}

function parseSrcList(src) {
  if (!src) return [];
  return src.split(',').map((s) => s.trim()).filter(Boolean);
}

const thumbPreview = document.createElement('img');
thumbPreview.className = 'thumb-preview hidden';
thumbPreview.alt = '';
document.body.appendChild(thumbPreview);

function positionThumbPreview(rect) {
  const gap = 10;
  const max = 256;
  let left = rect.right + gap;
  if (left + max > window.innerWidth - 8) {
    left = Math.max(8, rect.left - max - gap);
  }
  const top = Math.min(Math.max(8, rect.top), window.innerHeight - max - 8);
  thumbPreview.style.left = `${left}px`;
  thumbPreview.style.top = `${top}px`;
}

function createThumb(folderName, filename) {
  if (!folderName) return null;
  const img = document.createElement('img');
  img.className = 'src-thumb';
  img.src = `../img_256/${encodeURIComponent(folderName)}/${encodeURIComponent(filename)}`;
  img.alt = filename;
  img.loading = 'lazy';
  img.addEventListener('error', () => {
    img.style.display = 'none';
  });
  img.addEventListener('mouseenter', () => {
    thumbPreview.src = img.src;
    positionThumbPreview(img.getBoundingClientRect());
    thumbPreview.classList.remove('hidden');
  });
  img.addEventListener('mouseleave', () => {
    thumbPreview.classList.add('hidden');
  });
  return img;
}

function renderSrcCell(td, item) {
  const files = parseSrcList(item.src);
  const folderName = categoryFolders[item.categoryId];
  td.innerHTML = '';

  if (files.length === 0) {
    td.innerHTML = '<span class="src-list">—</span>';
    return;
  }

  const ul = document.createElement('ul');
  ul.className = 'src-order-list';

  files.forEach((filename, idx) => {
    const li = document.createElement('li');
    li.className = 'src-order-item';

    const thumb = createThumb(folderName, filename);
    if (thumb) li.appendChild(thumb);

    const span = document.createElement('span');
    span.className = 'src-list';
    span.textContent = filename;
    li.appendChild(span);

    if (files.length > 1) {
      const upBtn = document.createElement('button');
      upBtn.type = 'button';
      upBtn.className = 'btn btn-mini';
      upBtn.textContent = '↑';
      upBtn.title = 'Nach oben';
      upBtn.disabled = idx === 0;
      upBtn.addEventListener('click', () => handleReorder(item, idx, -1, td));

      const downBtn = document.createElement('button');
      downBtn.type = 'button';
      downBtn.className = 'btn btn-mini';
      downBtn.textContent = '↓';
      downBtn.title = 'Nach unten';
      downBtn.disabled = idx === files.length - 1;
      downBtn.addEventListener('click', () => handleReorder(item, idx, 1, td));

      li.append(upBtn, downBtn);
    }

    const delBtn = document.createElement('button');
    delBtn.type = 'button';
    delBtn.className = 'btn btn-mini btn-danger-mini';
    delBtn.textContent = '✕';
    delBtn.title = 'Bild löschen';
    delBtn.addEventListener('click', () => handleDeleteImage(item, idx, td));
    li.appendChild(delBtn);

    ul.appendChild(li);
  });

  td.appendChild(ul);
}

async function handleReorder(item, index, direction, td) {
  const files = parseSrcList(item.src);
  const targetIndex = index + direction;
  if (targetIndex < 0 || targetIndex >= files.length) return;

  [files[index], files[targetIndex]] = [files[targetIndex], files[index]];
  const updatedSrc = files.join(', ');

  td.querySelectorAll('button').forEach((b) => { b.disabled = true; });
  hideBanner();

  try {
    await updateSheetSrc(item.rowNumber, updatedSrc);
    item.src = updatedSrc;
    renderSrcCell(td, item);
    showBanner(`Reihenfolge für "${item.name}" gespeichert.`);
  } catch (err) {
    renderSrcCell(td, item);
    showBanner(`Fehler beim Speichern der Reihenfolge: ${err.message}`, 'error');
  }
}

async function trashFileInDrive(filename, folderName, rootFolderId) {
  const folderId = await getOrCreateCategoryFolder(folderName, rootFolderId);
  const q = [
    `name = '${filename.replaceAll("'", "\\'")}'`,
    `'${folderId}' in parents`,
    'trashed = false',
  ].join(' and ');

  const searchRes = await apiFetch(
    `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(q)}&fields=files(id,name)`
  );

  for (const file of searchRes.files || []) {
    try {
      await apiFetch(`https://www.googleapis.com/drive/v3/files/${file.id}`, {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ trashed: true }),
      });
    } catch (err) {
      if (!err.message.startsWith('HTTP 403:')) {
        throw err;
      }
      // Non-owners cannot trash shared files; remove from the category folder instead.
      await apiFetch(
        `https://www.googleapis.com/drive/v3/files/${file.id}?removeParents=${encodeURIComponent(folderId)}`,
        { method: 'PATCH' }
      );
    }
  }
}

async function handleDeleteImage(item, index, td) {
  const files = parseSrcList(item.src);
  const filename = files[index];
  if (!filename) return;

  if (!confirm(`"${filename}" wirklich aus der Tabelle entfernen und in Google Drive in den Papierkorb verschieben?`)) {
    return;
  }

  const { driveFolderId } = getConfig();
  const folderName = categoryFolders[item.categoryId];
  if (!driveFolderId || !folderName) {
    showBanner('Drive-Ordner oder Kategorie-Zuordnung fehlt.', 'error');
    return;
  }

  td.querySelectorAll('button').forEach((b) => { b.disabled = true; });
  hideBanner();

  try {
    await trashFileInDrive(filename, folderName, driveFolderId);
    files.splice(index, 1);
    const updatedSrc = files.join(', ');
    await updateSheetSrc(item.rowNumber, updatedSrc);
    item.src = updatedSrc;
    renderSrcCell(td, item);
    showBanner(`"${filename}" gelöscht.`);
  } catch (err) {
    renderSrcCell(td, item);
    showBanner(`Löschen fehlgeschlagen: ${err.message}`, 'error');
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

function slugifyName(name) {
  return name
    .toLowerCase()
    .replaceAll('ä', 'ae')
    .replaceAll('ö', 'oe')
    .replaceAll('ü', 'ue')
    .replaceAll('ß', 'ss')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

function getFileExtension(file) {
  const parts = file.name.split('.');
  if (parts.length > 1) {
    return parts.pop().toLowerCase();
  }
  if (file.type === 'image/png') return 'png';
  if (file.type === 'image/webp') return 'webp';
  return 'jpg';
}

function buildTargetFilename(item, file) {
  const base = slugifyName(item.name) || 'image';
  const ext = getFileExtension(file);
  const existing = item.src
    ? item.src.split(',').map((s) => s.trim().toLowerCase()).filter(Boolean)
    : [];

  if (existing.length === 0) {
    return `${base}.${ext}`;
  }

  let index = existing.length + 1;
  while (existing.includes(`${base}${index}.${ext}`)) {
    index += 1;
  }
  return `${base}${index}.${ext}`;
}

async function uploadFileToDrive(file, folderId, targetFilename) {
  const metadata = {
    name: targetFilename,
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

async function updateSheetCell(cell, value) {
  const { spreadsheetId } = getConfig();
  const range = encodeURIComponent(`Items!${cell}`);
  return apiFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${range}?valueInputOption=USER_ENTERED`,
    {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ values: [[value]] }),
    }
  );
}

async function updateSheetSrc(rowNumber, newSrc) {
  return updateSheetCell(`G${rowNumber}`, newSrc);
}

async function findFileInFolder(filename, folderId) {
  const q = [
    `name = '${filename.replaceAll("'", "\\'")}'`,
    `'${folderId}' in parents`,
    'trashed = false',
  ].join(' and ');
  const res = await apiFetch(
    `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(q)}&fields=files(id,name)`
  );
  return res.files?.[0] || null;
}

async function getUniqueTargetFilename(filename, targetFolderId) {
  if (!(await findFileInFolder(filename, targetFolderId))) {
    return filename;
  }
  const dotIdx = filename.lastIndexOf('.');
  const stem = dotIdx > 0 ? filename.slice(0, dotIdx) : filename;
  const ext = dotIdx > 0 ? filename.slice(dotIdx) : '';
  let counter = 2;
  while (await findFileInFolder(`${stem}_${counter}${ext}`, targetFolderId)) {
    counter += 1;
  }
  return `${stem}_${counter}${ext}`;
}

async function handleCategoryChange(item, select) {
  const newCatId = select.value;
  const oldCatId = item.categoryId;
  if (newCatId === oldCatId) return;

  const oldName = categoryNames[oldCatId] || oldCatId || '—';
  const newName = categoryNames[newCatId] || newCatId;

  if (!confirm(`"${item.name}" wirklich von "${oldName}" nach "${newName}" verschieben?`)) {
    select.value = oldCatId;
    return;
  }

  const { driveFolderId } = getConfig();
  const oldFolderName = categoryFolders[oldCatId];
  const newFolderName = categoryFolders[newCatId];

  if (!driveFolderId || !newFolderName) {
    showBanner('Drive-Ordner oder Ziel-Kategorie fehlt.', 'error');
    select.value = oldCatId;
    return;
  }

  select.disabled = true;
  hideBanner();

  try {
    const files = parseSrcList(item.src);
    const updatedFiles = [...files];
    let renamed = false;

    if (files.length > 0 && oldFolderName) {
      const [oldFolderId, newFolderId] = await Promise.all([
        getOrCreateCategoryFolder(oldFolderName, driveFolderId),
        getOrCreateCategoryFolder(newFolderName, driveFolderId),
      ]);

      for (let i = 0; i < files.length; i++) {
        const filename = files[i];
        const driveFile = await findFileInFolder(filename, oldFolderId);
        if (!driveFile) continue;

        const targetName = await getUniqueTargetFilename(filename, newFolderId);
        const body = targetName !== filename ? JSON.stringify({ name: targetName }) : undefined;

        await apiFetch(
          `https://www.googleapis.com/drive/v3/files/${driveFile.id}?addParents=${encodeURIComponent(newFolderId)}&removeParents=${encodeURIComponent(oldFolderId)}`,
          {
            method: 'PATCH',
            headers: body ? { 'Content-Type': 'application/json' } : {},
            body,
          }
        );

        if (targetName !== filename) {
          updatedFiles[i] = targetName;
          renamed = true;
        }
      }
    }

    await updateSheetCell(`A${item.rowNumber}`, newCatId);
    item.categoryId = newCatId;

    if (renamed) {
      const updatedSrc = updatedFiles.join(', ');
      await updateSheetSrc(item.rowNumber, updatedSrc);
      item.src = updatedSrc;
    }

    renderItems();
    showBanner(`"${item.name}" nach "${newName}" verschoben.`);
  } catch (err) {
    select.value = oldCatId;
    select.disabled = false;
    showBanner(`Verschieben fehlgeschlagen: ${err.message}`, 'error');
  }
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

  const folderName = categoryFolders[item.categoryId];
  if (!folderName) {
    showBanner(`Kein "Image Folder" für Category ID "${item.categoryId}" im Tabellenblatt "Categories" gefunden.`, 'error');
    return;
  }

  uploadBtn.disabled = true;
  uploadBtn.textContent = 'Lädt...';
  hideBanner();

  try {
    const folderId = await getOrCreateCategoryFolder(folderName, driveFolderId);
    const targetFilename = buildTargetFilename(item, file);
    const uploaded = await uploadFileToDrive(file, folderId, targetFilename);

    const updatedSrc = item.src ? `${item.src}, ${uploaded.name}` : uploaded.name;
    await updateSheetSrc(item.rowNumber, updatedSrc);

    item.src = updatedSrc;
    renderItems();
    showBanner(`"${uploaded.name}" in Ordner "${folderName}" hochgeladen und in Zeile ${item.rowNumber} eingetragen.`);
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
    githubRepo: els.cfgGithubRepo.value.trim(),
    githubPat: els.cfgGithubPat.value.trim(),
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
  tokenClient.requestAccessToken({ prompt: '' });
});

els.btnSignout.addEventListener('click', () => {
  if (accessToken && window.google?.accounts?.oauth2) {
    google.accounts.oauth2.revoke(accessToken);
  }
  clearCachedToken();
  accessToken = null;
  items = [];
  setSignedInUI(false);
  hideBanner();
});

els.searchInput.addEventListener('input', renderItems);
els.filterMissing.addEventListener('change', renderItems);
els.btnRefresh.addEventListener('click', loadItems);

els.btnPublish.addEventListener('click', async () => {
  const { githubRepo, githubPat } = getConfig();
  if (!githubRepo || !githubPat) {
    loadConfigIntoForm();
    els.settingsPanel.classList.remove('hidden');
    showBanner('Bitte zuerst GitHub Repo und Personal Access Token in den Einstellungen eintragen.', 'error');
    return;
  }

  els.btnPublish.disabled = true;
  els.btnPublish.textContent = 'Startet...';
  hideBanner();

  try {
    const res = await fetch(
      `https://api.github.com/repos/${githubRepo}/actions/workflows/publish-tku.yml/dispatches`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${githubPat}`,
          Accept: 'application/vnd.github+json',
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ ref: 'main' }),
      }
    );

    if (!res.ok) {
      const errText = await res.text();
      throw new Error(`HTTP ${res.status}: ${errText}`);
    }

    els.statusBanner.innerHTML = `Build gestartet! Status prüfen: <a href="https://github.com/${escapeHtml(githubRepo)}/actions" target="_blank" rel="noopener">GitHub Actions</a>`;
    els.statusBanner.className = 'banner banner-success';
    els.statusBanner.classList.remove('hidden');
  } catch (err) {
    showBanner(`Veröffentlichen fehlgeschlagen: ${err.message}`, 'error');
  } finally {
    els.btnPublish.disabled = false;
    els.btnPublish.textContent = 'Veröffentlichen';
  }
});

// Restore cached session on page load
const cachedToken = loadCachedToken();
if (cachedToken) {
  accessToken = cachedToken;
  setSignedInUI(true);
  loadItems();
}
