/**
 * SEE-Board 2027 — Backend Google Apps Script (Sheets + Google Drive + Auth)
 *
 * CARA SETUP (3 Menit):
 * 1. Buat Google Spreadsheet baru (misal: "SEE-Board 2027 Database").
 * 2. Klik menu: Extensions -> Apps Script.
 * 3. Hapus isi default, tempel seluruh kode ini, lalu Save (Ctrl+S).
 * 4. Di editor Apps Script, pilih fungsi `setupAwal` di toolbar atas lalu klik "Run"
 *    (izinkan akses Google Sheets & Google Drive saat diminta).
 *    Atau atur langsung di Project Settings -> Script Properties:
 *      - ERIC_PASSWORD_HASH : (otomatis dibuat oleh setupAwal, ganti password sebelum Run)
 *      - TEAM_PIN_HASH      : (otomatis dibuat oleh setupAwal)
 *      - DRIVE_FOLDER_ID    : (otomatis dibuat oleh setupAwal)
 * 5. Klik "Deploy" -> "New deployment" -> Type: "Web app":
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 6. Salin Web App URL (https://script.google.com/macros/s/.../exec) dan tempel di SEE-Board.
 */

const APPROVER_NAME = 'Eric Sanjaya';
const SHEET_CONFIG = 'Config';
const SHEET_CONTENTS = 'Contents';
const DRIVE_ROOT_NAME = 'SEE-Board 2027 - Desain Final';
const LOCKED_STATUSES = ['ready', 'published']; // butuh approval

const CONTENT_HEADERS = [
  'id', 'phase', 'h', 'format', 'title', 'notes', 'status', 'pic', 'priority',
  'headline', 'bg', 'slidesJson', 'caption', 'assetLink', 'subtasksJson',
  'commentsJson', 'designsJson', 'approvalStatus', 'approvalBy', 'approvalAt', 'approvalNote'
];

/**
 * Jalankan fungsi ini 1 kali dari editor Apps Script untuk membuat sheet,
 * folder Drive, dan password awal. GANTI password di bawah sebelum menjalankan!
 */
function setupAwal() {
  const ERIC_PASSWORD_AWAL = 'GANTI_PASSWORD_ERIC_DI_SINI'; // <-- WAJIB GANTI sebelum klik Run!
  const TEAM_PIN_AWAL = 'GANTI_PIN_TIM_DI_SINI';           // <-- WAJIB GANTI sebelum klik Run!

  if (ERIC_PASSWORD_AWAL === 'GANTI_PASSWORD_ERIC_DI_SINI' || TEAM_PIN_AWAL === 'GANTI_PIN_TIM_DI_SINI') {
    throw new Error('Harap ganti ERIC_PASSWORD_AWAL dan TEAM_PIN_AWAL di fungsi setupAwal() terlebih dahulu sebelum menjalankan setup!');
  }

  const props = PropertiesService.getScriptProperties();
  props.setProperty('ERIC_PASSWORD_HASH', sha256_(ERIC_PASSWORD_AWAL));
  props.setProperty('TEAM_PIN_HASH', sha256_(TEAM_PIN_AWAL));

  if (!props.getProperty('DRIVE_FOLDER_ID')) {
    const folder = getOrCreateRootFolder_();
    props.setProperty('DRIVE_FOLDER_ID', folder.getId());
  }

  ensureSheets_();
  Logger.log('Setup berhasil! Jangan lupa ubah/hapus password plaintext di script setelah Run jika perlu, atau kelola lewat Script Properties.');
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'board';
    if (action === 'ping') {
      return jsonOut_({ ok: true, message: 'SEE-Board GAS backend aktif', approver: APPROVER_NAME });
    }
    if (action === 'board') {
      return jsonOut_({ ok: true, data: readBoardData_() });
    }
    return jsonOut_({ ok: false, error: 'Action tidak dikenal' });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const req = JSON.parse(raw);
    const action = req.action || '';

    if (action === 'login') {
      return jsonOut_(handleLogin_(req));
    }
    if (action === 'verifySession') {
      const sess = getSession_(req.token);
      return jsonOut_({ ok: !!sess, session: sess || null });
    }
    if (action === 'logout') {
      if (req.token) CacheService.getScriptCache().remove('sess_' + req.token);
      return jsonOut_({ ok: true });
    }

    // Semua aksi tulis membutuhkan minimal session Tim atau Approver
    const session = getSession_(req.token);
    if (!session) {
      return jsonOut_({ ok: false, code: 401, error: 'Silakan login terlebih dahulu.' });
    }

    // Aksi yang menimpa seluruh data: khusus approver
    if ((action === 'bootstrapSeed' || action === 'bulkUpdateItems') && !isApproverSession_(session)) {
      return jsonOut_({ ok: false, code: 403, error: 'Akses ditolak: hanya Eric Sanjaya yang dapat menimpa seluruh data.' });
    }

    if (action === 'bootstrapSeed') {
      const current = readBoardData_();
      if (current.items.length === 0 && req.data) {
        writeFullBoard_(req.data);
      }
      return jsonOut_({ ok: true, data: readBoardData_() });
    }

    if (action === 'saveEventDate') {
      setConfigValue_('eventDate', String(req.eventDate || '2027-01-14'));
      touchUpdatedAt_();
      return jsonOut_({ ok: true, data: readBoardData_() });
    }

    if (action === 'saveTeam') {
      setConfigValue_('teamJson', JSON.stringify(req.team || []));
      touchUpdatedAt_();
      return jsonOut_({ ok: true, data: readBoardData_() });
    }

    if (action === 'upsertItem') {
      upsertItemRow_(guardItem_(req.item, session));
      touchUpdatedAt_();
      return jsonOut_({ ok: true, data: readBoardData_() });
    }

    if (action === 'deleteItem') {
      deleteItemRow_(Number(req.id));
      touchUpdatedAt_();
      return jsonOut_({ ok: true, data: readBoardData_() });
    }

    if (action === 'bulkUpdateItems') {
      if (Array.isArray(req.items)) {
        writeItemsTable_(req.items);
        touchUpdatedAt_();
      }
      return jsonOut_({ ok: true, data: readBoardData_() });
    }

    if (action === 'uploadDesign') {
      const uploaded = saveDesignToDrive_(req.itemId, req.hLabel, req.itemTitle, req.fileName, req.mimeType, req.base64Data, session.name);
      return jsonOut_({ ok: true, design: uploaded, data: appendDesignToItem_(Number(req.itemId), uploaded) });
    }

    if (action === 'deleteDesign') {
      const data = removeDesignFromItem_(Number(req.itemId), String(req.fileId || req.designId || ''));
      return jsonOut_({ ok: true, data });
    }

    if (action === 'submitApproval') {
      const data = updateItemApproval_(Number(req.itemId), {
        approvalStatus: 'pending',
        approvalBy: '',
        approvalAt: '',
        approvalNote: String(req.note || ''),
        status: 'review'
      });
      return jsonOut_({ ok: true, data });
    }

    // KHUSUS ERIC SANJAYA (Server-side enforcement!)
    if (action === 'approveDesign') {
      if (!isApproverSession_(session)) {
        return jsonOut_({ ok: false, code: 403, error: 'Akses ditolak: Approval hanya dapat dilakukan oleh Eric Sanjaya.' });
      }
      const decision = req.decision === 'approved' ? 'approved' : 'revision';
      const data = updateItemApproval_(Number(req.itemId), {
        approvalStatus: decision,
        approvalBy: APPROVER_NAME,
        approvalAt: new Date().toISOString(),
        approvalNote: String(req.note || ''),
        status: decision === 'approved' ? 'ready' : 'design'
      });
      return jsonOut_({ ok: true, data });
    }

    return jsonOut_({ ok: false, error: 'Action tidak dikenal: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    lock.releaseLock();
  }
}

// ==================== AUTHENTICATION ====================

function handleLogin_(req) {
  const props = PropertiesService.getScriptProperties();
  const mode = req.mode === 'approver' ? 'approver' : 'team';
  const password = String(req.password || '');

  if (mode === 'approver') {
    const expected = props.getProperty('ERIC_PASSWORD_HASH');
    if (!expected) {
      return { ok: false, error: 'Server belum disetup: jalankan fungsi setupAwal() di Apps Script.' };
    }
    if (sha256_(password) !== expected) {
      return { ok: false, error: 'Password Eric Sanjaya salah.' };
    }
    const token = Utilities.getUuid();
    const sess = { name: APPROVER_NAME, role: 'approver', loginAt: new Date().toISOString() };
    CacheService.getScriptCache().put('sess_' + token, JSON.stringify(sess), 21600);
    return { ok: true, token, session: sess };
  }

  // Team login
  const expectedPin = props.getProperty('TEAM_PIN_HASH');
  if (!expectedPin) {
    return { ok: false, error: 'Server belum disetup: jalankan fungsi setupAwal() di Apps Script.' };
  }
  if (sha256_(password) !== expectedPin) {
    return { ok: false, error: 'PIN Tim salah.' };
  }
  const memberName = String(req.memberName || 'Anggota Tim').trim() || 'Anggota Tim';
  if (memberName.toLowerCase() === APPROVER_NAME.toLowerCase()) {
    return { ok: false, error: 'Untuk masuk sebagai Eric Sanjaya, gunakan tab Login Approver.' };
  }
  const token = Utilities.getUuid();
  const sess = { name: memberName, role: 'team', loginAt: new Date().toISOString() };
  CacheService.getScriptCache().put('sess_' + token, JSON.stringify(sess), 21600);
  return { ok: true, token, session: sess };
}

function isApproverSession_(session) {
  return !!session && session.role === 'approver' && session.name === APPROVER_NAME;
}

/**
 * Menyaring item kiriman browser: kolom approval & daftar desain tidak bisa diubah
 * lewat upsert, dan status "Siap Posting" / "Sudah Terbit" butuh approval.
 */
function guardItem_(incoming, session) {
  if (!incoming || !Number(incoming.id)) throw new Error('Data konten tidak valid');
  const existing = readBoardData_().items.find(x => x.id === Number(incoming.id)) || null;
  const item = Object.assign({}, incoming);
  item.approvalStatus = existing ? existing.approvalStatus : 'none';
  item.approvalBy = existing ? existing.approvalBy : '';
  item.approvalAt = existing ? existing.approvalAt : '';
  item.approvalNote = existing ? existing.approvalNote : '';
  item.designs = existing ? existing.designs : [];

  const resetApproval = !!existing && !isApproverSession_(session) &&
    existing.status !== 'published' && existing.approvalStatus === 'approved' &&
    String(item.assetLink || '') !== existing.assetLink;
  if (resetApproval) {
    item.approvalStatus = 'none';
    item.approvalBy = '';
    item.approvalAt = '';
    if (LOCKED_STATUSES.indexOf(item.status) !== -1) item.status = 'review';
  }

  if (LOCKED_STATUSES.indexOf(item.status) !== -1 && item.approvalStatus !== 'approved' &&
      !(existing && existing.status === item.status)) {
    throw new Error('Status ini terkunci sampai desain disetujui ' + APPROVER_NAME + '.');
  }
  return item;
}

function getSession_(token) {
  if (!token) return null;
  const raw = CacheService.getScriptCache().get('sess_' + String(token));
  if (!raw) return null;
  try {
    const sess = JSON.parse(raw);
    // Sliding refresh 6 jam
    CacheService.getScriptCache().put('sess_' + String(token), raw, 21600);
    return sess;
  } catch (e) {
    return null;
  }
}

function sha256_(str) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(str), Utilities.Charset.UTF_8);
  return digest.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}

// ==================== GOOGLE DRIVE UPLOAD ====================

function getOrCreateRootFolder_() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('DRIVE_FOLDER_ID');
  if (savedId) {
    try { return DriveApp.getFolderById(savedId); } catch (e) {}
  }
  const it = DriveApp.getFoldersByName(DRIVE_ROOT_NAME);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(DRIVE_ROOT_NAME);
  props.setProperty('DRIVE_FOLDER_ID', folder.getId());
  return folder;
}

function saveDesignToDrive_(itemId, hLabel, itemTitle, fileName, mimeType, base64Data, uploader) {
  const root = getOrCreateRootFolder_();
  const safeSub = String((hLabel || ('ID-' + itemId)) + ' - ' + (itemTitle || 'Desain')).replace(/[\\/:*?"<>|]/g, '').slice(0, 60);
  const subIt = root.getFoldersByName(safeSub);
  const folder = subIt.hasNext() ? subIt.next() : root.createFolder(safeSub);

  const bytes = Utilities.base64Decode(base64Data);
  const blob = Utilities.newBlob(bytes, mimeType || 'image/png', fileName || ('desain_' + Date.now() + '.png'));
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const fileId = file.getId();
  return {
    id: 'dsn_' + Date.now() + '_' + Math.floor(Math.random() * 1000),
    fileId: fileId,
    name: file.getName(),
    url: 'https://lh3.googleusercontent.com/d/' + fileId + '=w1200',
    thumbUrl: 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1200',
    driveUrl: file.getUrl(),
    uploadedBy: uploader,
    uploadedAt: new Date().toISOString()
  };
}

// ==================== GOOGLE SHEETS STORAGE ====================

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let cfg = ss.getSheetByName(SHEET_CONFIG);
  if (!cfg) {
    cfg = ss.insertSheet(SHEET_CONFIG);
    cfg.getRange(1, 1, 1, 2).setValues([['key', 'value']]);
    cfg.setFrozenRows(1);
  }
  let cnt = ss.getSheetByName(SHEET_CONTENTS);
  if (!cnt) {
    cnt = ss.insertSheet(SHEET_CONTENTS);
    cnt.getRange(1, 1, 1, CONTENT_HEADERS.length).setValues([CONTENT_HEADERS]);
    cnt.setFrozenRows(1);
  }
  return { ss, cfg, cnt };
}

function getConfigMap_() {
  const { cfg } = ensureSheets_();
  const lastRow = cfg.getLastRow();
  const map = {};
  if (lastRow >= 2) {
    const vals = cfg.getRange(2, 1, lastRow - 1, 2).getValues();
    vals.forEach(r => { if (r[0]) map[String(r[0])] = String(r[1] || ''); });
  }
  return map;
}

function setConfigValue_(key, val) {
  const { cfg } = ensureSheets_();
  const lastRow = cfg.getLastRow();
  if (lastRow >= 2) {
    const keys = cfg.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]) === key) {
        cfg.getRange(i + 2, 2).setValue(val);
        return;
      }
    }
  }
  cfg.appendRow([key, val]);
}

function touchUpdatedAt_() {
  setConfigValue_('updatedAt', new Date().toISOString());
}

function rowToItem_(row) {
  const parseJson = (s, fb) => { try { return s ? JSON.parse(s) : fb; } catch (e) { return fb; } };
  return {
    id: Number(row[0]),
    phase: Number(row[1]),
    h: Number(row[2]),
    format: String(row[3] || 'Feed'),
    title: String(row[4] || ''),
    notes: String(row[5] || ''),
    status: String(row[6] || 'idea'),
    pic: String(row[7] || ''),
    priority: String(row[8] || 'medium'),
    headline: String(row[9] || ''),
    bg: String(row[10] || 'b'),
    slides: parseJson(row[11], []),
    caption: String(row[12] || ''),
    assetLink: String(row[13] || ''),
    subtasks: parseJson(row[14], []),
    comments: parseJson(row[15], []),
    designs: parseJson(row[16], []),
    approvalStatus: String(row[17] || 'none'),
    approvalBy: String(row[18] || ''),
    approvalAt: String(row[19] || ''),
    approvalNote: String(row[20] || '')
  };
}

function itemToRow_(it) {
  return [
    Number(it.id),
    Number(it.phase || 0),
    Number(it.h || 0),
    String(it.format || 'Feed'),
    String(it.title || ''),
    String(it.notes || ''),
    String(it.status || 'idea'),
    String(it.pic || ''),
    String(it.priority || 'medium'),
    String(it.headline || ''),
    String(it.bg || 'b'),
    JSON.stringify(it.slides || []),
    String(it.caption || ''),
    String(it.assetLink || ''),
    JSON.stringify(it.subtasks || []),
    JSON.stringify(it.comments || []),
    JSON.stringify(it.designs || []),
    String(it.approvalStatus || 'none'),
    String(it.approvalBy || ''),
    String(it.approvalAt || ''),
    String(it.approvalNote || '')
  ];
}

function readBoardData_() {
  const { cnt } = ensureSheets_();
  const cfg = getConfigMap_();
  let team = [];
  try { team = cfg.teamJson ? JSON.parse(cfg.teamJson) : []; } catch (e) {}

  const items = [];
  const lastRow = cnt.getLastRow();
  if (lastRow >= 2) {
    const rows = cnt.getRange(2, 1, lastRow - 1, CONTENT_HEADERS.length).getValues();
    rows.forEach(r => { if (r[0] !== '' && r[0] !== null) items.push(rowToItem_(r)); });
  }
  return {
    version: 3,
    updatedAt: cfg.updatedAt || '',
    eventDate: cfg.eventDate || '2027-01-14',
    team: team,
    items: items
  };
}

function writeFullBoard_(data) {
  setConfigValue_('eventDate', String(data.eventDate || '2027-01-14'));
  setConfigValue_('teamJson', JSON.stringify(data.team || []));
  writeItemsTable_(data.items || []);
  touchUpdatedAt_();
}

function writeItemsTable_(items) {
  const { cnt } = ensureSheets_();
  const lastRow = cnt.getLastRow();
  if (lastRow >= 2) {
    cnt.getRange(2, 1, lastRow - 1, CONTENT_HEADERS.length).clearContent();
  }
  if (items.length > 0) {
    const rows = items.map(itemToRow_);
    cnt.getRange(2, 1, rows.length, CONTENT_HEADERS.length).setValues(rows);
  }
}

function upsertItemRow_(item) {
  const { cnt } = ensureSheets_();
  const lastRow = cnt.getLastRow();
  const rowVals = itemToRow_(item);
  if (lastRow >= 2) {
    const ids = cnt.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (Number(ids[i][0]) === Number(item.id)) {
        cnt.getRange(i + 2, 1, 1, CONTENT_HEADERS.length).setValues([rowVals]);
        return;
      }
    }
  }
  cnt.appendRow(rowVals);
}

function deleteItemRow_(id) {
  const { cnt } = ensureSheets_();
  const lastRow = cnt.getLastRow();
  if (lastRow >= 2) {
    const ids = cnt.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (Number(ids[i][0]) === id) {
        cnt.deleteRow(i + 2);
        return;
      }
    }
  }
}

function appendDesignToItem_(itemId, design) {
  const data = readBoardData_();
  const it = data.items.find(x => x.id === itemId);
  if (!it) throw new Error('Konten tidak ditemukan');
  it.designs = it.designs || [];
  it.designs.push(design);
  // File baru wajib disetujui ulang, kecuali konten yang sudah terbit & disetujui
  if (!(it.status === 'published' && it.approvalStatus === 'approved')) {
    it.approvalStatus = 'pending';
    it.approvalBy = '';
    it.approvalAt = '';
    if (it.status !== 'published') it.status = 'review';
  }
  upsertItemRow_(it);
  touchUpdatedAt_();
  return readBoardData_();
}

function removeDesignFromItem_(itemId, targetId) {
  const data = readBoardData_();
  const it = data.items.find(x => x.id === itemId);
  if (!it) throw new Error('Konten tidak ditemukan');
  it.designs = (it.designs || []).filter(d => d.id !== targetId && d.fileId !== targetId);
  if (it.designs.length === 0 && it.status !== 'published' &&
      (it.approvalStatus === 'pending' || (it.approvalStatus === 'approved' && !it.assetLink))) {
    it.approvalStatus = 'none';
    if (it.status === 'ready') it.status = 'review';
  }
  upsertItemRow_(it);
  touchUpdatedAt_();
  return readBoardData_();
}

function updateItemApproval_(itemId, patch) {
  const data = readBoardData_();
  const it = data.items.find(x => x.id === itemId);
  if (!it) throw new Error('Konten tidak ditemukan');
  it.approvalStatus = patch.approvalStatus;
  it.approvalBy = patch.approvalBy;
  it.approvalAt = patch.approvalAt;
  it.approvalNote = patch.approvalNote;
  if (patch.status && it.status !== 'published') {
    it.status = patch.status;
  }
  upsertItemRow_(it);
  touchUpdatedAt_();
  return readBoardData_();
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
