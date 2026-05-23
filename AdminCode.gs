/* =========================================================================
   MY LITTLE ARTIST MK — ADMIN (Google Apps Script)
   ----------------------------------------------------------------------
   How it fits together:

     [Admin] uploads PNG/SVG outlines via this web form
        ↓
     File is saved to a Google Drive folder + made public
        ↓
     A row is appended to a Google Sheet: theme | name | imageUrl
        ↓
     The Sheet is "Published to web as CSV"
        ↓
     index.html fetches that CSV at startup (SHEET_URL constant)
        ↓
     The drawings appear in the kids' app, filtered by theme

   ----------------------------------------------------------------------
   SETUP (one-time):
   1. Create a new Google Sheet. Add header row:  theme | name | imageUrl
   2. File → Share → Publish to web → as CSV → copy the URL.
   3. Paste that URL into index.html as SHEET_URL.
   4. In the Sheet: Extensions → Apps Script. Paste THIS file's code.
   5. Replace SHEET_ID and FOLDER_ID below with yours.
      - SHEET_ID is in the Sheet URL: /d/<SHEET_ID>/edit
      - Create a Drive folder for uploads; FOLDER_ID is in its URL.
   6. Save. Deploy → New deployment → Web app:
        - Execute as: Me
        - Who has access: Anyone (or "Anyone with the link")
        - Click Deploy. Copy the web app URL — that's your admin page.
   7. Open the web app URL. Log in. Upload drawings.
   ========================================================================= */

const SHEET_ID  = 'PASTE_YOUR_SHEET_ID_HERE';
const FOLDER_ID = 'PASTE_YOUR_DRIVE_FOLDER_ID_HERE';
const ADMIN_EMAIL = 'your-email@example.com';   // only this email can upload

/* ---------- WEB APP ENTRY POINTS ---------- */

function doGet(e) {
  return HtmlService
    .createHtmlOutput(renderAdminHTML())
    .setTitle('My Little Artist MK — Admin')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* Called from the page via google.script.run */
function uploadDrawing(payload) {
  // ===== Auth gate — only the configured admin can write =====
  const user = Session.getActiveUser().getEmail();
  if (!ADMIN_EMAIL || !user || user !== ADMIN_EMAIL) {
    throw new Error('Not authorized');
  }

  if (!payload || typeof payload !== 'object') throw new Error('Bad payload');
  const { theme, name, base64, mimeType, filename } = payload;

  // ===== Validate inputs =====
  const ALLOWED_THEMES = ['boy', 'girl', 'all'];
  const ALLOWED_MIME = ['image/png', 'image/jpeg', 'image/webp', 'image/gif'];
  const MAX_BYTES = 8 * 1024 * 1024;  // 8 MB cap

  if (!ALLOWED_THEMES.includes(String(theme))) throw new Error('Invalid theme');
  if (!ALLOWED_MIME.includes(String(mimeType))) {
    throw new Error('Only PNG, JPG, WebP, or GIF allowed');
  }
  if (typeof base64 !== 'string' || base64.length < 100 || base64.length > MAX_BYTES * 1.4) {
    throw new Error('Image is empty or too large (max 8 MB)');
  }

  // ===== Sanitize display fields — strip control chars, HTML, quotes =====
  const safeName = String(name || 'untitled')
    .replace(/[\x00-\x1F\x7F<>'"`\\]/g, '')
    .slice(0, 80) || 'untitled';

  // Decode base64 to bytes and verify magic numbers match the claimed MIME.
  // This defends against a renamed .html / .svg / .exe that claims to be a PNG.
  const dataPart = base64.indexOf(',') >= 0 ? base64.split(',').pop() : base64;
  const bytes = Utilities.base64Decode(dataPart);
  if (bytes.length > MAX_BYTES) throw new Error('Image too large after decode');
  if (!isRealImage(bytes, mimeType)) throw new Error('File does not match its image type');

  // ===== Save to Drive =====
  const blob = Utilities.newBlob(bytes, mimeType, safeName + '.' + extFor(mimeType));
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const url = 'https://drive.google.com/uc?export=view&id=' + file.getId();

  // Append to Sheet — Apps Script writes these as values, no formula injection
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
  sheet.appendRow([theme, safeName, url]);

  return { ok: true, url: url };
}

/* Verify the file's actual magic bytes match the claimed MIME type. */
function isRealImage(bytes, mimeType) {
  if (!bytes || bytes.length < 12) return false;
  const b = function(i) { return bytes[i] & 0xFF; };
  // PNG: 89 50 4E 47 0D 0A 1A 0A
  if (mimeType === 'image/png') {
    return b(0)===0x89 && b(1)===0x50 && b(2)===0x4E && b(3)===0x47;
  }
  // JPEG: FF D8 FF
  if (mimeType === 'image/jpeg') {
    return b(0)===0xFF && b(1)===0xD8 && b(2)===0xFF;
  }
  // WebP: 52 49 46 46 ... 57 45 42 50  (RIFF....WEBP)
  if (mimeType === 'image/webp') {
    return b(0)===0x52 && b(1)===0x49 && b(2)===0x46 && b(3)===0x46
        && b(8)===0x57 && b(9)===0x45 && b(10)===0x42 && b(11)===0x50;
  }
  // GIF: 47 49 46 38 (GIF8)
  if (mimeType === 'image/gif') {
    return b(0)===0x47 && b(1)===0x49 && b(2)===0x46 && b(3)===0x38;
  }
  return false;
}

function extFor(mimeType) {
  return ({
    'image/png':  'png',
    'image/jpeg': 'jpg',
    'image/webp': 'webp',
    'image/gif':  'gif'
  })[mimeType] || 'bin';
}

function listDrawings() {
  const user = Session.getActiveUser().getEmail();
  if (!ADMIN_EMAIL || user !== ADMIN_EMAIL) throw new Error('Not authorized');
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
  const rows = sheet.getDataRange().getValues();
  return rows;
}

function deleteDrawing(rowIndex) {
  const user = Session.getActiveUser().getEmail();
  if (!ADMIN_EMAIL || user !== ADMIN_EMAIL) throw new Error('Not authorized');
  const r = parseInt(rowIndex, 10);
  if (!Number.isInteger(r) || r < 2) throw new Error('Invalid row');
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
  if (r > sheet.getLastRow()) throw new Error('Row out of range');
  sheet.deleteRow(r);
  return { ok: true };
}

/* ---------- ADMIN PAGE HTML ---------- */

function renderAdminHTML() {
  return `
<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
  * { box-sizing: border-box; }
  body {
    font-family: -apple-system, system-ui, sans-serif;
    background: #FFF6E0; color: #2A2D43;
    margin: 0; padding: 20px;
  }
  h1 { color: #FF6B9D; }
  .card {
    background: #fff; border-radius: 16px;
    padding: 20px; margin-bottom: 16px;
    box-shadow: 0 4px 12px rgba(0,0,0,0.08);
    max-width: 720px;
  }
  label { display: block; font-weight: 600; margin: 10px 0 4px; }
  input, select, button {
    width: 100%; padding: 10px; font-size: 16px;
    border-radius: 10px; border: 2px solid #E2E2EC;
    font-family: inherit;
  }
  button {
    background: #FF6B9D; color: #fff; border: none;
    cursor: pointer; font-weight: 700; margin-top: 12px;
  }
  button:hover { background: #E85488; }
  button:disabled { background: #ccc; cursor: not-allowed; }
  .row { display: flex; gap: 10px; align-items: center; padding: 8px; border-bottom: 1px solid #eee; }
  .row img { width: 60px; height: 60px; object-fit: contain; background: #f4f4fa; border-radius: 6px; }
  .row .name { flex: 1; }
  .row .theme { background: #FFE5EE; padding: 4px 10px; border-radius: 999px; font-size: 13px; }
  .row .del { width: auto; background: #FF4757; padding: 6px 12px; }
  #status { padding: 10px; border-radius: 8px; margin-top: 10px; display: none; }
  #status.ok  { background: #DFFAE3; color: #2D6A3A; display: block; }
  #status.err { background: #FFE1E1; color: #9A2A2A; display: block; }
</style>
</head>
<body>
  <h1>🎨 My Little Artist MK — Admin</h1>

  <div class="card">
    <h2>Upload a new drawing</h2>
    <label>Theme</label>
    <select id="theme">
      <option value="boy">Boy</option>
      <option value="girl">Girl</option>
      <option value="all">All (both)</option>
    </select>

    <label>Display name</label>
    <input id="name" placeholder="e.g. Friendly Dinosaur" />

    <label>Image (PNG, JPG, WebP, or GIF — black outlines on white)</label>
    <input id="file" type="file" accept="image/png,image/jpeg,image/webp,image/gif" />

    <button id="uploadBtn">Upload</button>
    <div id="status"></div>
  </div>

  <div class="card">
    <h2>Current drawings</h2>
    <div id="list">Loading…</div>
  </div>

<script>
  const $ = id => document.getElementById(id);

  function setStatus(msg, kind) {
    const s = $('status');
    s.textContent = msg;
    s.className = kind;
  }

  $('uploadBtn').addEventListener('click', () => {
    const file = $('file').files[0];
    if (!file) { setStatus('Choose a file first.', 'err'); return; }

    $('uploadBtn').disabled = true;
    setStatus('Uploading…', 'ok');

    const reader = new FileReader();
    reader.onload = () => {
      google.script.run
        .withSuccessHandler(res => {
          setStatus('Uploaded ✔', 'ok');
          $('file').value = ''; $('name').value = '';
          $('uploadBtn').disabled = false;
          loadList();
        })
        .withFailureHandler(err => {
          setStatus('Error: ' + err.message, 'err');
          $('uploadBtn').disabled = false;
        })
        .uploadDrawing({
          theme: $('theme').value,
          name:  $('name').value,
          base64: reader.result,
          mimeType: file.type,
          filename: file.name
        });
    };
    reader.readAsDataURL(file);
  });

  function loadList() {
    google.script.run
      .withSuccessHandler(rows => {
        const list = $('list');
        list.textContent = '';
        if (!Array.isArray(rows) || rows.length <= 1) {
          list.textContent = 'No drawings yet.';
          return;
        }
        for (let i = 1; i < rows.length; i++) {
          const [theme, name, url] = rows[i];
          // Validate URL before showing — defends against a corrupted Sheet
          if (typeof url !== 'string' || !/^https:\\/\\/(drive|lh3|docs)\\.google(usercontent)?\\.com\\//.test(url)) continue;
          const row = document.createElement('div');
          row.className = 'row';

          const img = document.createElement('img');
          img.src = url;
          img.alt = '';
          img.referrerPolicy = 'no-referrer';

          const nameSpan = document.createElement('span');
          nameSpan.className = 'name';
          nameSpan.textContent = String(name || '(no name)').slice(0, 80);

          const themeSpan = document.createElement('span');
          themeSpan.className = 'theme';
          themeSpan.textContent = String(theme || '').slice(0, 20);

          const delBtn = document.createElement('button');
          delBtn.className = 'del';
          delBtn.textContent = 'Delete';
          delBtn.addEventListener('click', () => {
            if (!confirm('Delete this drawing?')) return;
            google.script.run.withSuccessHandler(loadList).deleteDrawing(i + 1);
          });

          row.appendChild(img);
          row.appendChild(nameSpan);
          row.appendChild(themeSpan);
          row.appendChild(delBtn);
          list.appendChild(row);
        }
      })
      .listDrawings();
  }

  loadList();
</script>
</body>
</html>`;
}
