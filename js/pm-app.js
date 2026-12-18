/* ============================================================
   ProstarM — Site Preventive Maintenance Checklist
   (Anweta Venture Aadhaar centres, existing UPS installations)

   Shares its sign-in with the Site Survey app: the same user
   directory, the same roles, the same session. Only the records
   are kept apart.
   ============================================================ */

const APP_VERSION = 'PM-v6';

const CONFIG = {
  brand: 'ProstarM',
  client: 'Anweta Venture',
  /* Both apps are served from the same origin, so they share one browser
     storage area. The session, the cached sign-in and the language choice
     are deliberately the SAME keys as the Site Survey app — sign in once
     and both work. Drafts, records and the ID sequence are deliberately
     DIFFERENT, so PM checklists and site surveys never mix. */
  sessionKey: 'prostarm_session_v1',      // shared
  langKey: 'prostarm_lang_v1',            // shared
  authCacheKey: 'prostarm_auth_cache_v1', // shared
  draftKey: 'prostarm_pm_draft_v1',       // PM only
  seqKey: 'prostarm_pm_seq_v1',           // PM only
  storeKey: 'prostarm_pm_records_v1',     // PM only

  /* ---------------------------------------------------------------
     Power Automate / SharePoint
     Paste the HTTP POST URL of the "When an HTTP request is received"
     trigger here. Leave it empty to keep everything on the device.
     text/plain keeps the request "simple" so the browser does not send
     a CORS preflight, which the Power Automate request trigger does
     not answer. The flow parses the body with json(triggerBody()).
     --------------------------------------------------------------- */
  flowUrl: (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.flowUrl) || '',
  listUrl: (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.listUrl) || '',
  authUrl: (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.authUrl) || '',
  // Flow 3, GET — returns a visit's photographs from the PMVisitPhotos library,
  // so a report opened on any device shows them, not only on the phone that
  // took them. Empty means reports show only photos held on this device.
  photoUrl: (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.photoUrl) || '',
  photoTimeoutMs: 100000,
  flowContentType: (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.flowContentType) || 'text/plain;charset=UTF-8',
  flowTimeoutMs: 45000,
  // Resolution is unchanged: photoMaxPx is the same 1400px long edge as before,
  // so pictures keep the detail an engineer needs. What changed is the file
  // size — quality is stepped down until the JPEG fits photoTargetKB, which
  // typically takes a 400 KB frame to about 100 KB with no visible loss on a
  // phone or in the printed report.
  photoMaxPx: 1400,
  photoQuality: 0.72,          // starting quality
  photoTargetKB: 110,          // aim for this or smaller
  photoMinQuality: 0.4,        // never go below this, however large the frame
  // Location is optional: some engineers' phones cannot report one. When
  // false the checklist reaches 100% and submits without it; a location the
  // engineer does capture is still saved and printed. Set true to require it.
  gpsRequired: false,
  requiredPhotos: { site: 1, ups: 1, battery: 1, bms: 0, pmwork: 1, safety: 0, wire: 1 },

  /* A neutral-to-earth reading above this is worth flagging. */
  earthVoltageMax: 2.5
};

/* ============================================================
   0b. IndexedDB-backed storage (drop-in replacement for localStorage)
   ------------------------------------------------------------
   Everything below used to read/write the browser's localStorage
   directly. Photo-heavy drafts and submitted surveys can be large
   (base64 images), and localStorage's ~5-10MB per-origin quota was
   a real ceiling in the field. IndexedDB has a much larger quota
   and does not block the main thread.

   To avoid rewriting every call site into async/await (this file
   reads storage synchronously in dozens of places — during render,
   inside try/catch fallbacks, etc.), LS mirrors the exact
   localStorage API (getItem/setItem/removeItem/key/length) but is
   backed by a real IndexedDB object store:
     - On boot, every record is loaded once into an in-memory
       mirror (LS.ready resolves when that's done).
     - getItem/key/length read the in-memory mirror synchronously,
       so every existing call site keeps working unchanged.
     - setItem/removeItem update the mirror immediately (so a
       synchronous read-after-write in the same call stack still
       sees the new value) and write through to IndexedDB in the
       background, matching the original code's "best effort,
       swallow the error" behaviour around localStorage.
   ============================================================ */
const LS = (function () {
  const DB_NAME = 'prostarm_idb_v1';
  const STORE = 'kv';
  const mirror = new Map();
  let db = null;

  function openDB() {
    return new Promise((resolve, reject) => {
      if (!window.indexedDB) { reject(new Error('IndexedDB unavailable')); return; }
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => { req.result.createObjectStore(STORE); };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error || new Error('IndexedDB open failed'));
    });
  }

  // Keys this app has ever written to localStorage. Used once, on the very
  // first boot after this update, to move anyone's existing drafts/surveys/
  // session out of localStorage and into IndexedDB, so upgrading the app
  // does not lose data that was already saved on the device.
  const KNOWN_KEYS = [
    'prostarm_session_v1', 'prostarm_lang_v1', 'prostarm_auth_cache_v1',
    'prostarm_pm_draft_v1', 'prostarm_pm_seq_v1', 'prostarm_pm_records_v1'
  ];
  function migrateFromLocalStorage() {
    try {
      if (!window.localStorage) return;
      KNOWN_KEYS.forEach(key => {
        if (mirror.has(key)) return; // IndexedDB already has it — don't overwrite
        const val = localStorage.getItem(key);
        if (val === null) return;
        mirror.set(key, val);
        persist(key, val);
        localStorage.removeItem(key);
      });
    } catch (e) { /* localStorage inaccessible — nothing to migrate */ }
  }

  function hydrate() {
    return openDB().then(database => new Promise((resolve, reject) => {
      db = database;
      const tx = db.transaction(STORE, 'readonly');
      const store = tx.objectStore(STORE);
      const cursorReq = store.openCursor();
      cursorReq.onsuccess = (e) => {
        const cur = e.target.result;
        if (cur) { mirror.set(cur.key, cur.value); cur.continue(); }
        else { migrateFromLocalStorage(); resolve(); }
      };
      cursorReq.onerror = () => reject(cursorReq.error);
    })).catch(err => {
      // No IndexedDB (very old browser / private-mode restrictions) — the
      // mirror simply stays empty and behaves like a fresh, empty store.
      db = null;
      lsUnavailable = err && err.message ? err.message : String(err);
    });
  }

  function persist(key, value) {
    if (!db) return;
    try {
      const tx = db.transaction(STORE, 'readwrite');
      tx.objectStore(STORE).put(value, key);
      // put() itself is fire-and-forget (callers read/write the in-memory
      // mirror synchronously), but a failure — e.g. the device is genuinely
      // out of disk space — only surfaces asynchronously via the
      // transaction. Report it through the same LS.onWriteError hook the
      // rest of the app already listens on, rather than swallowing it.
      tx.onerror = tx.onabort = () => {
        if (typeof LS.onWriteError === 'function') {
          LS.onWriteError(key, (tx.error && tx.error.message) || 'write failed');
        }
      };
    } catch (e) {
      if (typeof LS.onWriteError === 'function') LS.onWriteError(key, e.message || String(e));
    }
  }

  function remove(key) {
    if (!db) return;
    try {
      const tx = db.transaction(STORE, 'readwrite');
      tx.objectStore(STORE).delete(key);
    } catch (e) {}
  }

  let lsUnavailable = '';
  const ready = hydrate();

  return {
    ready,
    onWriteError: null, // app.js sets this to surface async write failures in diagnostics
    getItem(key) { return mirror.has(key) ? mirror.get(key) : null; },
    setItem(key, value) {
      value = String(value);
      mirror.set(key, value);
      persist(key, value);
    },
    removeItem(key) { mirror.delete(key); remove(key); },
    key(i) { return Array.from(mirror.keys())[i] ?? null; },
    get length() { return mirror.size; },
    get unavailable() { return lsUnavailable; }
  };
})();

/* Two-letter codes keep the stored file name short: SC-01.jpg rather than
   sitecondition-P1757580000000a3f2.jpg. Shorter names mean shorter URLs in
   every row and a lighter listing. */
const PHOTO_CODE = { site:'ST', ups:'UP', battery:'BT', pmwork:'PM', safety:'SS', wire:'WM' };

const PHOTO_SECTIONS = [
  ['site','Site and UPS room'],
  ['ups','UPS unit and display'],
  ['battery','Battery bank'],
  ['bms','BMS screen and readings'],
  ['pmwork','Maintenance activity'],
  ['safety','Space and safety'],
  ['wire','Wire and MCCB']
];

const STEPS = [
  { id:'visit',   label:'Visit'      },
  { id:'ups',     label:'UPS'        },
  { id:'battery', label:'Battery'    },
  { id:'bms',     label:'BMS'        },
  { id:'pmwork',  label:'PM work'    },
  { id:'safety',  label:'Safety'     },
  { id:'power',   label:'Power'      },
  { id:'wire',    label:'Wire & MCCB'},
  { id:'load',    label:'Load'       },
  { id:'review',  label:'Review'     }
];

const MANDATORY = {
  visit:   ['site','photo:site'].concat(CONFIG.gpsRequired ? ['gps'] : []),
  ups:     ['upsMake','upsSerial','upsMode','alarmPresent','photo:ups'],
  battery: ['battType','inspPhysical','photo:battery'],
  bms:     ['battBankV','backupTested','inspSafety'],
  pmwork:  ['pmTasks','photo:pmwork'],
  safety:  ['branchFloor','ventilation','acAvailable','acWorking','waterLeakage',
            'fireExtinguisher','fireValid','housekeeping'],
  power:   ['voltR','voltY','voltB','earthAvailable'],
  wire:    ['inCableSize','outCableSize','earthCableSize','inMccbRating','outMccbRating',
            'battDcCableSize','battDcBreaker','photo:wire'],
  load:    ['loadRows'],
  review:  ['upsStatus','battStatus','spareRequired']
};

const RADIO_GROUPS = ['upsMode','alarmPresent','battType','bmsOk','bmsAlarm',
  'cellBalance','packComms','backupTested','branchFloor','ventilation','acAvailable',
  'acWorking','waterLeakage','fireExtinguisher','fireValid','housekeeping','earthAvailable',
  'inMccbType','outMccbType','upsStatus','battStatus','spareRequired'];


/* The four roles. `id` is the value in the user master; `scope` is the rule the
   survey list applies. Everything else in the app reads from here. */
const ROLES = [
  { id:'admin',    label:'HO Admin',         scope:'Every zone' },
  { id:'regional', label:'Regional Manager', scope:'Own zone' },
  { id:'branch',   label:'Branch Official',  scope:'Own branch' },
  { id:'engineer', label:'Field Engineer',   scope:'Own visits' }
];
const roleLabel = id => (ROLES.find(r => r.id === id) || {}).label || id || '—';
const roleScope = id => (ROLES.find(r => r.id === id) || {}).scope || '';

const LABELS = {
  site:'Site', gps:'GPS location', surveyDate:'Visit date',
  upsMake:'UPS make', upsSerial:'UPS serial number', upsMode:'Running mode',
  alarmPresent:'Alarm or fault', battType:'Battery type / chemistry',
  battBankV:'Total battery bank voltage', bmsOk:'BMS communication status',
  bmsAlarm:'BMS alarm status', battStatus:'Battery bank condition',
  inspPhysical:'Battery physical inspection', inspSafety:'Battery safety and protection',
  backupTested:'Backup test', pmTasks:'Maintenance activities',
  loadRows:'Load details', branchFloor:'Branch floor',
  ventilation:'Ventilation', acAvailable:'AC availability', acWorking:'AC working condition',
  waterLeakage:'Water leakage', fireExtinguisher:'Fire extinguisher',
  fireValid:'Fire extinguisher validity', housekeeping:'Housekeeping',
  voltR:'R phase voltage', voltY:'Y phase voltage', voltB:'B phase voltage',
  earthAvailable:'Earthing availability',
  upsStatus:'Overall UPS status', spareRequired:'Spare required',
  'photo:site':'Site photograph', 'photo:ups':'UPS photograph',
  'photo:battery':'Battery photograph', 'photo:bms':'BMS screen photograph',
  'photo:pmwork':'Activity photograph',
  'photo:safety':'Space & safety photograph', 'photo:wire':'Wire & MCCB photograph'
};

const SECTION_TITLE = { visit:'Visit & site information', ups:'UPS unit',
  battery:'Battery bank details', bms:'Battery electrical & BMS',
  pmwork:'PM activities', safety:'Space & safety', power:'Power input',
  wire:'Wire & MCCB', load:'Load calculation', review:'Review' };

/* ---- Helpers ---- */
const $  = (s, r) => (r || document).querySelector(s);
const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
const esc = v => String(v == null ? '' : v)
  .replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
const num = v => { const n = parseFloat(v); return isFinite(n) ? n : null; };
const pad = (n, w) => String(n).padStart(w, '0');
const inr = n => (n || 0).toLocaleString('en-IN');
const todayISO = () => { const d = new Date();
  return d.getFullYear() + '-' + pad(d.getMonth()+1,2) + '-' + pad(d.getDate(),2); };
const fmtDate = iso => { if (!iso) return '—'; const p = String(iso).split('-');
  return p.length === 3 ? p[2] + '-' + p[1] + '-' + p[0] : iso; };

/* Dates on screen and on the report are dd-mm-yyyy everywhere, so timestamps
   (photo captions, the report footer, draft "saved at") are formatted here
   rather than left to whatever locale the phone happens to be set to. */
const pad2 = n => String(n).padStart(2, '0');
const fmtDay = v => {
  if (v == null || v === '') return '—';
  if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v)) return fmtDate(v);
  const d = new Date(v);
  return isNaN(d) ? String(v) : pad2(d.getDate()) + '-' + pad2(d.getMonth() + 1) + '-' + d.getFullYear();
};
const fmtStamp = v => {
  if (v == null || v === '') return '—';
  const d = new Date(v);
  if (isNaN(d)) return String(v);
  let h = d.getHours(); const ap = h < 12 ? 'AM' : 'PM'; h = h % 12 || 12;
  return fmtDay(d) + ', ' + h + ':' + pad2(d.getMinutes()) + ' ' + ap;
};
const on = (sel, ev, fn) => { const el = $(sel); if (el) el.addEventListener(ev, fn); };

/* ---- Language ---- */
let LANG = 'en';
function t(s) {
  if (LANG === 'en' || s == null) return s;
  const dict = (typeof I18N !== 'undefined' && I18N[LANG]) || {};
  return Object.prototype.hasOwnProperty.call(dict, s) ? dict[s] : s;
}

function setLang(lang, quiet) {
  LANG = (lang === 'hi') ? 'hi' : 'en';
  try { LS.setItem(CONFIG.langKey, LANG); } catch (e) {}
  document.documentElement.lang = LANG;
  applyLang();
  if (!quiet) refresh();
}

function applyLang() {
  $$('[data-i18n]').forEach(el => { el.textContent = t(el.getAttribute('data-i18n')); });
  $$('[data-i18n-ph]').forEach(el => { el.placeholder = t(el.getAttribute('data-i18n-ph')); });
  $$('.langtoggle button').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.lang === LANG)));
  $('#btnShowPass').textContent = t($('#loginPass').type === 'password' ? 'Show' : 'Hide');
  buildPhotoBlocks(false);
  PHOTO_SECTIONS.forEach(([k]) => renderPhotos(k));
  buildStateFilter();
  buildStepper();
  paintRolePicker();
  buildLoadTable();      // the phone layout puts its labels in data attributes
  buildTaskList();
  buildInspectionList('physical', '#physicalList');
  buildInspectionList('safety', '#safetyList');
  buildPackRows();
  paintEditBanner();
  if (appView === 'mine') renderMine();
  if (appView === 'dash') { buildDashFilters(); renderDashboard(); }
  paintScope();
  paintGps();
  if ($('#reportBody').innerHTML.trim()) buildReport(reportData);
}

let toastTimer;
function toast(msg) {
  const t = $('#toast'); t.textContent = msg; t.classList.add('show');
  clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.remove('show'), 2600);
}

/* ---- State ---- */
const LOAD_ITEMS = LOAD_MASTER.filter(r => r.type === 'item');

function blankLoadRows() {
  return LOAD_MASTER.map((r, i) => r.type === 'group'
    ? { i, type:'group', item:r.item }
    : { i, type:'item', item:r.item, count:'', watts:String(r.watts),
        upsCount:'', critical:r.critical || '', remarks:r.remarks || '' });
}

/* Each maintenance task starts unanswered; the engineer marks Done,
   Not done or Not applicable. */
/* Every inspection line starts unanswered, with an empty remark. The index
   is the position in PM_INSPECTION_ITEMS, so it means the same thing in the
   form, the payload and the report. */
function blankInspections() {
  return PM_INSPECTION_ITEMS.map((x, i) => ({
    i: i, group: x.group, item: x.item, status: '', remark: ''
  }));
}

/* A pack row. The bank size is not known until the engineer counts it, so
   rows are added rather than pre-built. */
function blankPack(n) {
  return { n: n, voltage: '', temperature: '', soc: '', alarm: '', status: '' };
}

function blankPmTasks() {
  return PM_TASK_MASTER.map((r, i) => r.type === 'group'
    ? { i, type:'group', item:r.item }
    : { i, type:'task', item:r.item, critical:!!r.critical, status:'' });
}

const state = {
  draftId: null, surveyId: '', submitted: false, submittedAt: null, startedAt: null,
  step: 'visit', user: null, site: null, gps: null,
  editingId: null, revision: 1,
  loadNA: false,
  loadRows: blankLoadRows(),
  pmTasks: blankPmTasks(),
  fields: {},
  pmInspect: blankInspections(),
  packs: [],
  photos: { site:[], ups:[], battery:[], bms:[], pmwork:[], safety:[], wire:[] }
};

/* ============================================================
   1. Capacity matching against the Line Diagram master
   ============================================================ */
function parseCapacity(text) {
  if (!text) return null;
  const s = String(text);
  const kva = s.match(/(\d+(?:\.\d+)?)\s*k\s*v\s*a/i);
  if (!kva) return null;
  let minutes = null;
  const hr = s.match(/(\d+(?:\.\d+)?)\s*(?:hours?|hrs?|h)\b/i);
  const mn = s.match(/(\d+(?:\.\d+)?)\s*(?:minutes?|mins?|min)\b/i);
  if (hr) minutes = parseFloat(hr[1]) * 60;
  else if (mn) minutes = parseFloat(mn[1]);
  return { kva: parseFloat(kva[1]), minutes };
}

function findRecommendation(capacityText) {
  const want = parseCapacity(capacityText);
  if (!want) return null;
  return LINE_DIAGRAM_MASTER.find(r => {
    const have = parseCapacity(r.requirement);
    return have && have.kva === want.kva && have.minutes === want.minutes;
  }) || null;
}
const isRange = v => /[\/\-–]/.test(String(v || '').trim()) || /or/i.test(String(v || ''));

/* ============================================================
   2. Photographs
   ============================================================ */
let photoTarget = null;

const dataUrlBytes = u => u ? Math.round((u.length - (u.indexOf(',') + 1)) * 3 / 4) : 0;

function compressImage(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error('read failed'));
    reader.onload = () => {
      const img = new Image();
      img.onerror = () => reject(new Error('decode failed'));
      img.onload = () => {
        const max = CONFIG.photoMaxPx;
        let w = img.width, h = img.height;
        if (w > max || h > max) { const k = Math.min(max/w, max/h); w = Math.round(w*k); h = Math.round(h*k); }
        const c = document.createElement('canvas');
        c.width = w; c.height = h;
        c.getContext('2d').drawImage(img, 0, 0, w, h);

        // Same canvas, same pixels — only the JPEG quality comes down, and only
        // as far as it needs to to reach the target.
        const target = CONFIG.photoTargetKB * 1024;
        let q = CONFIG.photoQuality;
        let out = c.toDataURL('image/jpeg', q);
        while (dataUrlBytes(out) > target && q > CONFIG.photoMinQuality) {
          q = Math.max(CONFIG.photoMinQuality, q - 0.08);
          out = c.toDataURL('image/jpeg', q);
        }
        resolve({ dataUrl: out, width: w, height: h, bytes: dataUrlBytes(out), quality: +q.toFixed(2) });
      };
      img.src = reader.result;
    };
    reader.readAsDataURL(file);
  });
}

async function addPhotos(key, files) {
  if (!files || !files.length) return;
  let added = 0;
  for (const f of files) {
    if (!/^image\//.test(f.type)) continue;
    try {
      const img = await compressImage(f);
      state.photos[key].push({
        id: 'P' + Date.now().toString(36) + Math.random().toString(36).slice(2,5),
        dataUrl: img.dataUrl,
        bytes: img.bytes, width: img.width, height: img.height, quality: img.quality,
        ts: new Date().toISOString(),
        caption: ''
      });
      added++;
    } catch (e) {}
  }
  if (added) { renderPhotos(key); refresh(); toast(added + ' ' + t(added > 1 ? 'photographs' : 'photograph')); }
  else toast(t('No image files were added.'));
}

function buildPhotoBlocks(wire) {
  $$('.photos').forEach(box => {
    const key = box.dataset.photo, label = box.dataset.label;
    const min = CONFIG.requiredPhotos[key] || 0;
    box.innerHTML =
      '<div class="ptop"><b>' + esc(t(label)) + (min ? ' <span class="req"></span>' : '') + '</b>' +
      '<span class="count" id="cnt-' + key + '">0 photographs</span></div>' +
      '<div class="pbtns">' +
        '<button type="button" class="pbtn" data-cam="' + key + '">' + esc(t('Take photograph')) + '</button>' +
        '<button type="button" class="pbtn alt" data-up="' + key + '">' + esc(t('Upload photograph')) + '</button>' +
      '</div>' +
      (min ? '<div class="err" id="err-photo-' + key + '">' + esc(t('At least 1 photograph required in this section.')) + '</div>' : '') +
      '<div class="thumbs" id="th-' + key + '"></div>';
  });

  if (wire === false) return;
  document.addEventListener('click', e => {
    const cam = e.target.closest('[data-cam]'), up = e.target.closest('[data-up]');
    if (cam) { photoTarget = cam.dataset.cam; $('#fileCam').click(); }
    if (up)  { photoTarget = up.dataset.up;  $('#filePick').click(); }
    const del = e.target.closest('.del');
    if (del) {
      state.photos[del.dataset.key] = state.photos[del.dataset.key].filter(p => p.id !== del.dataset.id);
      renderPhotos(del.dataset.key); refresh(); toast(t('Photograph deleted.'));
    }
  });

  ['#filePick','#fileCam'].forEach(sel => {
    $(sel).addEventListener('change', async ev => {
      if (photoTarget) await addPhotos(photoTarget, ev.target.files);
      ev.target.value = '';
    });
  });
}

function renderPhotos(key) {
  const list = state.photos[key] || [];
  const cnt = $('#cnt-' + key);
  if (cnt) cnt.textContent = list.length + ' ' + t(list.length === 1 ? 'photograph' : 'photographs');
  const wrap = $('#th-' + key);
  if (!wrap) return;
  wrap.innerHTML = list.map(p =>
    '<figure class="thumb">' +
      '<img src="' + p.dataUrl + '" alt="">' +
      '<button type="button" class="del" data-key="' + key + '" data-id="' + p.id + '" aria-label="Delete photograph">✕</button>' +
      '<div class="meta">' + esc(fmtDay(p.ts)) +
        (p.bytes ? ' · ' + Math.round(p.bytes/1024) + ' KB' : '') +
        (p.width ? ' · ' + p.width + '×' + p.height : '') + '</div>' +
      '<input type="text" placeholder="' + esc(t('Caption')) + '" value="' + esc(p.caption) + '" data-cap="' + p.id + '" data-capkey="' + key + '">' +
    '</figure>').join('');
  $$('[data-cap]', wrap).forEach(inp => {
    inp.addEventListener('input', () => {
      const ph = state.photos[inp.dataset.capkey].find(x => x.id === inp.dataset.cap);
      if (ph) { ph.caption = inp.value; queueSave(); }
    });
  });
}
const totalPhotos = () => Object.values(state.photos).reduce((a, l) => a + l.length, 0);

/* ============================================================
   3. Site selection
   ============================================================ */
let siteScope = 'branch';   // 'branch' = sites in the signed-in user's branch, 'all' = every site

const userBranch = () => (state.user && state.user.branch) ? state.user.branch : '';
const branchSites = () => {
  const b = userBranch();
  return b ? SITE_MASTER.filter(s => s.branch === b) : [];
};

let stateFilterValue = '';

function buildStateFilter() {
  const sel = $('#stateFilter');
  if (!sel) return;
  const states = [];
  SITE_MASTER.forEach(s => { if (s.state && states.indexOf(s.state) === -1) states.push(s.state); });
  states.sort();
  sel.innerHTML = '<option value="">' + esc(t('All states')) + ' (' + SITE_MASTER.length + ')</option>' +
    states.map(st => '<option value="' + esc(st) + '">' + esc(st) + ' (' +
      SITE_MASTER.filter(x => x.state === st).length + ')</option>').join('');
  sel.value = stateFilterValue;
}

function scopedSites() {
  let pool = (siteScope === 'branch' && branchSites().length) ? branchSites() : SITE_MASTER;
  if (stateFilterValue) pool = pool.filter(s => s.state === stateFilterValue);
  return pool;
}

function paintScope() {
  const n = branchSites().length, b = userBranch();
  const btnBranch = $('#siteScope [data-scope="branch"]');
  const btnAll = $('#siteScope [data-scope="all"]');
  if (!btnBranch) return;
  // With no branch sites there is nothing to scope to, so hide the control entirely.
  $('#siteScope').style.display = n ? 'flex' : 'none';
  if (!n) siteScope = 'all';
  btnBranch.textContent = (b || t('My branch')) + ' (' + n + ')';
  btnAll.textContent = t('All sites') + ' (' + SITE_MASTER.length + ')';
  btnBranch.setAttribute('aria-pressed', String(siteScope === 'branch'));
  btnAll.setAttribute('aria-pressed', String(siteScope !== 'branch'));
}

function buildSiteSearch() {
  const input = $('#siteSearch'), box = $('#siteResults');
  const close = () => { box.classList.remove('show'); input.setAttribute('aria-expanded','false'); };

  const matches = (pool, term) => pool.filter(s =>
    s.siteCode.toLowerCase().includes(term) || s.siteName.toLowerCase().includes(term) ||
    s.state.toLowerCase().includes(term) || s.branch.toLowerCase().includes(term) ||
    s.zone.toLowerCase().includes(term));

  const rowHtml = s => '<button type="button" data-code="' + esc(s.siteCode) + '">' +
    '<span class="rc">' + esc(s.siteCode) + ' · ' + esc(s.siteName) + '</span>' +
    '<span class="rm">' + esc(s.state) + ' · ' + esc(s.branch) +
    ' · ' + esc(s.upsCapacity) + '</span></button>';

  function render(q) {
    const term = q.trim().toLowerCase();
    const pool = scopedSites();
    let hits = !term ? pool.slice(0, 25) : matches(pool, term).slice(0, 60);
    let note = '';

    // An engineer sometimes surveys outside their own branch, so a branch-scoped
    // search that finds nothing falls back to the full list rather than dead-ending.
    if (term && !hits.length && pool.length !== SITE_MASTER.length) {
      const wider = matches(SITE_MASTER, term).slice(0, 60);
      if (wider.length) {
        hits = wider;
        note = '<div class="empty">' + esc(t('Not in') + ' ' + (stateFilterValue || userBranch()) + ' — ' +
               t('showing matches from all sites.')) + '</div>';
      }
    }

    box.innerHTML = hits.length
      ? note + hits.map(rowHtml).join('')
      : '<div class="empty">' + esc(t('No site matches that search. Check the code, name, state or branch.')) + '</div>';
    box.classList.add('show');
    input.setAttribute('aria-expanded','true');
  }
  window.renderSiteResults = render;

  input.addEventListener('focus', () => render(input.value));
  input.addEventListener('input', () => render(input.value));
  input.addEventListener('click', () => render(input.value));
  input.addEventListener('keydown', e => { if (e.key === 'Escape') close(); });
  box.addEventListener('click', e => {
    const b = e.target.closest('[data-code]');
    if (b) { selectSite(b.dataset.code); close(); }
  });
  $('#stateFilter').addEventListener('change', e => {
    stateFilterValue = e.target.value;
    render(input.value);
    input.focus();
  });
  $('#siteScope').addEventListener('click', e => {
    const b = e.target.closest('[data-scope]');
    if (!b) return;
    siteScope = b.dataset.scope;
    paintScope();
    render(input.value);
    input.focus();
  });
  document.addEventListener('click', e => {
    if (!e.target.closest('.search-wrap') && !e.target.closest('#siteScope')) close();
  });
}

function selectSite(code) {
  const s = SITE_MASTER.find(x => x.siteCode === code);
  if (!s) return;
  state.site = s;
  if (!state.startedAt) state.startedAt = new Date().toISOString();
  $('#siteSearch').value = s.siteCode + ' · ' + s.siteName;
  paintSite();
  refresh();
}

function paintSite() {
  const s = state.site;
  $('#siteBlock').style.display = s ? 'block' : 'none';
  if (!s) return;
  $('#hSiteCode').textContent = s.siteCode;
  $('#hSiteName').textContent = s.siteName;
  $('#hUpsCap').textContent   = s.upsCapacity;
  $('#mAddress').textContent  = s.address || '—';
  $('#mState').textContent    = s.state || '—';
  $('#mBranch').textContent   = (s.branch || '—') + (s.zone ? ' · ' + s.zone : '');
  $('#tileCap').textContent   = s.upsCapacity;
  paintRatedBackup();
  paintPmHistory();
}

/* The backup the UPS is rated for, read out of the capacity string in the
   site master, so the engineer compares against the right number. */
function ratedBackupMinutes() {
  const cap = state.site ? parseCapacity(state.site.upsCapacity) : null;
  return cap && cap.minutes != null ? cap.minutes : null;
}

function paintRatedBackup() {
  const el = $('#backupRated');
  if (!el) return;
  const m = ratedBackupMinutes();
  el.value = m == null ? '' : m;
  state.fields.backupRated = el.value;
  paintBackupVerdict();
}

/* Backup achieved against backup rated, said plainly. Below 80% of rated is
   where a lithium bank is usually already losing capacity. */
function paintBackupVerdict() {
  const box = $('#backupVerdict');
  if (!box) return;
  const rated = ratedBackupMinutes(), actual = num(state.fields.backupActual);
  if (rated == null || actual == null || actual <= 0) { box.innerHTML = ''; return; }
  const pct = Math.round(actual / rated * 100);
  const cls = pct >= 90 ? 'ok' : pct >= 80 ? 'warn' : 'bad';
  const word = pct >= 90 ? 'Backup is within the rated figure'
             : pct >= 80 ? 'Backup is slightly below rated'
             : 'Backup is well below rated — battery health needs review';
  box.innerHTML = '<span class="tag ' + cls + '">' + pct + '% ' + esc(t('of rated')) +
                  '</span> <span class="hint" style="margin:0">' + esc(t(word)) + '</span>';
}

/* Cell voltage difference is max minus min, so it is worked out rather than
   typed — a hand-calculated spread is the easiest number on the sheet to get
   wrong. Flagged against the OEM limit the engineer enters. */
function paintCellSpread() {
  const el = $('#cellVdiff'), note = $('#vdiffNote');
  if (!el) return;
  const hi = num(state.fields.cellVmax), lo = num(state.fields.cellVmin);
  if (hi == null || lo == null) { el.value = ''; state.fields.cellVdiff = ''; }
  else {
    const mv = Math.round((hi - lo) * 1000);
    el.value = mv; state.fields.cellVdiff = String(mv);
  }
  if (note) {
    const mv = num(state.fields.cellVdiff), lim = num(state.fields.cellVdiffLimit);
    if (mv == null || lim == null || lim <= 0) { note.style.display = 'none'; note.innerHTML = ''; }
    else {
      note.style.display = 'block';
      note.innerHTML = mv > lim
        ? '<span class="tag bad">' + esc(t('Above the OEM limit of')) + ' ' + lim + ' mV</span>'
        : '<span class="tag ok">' + esc(t('Within the OEM limit')) + '</span>';
    }
  }
  const tn = $('#tmaxNote');
  if (tn) {
    const tmax = num(state.fields.cellTmax), tlim = num(state.fields.cellTempLimit);
    if (tmax == null || tlim == null || tlim <= 0) { tn.style.display = 'none'; tn.innerHTML = ''; }
    else {
      tn.style.display = 'block';
      tn.innerHTML = tmax > tlim
        ? '<span class="tag bad">' + esc(t('Above the OEM limit of')) + ' ' + tlim + ' °C</span>'
        : '<span class="tag ok">' + esc(t('Within the OEM limit')) + '</span>';
    }
  }
}

/* kWh is Ah times nominal volts over a thousand. Offered rather than forced,
   because a nameplate figure may differ from the arithmetic. */
function paintBankKwh() {
  const note = $('#kwhNote');
  if (!note) return;
  const ah = num(state.fields.battBankAh), v = num(state.fields.battNominalV);
  if (ah == null || v == null || ah <= 0 || v <= 0) { note.style.display = 'none'; note.innerHTML = ''; return; }
  const kwh = (ah * v / 1000);
  note.style.display = 'block';
  note.textContent = t('From Ah and nominal voltage') + ': ' + kwh.toFixed(2) + ' kWh';
}

/* What this site's previous visits looked like, drawn from whatever records
   this device holds. Saves the engineer hunting for the last report. */
function paintPmHistory() {
  const box = $('#pmHistory');
  if (!box || !state.site) return;
  const past = storedSurveys()
    .filter(r => (r.site || {}).siteCode === state.site.siteCode && r.surveyId !== state.surveyId)
    .sort((x, y) => String(y.surveyDate || '').localeCompare(String(x.surveyDate || '')))
    .slice(0, 3);
  if (!past.length) { box.style.display = 'none'; box.innerHTML = ''; return; }
  box.style.display = '';
  box.innerHTML = '<b>' + esc(t('Earlier visits to this site')) + '</b>' +
    past.map(r => '<div class="hrow"><span>' + esc(fmtDate(r.surveyDate)) +
      '</span><span class="tag ' +
      (r.upsStatus === 'Healthy' ? 'ok' : r.upsStatus === 'Critical' ? 'bad' : 'warn') + '">' +
      esc(t(r.upsStatus || '—')) + '</span></div>').join('');
}

/* ============================================================
   4. Load calculation
   ============================================================ */
/* ============================================================
   4b. Preventive maintenance activity checklist
   ============================================================ */
const TASK_STATES = [
  { v:'Done',           label:'Done',           cls:'ok'   },
  { v:'Not Done',       label:'Not done',       cls:'bad'  },
  { v:'Not Applicable', label:'Not applicable', cls:'na'   }
];

/* ---- battery inspections (sections F and H) ---------------------------- */
const INSPECT_STATES = [
  { v:'OK',     label:'OK',     cls:'ok'  },
  { v:'Not OK', label:'Not OK', cls:'bad' },
  { v:'N/A',    label:'N/A',    cls:'na'  }
];

const inspectionRows = g => state.pmInspect.filter(r => r.group === g);

function buildInspectionList(group, boxId) {
  const box = $(boxId);
  if (!box) return;
  box.innerHTML = inspectionRows(group).map(r =>
    '<div class="insprow" data-insp="' + r.i + '">' +
      '<div class="iname">' + esc(t(r.item)) + '</div>' +
      '<div class="ibtns">' + INSPECT_STATES.map(s =>
        '<button type="button" class="tbtn ' + s.cls + '" data-insp-i="' + r.i + '" data-v="' + s.v + '"' +
        ' aria-pressed="' + (r.status === s.v) + '">' + esc(t(s.label)) + '</button>').join('') +
      '</div>' +
      '<div class="iremark"' + (r.status === 'Not OK' ? '' : ' style="display:none"') + '>' +
        '<input type="text" data-insp-remark="' + r.i + '" value="' + esc(r.remark) + '"' +
        ' placeholder="' + esc(t('What exactly was found')) + '">' +
      '</div>' +
    '</div>').join('');
  calcInspections(group);
}

function setInspection(i, v) {
  const r = state.pmInspect[i];
  if (!r) return;
  r.status = (r.status === v) ? '' : v;
  if (r.status !== 'Not OK') r.remark = '';
  buildInspectionList(r.group, r.group === 'physical' ? '#physicalList' : '#safetyList');
  refresh();
}

function calcInspections(group) {
  const rows = inspectionRows(group);
  const ok = rows.filter(r => r.status === 'OK').length;
  const bad = rows.filter(r => r.status === 'Not OK').length;
  const na = rows.filter(r => r.status === 'N/A').length;
  const box = $(group === 'physical' ? '#physicalTiles' : '#safetyTiles');
  if (box) box.innerHTML =
    '<div class="tile"><b>' + ok  + '</b><span>' + esc(t('OK')) + '</span></div>' +
    '<div class="tile"><b>' + bad + '</b><span>' + esc(t('Not OK')) + '</span></div>' +
    '<div class="tile"><b>' + na  + '</b><span>' + esc(t('N/A')) + '</span></div>' +
    '<div class="tile"><b>' + (rows.length - ok - bad - na) + '</b><span>' + esc(t('Pending')) + '</span></div>';
  const err = $(group === 'physical' ? '#err-inspPhysical' : '#err-inspSafety');
  const answered = rows.filter(r => r.status).length;
  if (err) err.classList.toggle('show', answered > 0 && answered < rows.length);
  return { ok, bad, na, total: rows.length, answered };
}

/* ---- pack-wise readings ------------------------------------------------- */
function buildPackRows() {
  const box = $('#packRows');
  if (!box) return;
  if (!state.packs.length) {
    box.innerHTML = '<p class="empty">' + esc(t('No packs recorded yet.')) + '</p>';
  } else {
    box.innerHTML = state.packs.map((p, idx) =>
      '<div class="packrow" data-pack="' + idx + '">' +
        '<div class="pno">' + esc(t('Pack')) + ' ' + p.n + '</div>' +
        '<div class="f"><label>' + esc(t('Voltage (V)')) + '</label>' +
          '<input type="number" inputmode="decimal" step="any" data-pack-f="voltage" data-pi="' + idx + '" value="' + esc(p.voltage) + '"></div>' +
        '<div class="f"><label>' + esc(t('Temperature (°C)')) + '</label>' +
          '<input type="number" inputmode="decimal" step="any" data-pack-f="temperature" data-pi="' + idx + '" value="' + esc(p.temperature) + '"></div>' +
        '<div class="f"><label>' + esc(t('SOC (%)')) + '</label>' +
          '<input type="number" inputmode="decimal" step="any" min="0" max="100" data-pack-f="soc" data-pi="' + idx + '" value="' + esc(p.soc) + '"></div>' +
        '<div class="f"><label>' + esc(t('Active alarm')) + '</label>' +
          '<input type="text" data-pack-f="alarm" data-pi="' + idx + '" value="' + esc(p.alarm) + '" placeholder="' + esc(t('None')) + '"></div>' +
        '<div class="f"><label>' + esc(t('Status')) + '</label>' +
          '<select data-pack-f="status" data-pi="' + idx + '">' +
            '<option value=""></option>' +
            '<option value="OK"' + (p.status === 'OK' ? ' selected' : '') + '>' + esc(t('OK')) + '</option>' +
            '<option value="Not OK"' + (p.status === 'Not OK' ? ' selected' : '') + '>' + esc(t('Not OK')) + '</option>' +
          '</select></div>' +
        '<button type="button" class="packdel" data-pack-del="' + idx + '" title="' + esc(t('Remove this pack')) + '">&times;</button>' +
      '</div>').join('');
  }
  paintPackSummary();
}

function calcPacks() {
  const inspected = state.packs.filter(p => p.status).length;
  const healthy = state.packs.filter(p => p.status === 'OK').length;
  const withAlarm = state.packs.filter(p => (p.alarm || '').trim() &&
                                            (p.alarm || '').trim().toLowerCase() !== 'none').length;
  return { total: state.packs.length, inspected, healthy, withAlarm };
}

function paintPackSummary() {
  const el = $('#packSummary');
  if (!el) return;
  const c = calcPacks();
  el.textContent = c.total
    ? t('Packs') + ': ' + c.total + ' · ' + t('healthy') + ' ' + c.healthy +
      ' · ' + t('with alarms') + ' ' + c.withAlarm
    : '';
}

function addPack() {
  state.packs.push(blankPack(state.packs.length + 1));
  buildPackRows();
  refresh();
}

function removePack(idx) {
  state.packs.splice(idx, 1);
  state.packs.forEach((p, i) => { p.n = i + 1; });
  buildPackRows();
  refresh();
}

/* The counts the final summary asks for, worked out rather than typed. */
function paintBattSummary() {
  const box = $('#battSummary');
  if (!box) return;
  const p = calcPacks();
  const phys = calcInspections('physical'), safe = calcInspections('safety');
  const vdiff = num(state.fields.cellVdiff), vlim = num(state.fields.cellVdiffLimit);
  const tmax = num(state.fields.cellTmax), tlim = num(state.fields.cellTempLimit);
  const abnormalV = (vdiff != null && vlim != null && vlim > 0 && vdiff > vlim);
  const abnormalT = (tmax != null && tlim != null && tlim > 0 && tmax > tlim);
  const yn = v => v ? t('Yes') : t('No');
  const row = (k, v, bad) =>
    '<li class="' + (bad ? 'bad' : '') + '"><span>' + esc(k) + '</span><b>' + esc(String(v)) + '</b></li>';
  box.innerHTML =
    row(t('Total packs inspected'), p.inspected + ' / ' + p.total) +
    row(t('Total packs healthy'), p.healthy) +
    row(t('Total packs with alarms'), p.withAlarm, p.withAlarm > 0) +
    row(t('Abnormal cell voltage observed'), yn(abnormalV), abnormalV) +
    row(t('Abnormal temperature observed'), yn(abnormalT), abnormalT) +
    row(t('BMS alarm history checked'), yn(state.pmInspect.some(
        r => /fault log reviewed/i.test(r.item) && r.status === 'OK'))) +
    row(t('Physical inspection — Not OK'), phys.bad, phys.bad > 0) +
    row(t('Safety and protection — Not OK'), safe.bad, safe.bad > 0);
}

function buildTaskList() {
  const box = $('#taskList');
  if (!box) return;
  box.innerHTML = state.pmTasks.map(r => {
    if (r.type === 'group')
      return '<div class="taskgrp">' + esc(t(r.item)) + '</div>';
    return '<div class="taskrow" data-task="' + r.i + '">' +
      '<div class="tname">' + esc(t(r.item)) +
        (r.critical ? ' <span class="crit" title="' + esc(t('Essential task')) + '"></span>' : '') +
      '</div>' +
      '<div class="tbtns">' + TASK_STATES.map(s =>
        '<button type="button" class="tbtn ' + s.cls + '" data-i="' + r.i + '" data-v="' + s.v + '"' +
        ' aria-pressed="' + (r.status === s.v) + '">' + esc(t(s.label)) + '</button>').join('') +
      '</div>' +
    '</div>';
  }).join('');
  calcTasks();
}

function setTask(i, v) {
  const r = state.pmTasks.find(x => x.i === i);
  if (!r || r.type !== 'task') return;
  r.status = (r.status === v) ? '' : v;      // tapping the same answer clears it
  $$('[data-task="' + i + '"] .tbtn').forEach(b =>
    b.setAttribute('aria-pressed', String(b.dataset.v === r.status)));
  calcTasks();
  refresh();
}

const taskItems = () => state.pmTasks.filter(r => r.type === 'task');
const tasksAnswered = () => taskItems().filter(r => r.status).length;
const tasksDone = () => taskItems().filter(r => r.status === 'Done').length;
const tasksNotDone = () => taskItems().filter(r => r.status === 'Not Done');
const tasksNa = () => taskItems().filter(r => r.status === 'Not Applicable').length;

function calcTasks() {
  const items = taskItems(), done = tasksDone(), notDone = tasksNotDone().length, na = tasksNa();
  const applicable = items.length - na;
  const pct = applicable > 0 ? Math.round(done / applicable * 100) : 0;
  const set = (id, v) => { const el = $(id); if (el) el.textContent = v; };
  set('#tileTaskDone', done);
  set('#tileTaskNot', notDone);
  set('#tileTaskNa', na);
  set('#tileTaskPct', pct + '%');
  const err = $('#err-pmTasks');
  if (err) err.classList.toggle('show', tasksAnswered() < items.length && tasksAnswered() > 0);
  return { done, notDone, na, pct, total: items.length, answered: tasksAnswered() };
}

function markAllTasks(v) {
  taskItems().forEach(r => { r.status = v; });
  buildTaskList();
  refresh();
}

function buildLoadTable() {
  $('#loadBody').innerHTML = state.loadRows.map(r => {
    if (r.type === 'group')
      return '<tr class="grp"><td colspan="8">' + esc(r.item) + '</td></tr>';
    const crit = r.critical === 'Yes'
      ? '<span class="chip y">Critical</span>' : '<span class="chip n">Non-critical</span>';
    return '<tr data-row="' + r.i + '">' +
      '<td data-eq="1" data-l="' + esc(t('Equipment')) + '">' + esc(r.item) + (r.critical === 'Yes' ? ' <span class="chip y chip-inline">Critical</span>' : '') + '</td>' +
      '<td data-l="' + esc(t('Count')) + '"><input type="number" inputmode="numeric" min="0" step="1" data-load="count" data-i="' + r.i + '"></td>' +
      '<td data-l="' + esc(t('Watts')) + '"><input type="number" inputmode="decimal" min="0" step="any" data-load="watts" data-i="' + r.i + '"></td>' +
      '<td data-l="' + esc(t('Count on UPS')) + '"><input type="number" inputmode="numeric" min="0" step="1" data-load="upsCount" data-i="' + r.i + '"></td>' +
      '<td class="calc" data-l="' + esc(t('Load (W)')) + '" data-out="total-' + r.i + '">0</td>' +
      '<td class="calc" data-l="' + esc(t('Load on UPS (W)')) + '" data-out="ups-' + r.i + '">0</td>' +
      '<td data-hide="1">' + crit + '</td>' +
      '<td data-l="' + esc(t('Remarks')) + '">' + esc(r.remarks || '—') + '</td>' +
    '</tr>';
  }).join('');

  $$('[data-load]').forEach(inp => {
    const row = state.loadRows.find(r => r.i === +inp.dataset.i);
    inp.value = row ? (row[inp.dataset.load] || '') : '';
    inp.addEventListener('input', () => {
      const r = state.loadRows.find(x => x.i === +inp.dataset.i);
      if (r) { r[inp.dataset.load] = inp.value; calcLoad(); refresh(); }
    });
  });
  calcLoad();
}

function loadErrors() {
  if (state.loadNA) return [];
  const errs = [];
  state.loadRows.forEach(r => {
    if (r.type !== 'item') return;
    const c = num(r.count), w = num(r.watts), u = num(r.upsCount);
    if (c !== null && c < 0) errs.push({ i:r.i, f:'count' });
    if (w !== null && w < 0) errs.push({ i:r.i, f:'watts' });
    if (u !== null && u < 0) errs.push({ i:r.i, f:'upsCount' });
    if (u !== null && u > 0 && (c === null || u > c)) errs.push({ i:r.i, f:'upsCount' });
  });
  return errs;
}

function calcLoad() {
  let sumW = 0, sumUps = 0, sumCrit = 0;
  state.loadRows.forEach(r => {
    if (r.type !== 'item') return;
    const c = num(r.count) || 0, w = num(r.watts) || 0, u = num(r.upsCount) || 0;
    const t = c * w, tu = u * w;
    sumW += t; sumUps += tu;
    if (r.critical === 'Yes') sumCrit += tu;
    const a = $('[data-out="total-' + r.i + '"]'), b = $('[data-out="ups-' + r.i + '"]');
    if (a) a.textContent = inr(t);
    if (b) b.textContent = inr(tu);
  });
  $('#sumLoadW').textContent  = inr(sumW);
  $('#sumUpsW').textContent   = inr(sumUps);
  $('#sumLoadKW').textContent = (sumW/1000).toFixed(3);
  $('#sumUpsKW').textContent  = (sumUps/1000).toFixed(3);
  $('#tileLoad').textContent  = inr(sumW) + ' W · ' + (sumW/1000).toFixed(3) + ' kW';
  $('#tileUps').textContent   = inr(sumUps) + ' W · ' + (sumUps/1000).toFixed(3) + ' kW';
  $('#tileCrit').textContent  = inr(sumCrit) + ' W · ' + (sumCrit/1000).toFixed(3) + ' kW';
  paintLoadVerdict(sumUps);

  $$('[data-load]').forEach(el => el.classList.remove('invalid'));
  const errs = loadErrors();
  errs.forEach(e => {
    const el = $('[data-load="' + e.f + '"][data-i="' + e.i + '"]');
    if (el) el.classList.add('invalid');
  });
  $('#err-load').classList.toggle('show', errs.length > 0);
  return { sumW, sumUps, sumCrit, errs };
}

/* How hard the installed UPS is being worked. Above 80% of nameplate is
   where an existing site starts to need a capacity conversation. */
function paintLoadVerdict(sumUps) {
  const box = $('#loadVerdict');
  if (!box) return;
  const cap = state.site ? parseCapacity(state.site.upsCapacity) : null;
  if (!cap || !sumUps) { box.innerHTML = ''; return; }
  // kVA to kW at the 0.9 power factor these units are rated on.
  const capKW = cap.kva * 0.9;
  const pct = Math.round((sumUps / 1000) / capKW * 100);
  const cls = pct >= 90 ? 'bad' : pct >= 80 ? 'warn' : 'ok';
  const word = pct >= 90 ? 'UPS is loaded beyond its comfortable range'
             : pct >= 80 ? 'UPS is approaching its rated capacity'
             : 'Load is within the rated capacity';
  box.innerHTML = '<span class="tag ' + cls + '">' + pct + '% ' + esc(t('of rated capacity')) +
    '</span> <span class="hint" style="margin:0">' + esc(t(word)) + ' · ' +
    capKW.toFixed(1) + ' kW ' + esc(t('usable')) + '</span>';
}

const loadRowsFilled = () =>
  state.loadRows.filter(r => r.type === 'item' && (num(r.count) || 0) > 0 && (num(r.watts) || 0) > 0).length;

function applyLoadNA() {
  const na = state.loadNA;
  $('#loadNotAvailable').checked = na;
  $('#loadWrap').style.display = na ? 'none' : '';
  $('#loadNAnote').style.display = na ? 'block' : 'none';
}

/* What "clear this page" empties, per step. Radio group names, input ids,
   photo buckets and the two specials (site selection, load table). */
const CLEARABLE = {
  visit:   { radios:[],
             inputs:['contactName','contactPhone'],
             photos:['site'], site:true, gps:true },
  ups:     { radios:['upsMode','alarmPresent'],
             inputs:['upsMake','upsModel','upsSerial','upsCommDate','outVoltR','outVoltY','outVoltB',
                     'outFreq','loadPctR','loadPctY','loadPctB','alarmText'],
             photos:['ups'] },
  battery: { radios:['battType'],
             inputs:['battMake','battModel','battAh','battQty','battConfig','battNominalV',
                     'battBankAh','battBankKwh','bmsVersion','battInstallDate'],
             inspect:'physical', photos:['battery'] },
  bms:     { radios:['bmsOk','bmsAlarm','cellBalance','packComms','backupTested'],
             inputs:['battBankV','battChargeA','battDischargeA','battSoc','battSoh',
                     'cellVmax','cellVmin','cellVdiff','cellVdiffLimit','cellTempLimit',
                     'cellTmax','cellTmin','battTemp','ambientTemp','bmsAlarmText','backupActual'],
             inspect:'safety', packs:true, photos:['bms'] },
  pmwork:  { tasks:true, photos:['pmwork'] },
  safety:  { radios:['branchFloor','ventilation','acAvailable','acWorking','waterLeakage',
                     'fireExtinguisher','fireValid','housekeeping'],
             inputs:['branchFloorOther'],
             photos:['safety'] },
  power:   { radios:['earthAvailable'],
             inputs:['voltR','voltY','voltB','load1','load2','load3','earthVoltage'] },
  wire:    { radios:['inMccbType','outMccbType'],
             inputs:['inCableSize','outCableSize','earthCableSize','inMccbRating','outMccbRating'],
             photos:['wire'] },
  load:    { load:true },
  review:  { radios:['upsStatus','spareRequired'],
             inputs:['spareDetails','remarkEngineer','remarkCustomer'] }
};

function clearSection(stepId) {
  const c = CLEARABLE[stepId];
  if (!c) return;

  (c.radios || []).forEach(g => {
    $$('input[name="' + g + '"]').forEach(r => { r.checked = false; });
    state.fields[g] = '';
  });
  (c.inputs || []).forEach(id => {
    const el = document.getElementById(id);
    if (el) { el.value = ''; el.classList.remove('invalid'); }
    state.fields[id] = '';
  });
  (c.photos || []).forEach(k => { state.photos[k] = []; renderPhotos(k); });

  if (c.site) { state.site = null; $('#siteSearch').value = ''; $('#siteBlock').style.display = 'none'; }
  if (c.gps)  { state.gps = null; paintGps(); }
  if (c.load) {
    state.loadNA = false;
    state.loadRows = blankLoadRows();
    applyLoadNA();
    buildLoadTable();
  }
  if (c.tasks) { state.pmTasks = blankPmTasks(); buildTaskList(); }
  if (c.inspect) {
    state.pmInspect.filter(r => r.group === c.inspect).forEach(r => { r.status = ''; r.remark = ''; });
    buildInspectionList(c.inspect, c.inspect === 'physical' ? '#physicalList' : '#safetyList');
  }
  if (c.packs) { state.packs = []; buildPackRows(); }

  $$('#sec-' + stepId + ' .err').forEach(e => e.classList.remove('show'));
  applyConditionals();
  calcLoad();
  refresh();
  toast(t('This page has been cleared.'));
}

function buildClearButtons() {
  $$('.sec').forEach(sec => {
    const id = sec.dataset.sec;
    if (!CLEARABLE[id] || $('.clearcard', sec)) return;
    const card = document.createElement('div');
    card.className = 'card clearcard';
    card.innerHTML = '<div class="cbody clearrow">' +
      '<span class="hint" style="margin:0" data-i18n="Wrong site or wrong readings? Empty this page and start it again.">' +
        'Wrong site or wrong readings? Empty this page and start it again.</span>' +
      '<button type="button" class="clearbtn" data-clear="' + id + '" data-i18n="Clear this page">Clear this page</button>' +
      '</div>';
    sec.appendChild(card);
  });
}

/* ============================================================
   5. Field plumbing
   ============================================================ */
function fieldValue(id) {
  if (RADIO_GROUPS.includes(id)) {
    const el = document.querySelector('input[name="' + id + '"]:checked');
    return el ? el.value : '';
  }
  if (id === 'site') return state.site ? state.site.siteCode : '';
  if (id === 'gps')  return state.gps ? 'captured' : '';
  const el = document.getElementById(id);
  return el ? el.value.trim() : '';
}

function bindFields() {
  $$('[data-save]').forEach(el => {
    el.addEventListener(el.tagName === 'SELECT' ? 'change' : 'input', () => {
      state.fields[el.id] = el.value; refresh();
    });
  });
  RADIO_GROUPS.forEach(g => {
    $$('input[name="' + g + '"]').forEach(r => {
      r.addEventListener('change', () => { state.fields[g] = r.value; applyConditionals(); refresh(); });
    });
  });
  on('#loadNotAvailable', 'change', () => {
    state.loadNA = $('#loadNotAvailable').checked;
    applyLoadNA(); calcLoad(); refresh();
  });
}

/* Unlike the new-site survey, a PM visit is always to a live installation,
   so the power readings are always taken. */
const powerApplies = () => true;

/* A reading well above a couple of volts neutral-to-earth points at a bad
   earth pit, which matters more on an installed UPS than on a new site. */
function paintEarthVerdict() {
  const box = $('#earthVerdict');
  if (!box) return;
  const v = num(state.fields.earthVoltage);
  if (fieldValue('earthAvailable') !== 'Yes' || v == null) { box.innerHTML = ''; return; }
  const bad = v > CONFIG.earthVoltageMax;
  box.innerHTML = '<span class="tag ' + (bad ? 'bad' : 'ok') + '">' +
    esc(t(bad ? 'Above ' + CONFIG.earthVoltageMax + ' V — earth pit needs attention'
               : 'Within limit')) + '</span>';
}

function applyConditionals() {
  const other = fieldValue('branchFloor') === 'Other';
  $('#branchFloorOtherWrap').style.display = other ? 'block' : 'none';
  if (!other) { $('#branchFloorOther').value = ''; state.fields.branchFloorOther = ''; }

  // Alarm text only matters when there is an alarm.
  const alarm = fieldValue('alarmPresent') === 'Yes';
  $('#alarmTextWrap').style.display = alarm ? 'block' : 'none';
  if (!alarm) { $('#alarmText').value = ''; state.fields.alarmText = ''; }

  // Cell-level readings and the BMS only exist on a lithium bank. For VRLA
  // the checklist says to fill the voltage and current lines and mark the
  // rest Not applicable, so those blocks are hidden rather than left blank
  // for the engineer to puzzle over.
  const lithium = /^Li-ion/.test(fieldValue('battType') || '');
  const cw = $('#cellWrap'), bw = $('#bmsWrap');
  if (cw) cw.style.display = lithium ? 'block' : 'none';
  if (bw) bw.style.display = lithium ? 'block' : 'none';
  if (!lithium) {
    ['bmsOk','bmsAlarm','cellBalance','packComms'].forEach(n => {
      $$('input[name="' + n + '"]').forEach(r => { r.checked = false; });
      state.fields[n] = '';
    });
    ['cellVmax','cellVmin','cellVdiff','cellVdiffLimit','cellTempLimit','bmsAlarmText']
      .forEach(id => { const el = $('#' + id); if (el) el.value = ''; state.fields[id] = ''; });
  }

  // The BMS alarm list only matters when an alarm is active.
  const bmsAlarmActive = fieldValue('bmsAlarm') === 'Active';
  const bat = $('#bmsAlarmTextWrap');
  if (bat) bat.style.display = (lithium && bmsAlarmActive) ? 'block' : 'none';
  if (!bmsAlarmActive) { const e = $('#bmsAlarmText'); if (e) e.value = ''; state.fields.bmsAlarmText = ''; }

  paintCellSpread();
  paintBankKwh();

  // Backup figures only when a test was actually run.
  const tested = fieldValue('backupTested') === 'Yes';
  $('#backupWrap').style.display = tested ? 'block' : 'none';
  if (!tested) { $('#backupActual').value = ''; state.fields.backupActual = ''; }
  paintRatedBackup();

  // Spare details only when a spare is needed.
  const spare = fieldValue('spareRequired') === 'Yes';
  $('#spareWrap').style.display = spare ? 'block' : 'none';
  if (!spare) { $('#spareDetails').value = ''; state.fields.spareDetails = ''; }

  const ev = $('#earthVoltage');
  if (fieldValue('earthAvailable') === 'No') {
    ev.value = ''; state.fields.earthVoltage = '';
    ev.disabled = true; ev.placeholder = 'Not applicable';
    $('#earthNote').style.display = 'block';
  } else {
    ev.disabled = false; ev.placeholder = '';
    $('#earthNote').style.display = 'none';
  }
  paintEarthVerdict();
}


/* ============================================================
   6. Recommendation + comparison
   ============================================================ */
const kv = (k, v) => '<div class="kv"><span>' + esc(k) + '</span><b>' + esc(v) + '</b></div>';

function renderReco() {
  const box = $('#recoBox');
  if (!state.site) {
    box.innerHTML = '<div class="reco none"><header>' + esc(t('No site selected')) + '</header>' +
      '<div class="body" style="padding:13px">' + esc(t('Select a site in step 1 to load the engineering recommendation.')) + '</div></div>';
    return null;
  }
  const rec = findRecommendation(state.site.upsCapacity);
  if (!rec) {
    box.innerHTML = '<div class="reco none"><header>' + esc(t('Manual engineering review required')) + '</header>' +
      '<div class="body" style="padding:13px">The Line Diagram master has no row for <b>' + esc(state.site.upsCapacity) +
      '</b>. No wire or MCCB recommendation has been generated for this site.</div>' +
      '<footer>' + esc(t('Recommendation source: Line Diagram Master')) + '</footer></div>';
    return null;
  }
  box.innerHTML =
    '<div class="reco"><header>' + esc(t('Recommendation')) + ' — ' + esc(rec.requirement) + '</header><div class="body">' +
      kv(t('Input wire'), rec.inputWire + ' Sq mm') +
      kv(t('Input MCB/MCCB'), rec.inputMccb + ' A') +
      kv(t('Output wire'), rec.outputWire + ' Sq mm') +
      kv(t('Output MCB/MCCB'), rec.outputMccb + ' A') +
      kv(t('Earthing wire'), rec.earthingWire + ' Sq mm') +
    '</div><footer>' + esc(t('Recommendation source: Line Diagram Master · matched on UPS capacity')) + ' ' +
      esc(state.site.upsCapacity) + '</footer></div>';
  return rec;
}

function compareRows() {
  const rec = state.site ? findRecommendation(state.site.upsCapacity) : null;
  /* These are existing installations, so the cable and the MCCB are already
     there. The engineer records what is actually fitted and it is compared
     against the Line Diagram recommendation for the site's UPS capacity. */
  const spec = [
    { label:'Input cable',    actual:'inCableSize',    rec:'inputWire',    unit:'Sq mm', kind:'cable' },
    { label:'Input MCCB',     actual:'inMccbRating',   rec:'inputMccb',    unit:'A',     kind:'breaker' },
    { label:'Output cable',   actual:'outCableSize',   rec:'outputWire',   unit:'Sq mm', kind:'cable' },
    { label:'Output MCCB',    actual:'outMccbRating',  rec:'outputMccb',   unit:'A',     kind:'breaker' },
    { label:'Earthing cable', actual:'earthCableSize', rec:'earthingWire', unit:'Sq mm', kind:'cable' },
    // The Line Diagram master carries no DC side, so these two are recorded
    // and shown but have nothing to compare against until it does.
    { label:'Battery DC cable',            actual:'battDcCableSize', rec:null, unit:'Sq mm', kind:'cable' },
    { label:'Battery DC breaker / isolator', actual:'battDcBreaker', rec:null, unit:'A',     kind:'breaker' }
  ];

  return spec.map(s => {
    const actualRaw = fieldValue(s.actual);
    const actualTxt = actualRaw ? actualRaw + ' ' + s.unit : 'Not recorded';

    const hasRec = !!(rec && s.rec);
    const recRaw = hasRec ? rec[s.rec] : '';
    const recTxt = hasRec ? recRaw + ' ' + s.unit : 'No reference figure';

    let status, cls;
    if (!s.rec)                      { status = actualRaw ? 'Recorded' : 'Not recorded'; cls = 'na'; }
    else if (!rec)                   { status = 'Manual engineering review required'; cls = 'warn'; }
    else if (isRange(recRaw))        { status = 'Manual engineering review required'; cls = 'warn'; }
    else if (!actualRaw)             { status = 'Not recorded'; cls = 'na'; }
    else {
      const a = num(actualRaw), r = num(recRaw);
      if (a === null || r === null)  { status = 'Manual engineering review required'; cls = 'warn'; }
      /* A cable bigger than the recommendation is fine — it simply carries
         the current more easily. A breaker bigger than the recommendation is
         not: it may let the cable overheat before it trips, so it is flagged
         for review rather than passed. */
      else if (a < r)                            { status = '⚠ Undersized'; cls = 'bad'; }
      else if (s.kind === 'breaker' && a > r)    { status = '⚠ Oversized — review'; cls = 'warn'; }
      else                                       { status = '✓ OK'; cls = 'ok'; }
    }
    return { label:s.label, actual:actualTxt, recommended:recTxt, status, cls };
  });
}

function renderCompare() {
  $('#cmpBody').innerHTML = compareRows().map(r =>
    '<tr><td>' + esc(t(r.label)) + '</td>' +
    '<td class="num" data-l="' + esc(t('Actual at site')) + '">' + esc(t(r.actual)) + '</td>' +
    '<td class="num" data-l="' + esc(t('Recommended')) + '">' + esc(t(r.recommended)) + '</td>' +
    '<td data-l="' + esc(t('Status')) + '"><span class="tag ' + r.cls + '">' + esc(t(r.status)) + '</span></td></tr>').join('');
}

/* ============================================================
   7. Site issues
   ============================================================ */
/* Everything the office should look at after this visit, drawn from the
   answers themselves rather than left to the engineer to remember. */
function buildIssues() {
  const out = [], f = id => fieldValue(id);

  // --- the UPS itself ---
  if (f('upsMode') === 'UPS Off / Not Working') out.push('UPS was off or not working at the time of the visit');
  if (f('upsMode') === 'Bypass Mode')           out.push('UPS was running on bypass');
  if (f('alarmPresent') === 'Yes')
    out.push('Alarm or fault on the UPS display' +
             (state.fields.alarmText ? ' — ' + state.fields.alarmText : ''));

  /* Load is read per phase, so the worst phase is the one worth flagging and
     a lopsided bank is itself a finding. */
  const lps = [['R', num(state.fields.loadPctR)], ['Y', num(state.fields.loadPctY)],
               ['B', num(state.fields.loadPctB)]].filter(x => x[1] != null);
  if (lps.length) {
    const worst = lps.reduce((m, x) => x[1] > m[1] ? x : m);
    if (worst[1] >= 90)      out.push('UPS loaded at ' + worst[1] + '% on ' + worst[0] + ' phase');
    else if (worst[1] >= 80) out.push('UPS loaded at ' + worst[1] + '% on ' + worst[0] +
                                      ' phase — approaching rated capacity');
    if (lps.length === 3) {
      const lo = lps.reduce((m, x) => x[1] < m[1] ? x : m);
      if (worst[1] - lo[1] >= 20)
        out.push('Load unbalanced across phases — ' + lps.map(x => x[0] + ' ' + x[1] + '%').join(', '));
    }
  }

  // --- battery inspection: every Not OK line is a finding in its own right ---
  state.pmInspect.filter(r => r.status === 'Not OK').forEach(r => {
    out.push(r.item + (r.remark.trim() ? ' — ' + r.remark.trim() : ''));
  });

  // --- battery electrical and BMS ---
  if (f('bmsOk') === 'Fail')     out.push('BMS communication failure');
  if (f('bmsAlarm') === 'Active')
    out.push('Active BMS alarm' +
             (state.fields.bmsAlarmText ? ' — ' + state.fields.bmsAlarmText : ''));
  if (f('cellBalance') === 'Fault') out.push('Cell voltage balancing reported a fault');
  if (f('packComms') === 'Fail')    out.push('Battery pack communication failure');

  const vdiff = num(state.fields.cellVdiff), vlim = num(state.fields.cellVdiffLimit);
  if (vdiff != null && vlim != null && vlim > 0 && vdiff > vlim)
    out.push('Cell voltage difference ' + vdiff + ' mV — above the OEM limit of ' + vlim + ' mV');
  const tmax = num(state.fields.cellTmax), tlim = num(state.fields.cellTempLimit);
  if (tmax != null && tlim != null && tlim > 0 && tmax > tlim)
    out.push('Maximum cell temperature ' + tmax + ' °C — above the OEM limit of ' + tlim + ' °C');

  const soh = num(state.fields.battSoh);
  if (soh != null && soh > 0 && soh < 80) out.push('Battery state of health at ' + soh + '%');

  // --- pack-wise ---
  state.packs.forEach(p => {
    const al = (p.alarm || '').trim();
    if (al && al.toLowerCase() !== 'none') out.push('Pack ' + p.n + ' active alarm — ' + al);
    if (p.status === 'Not OK') out.push('Pack ' + p.n + ' marked Not OK');
  });

  if (f('backupTested') === 'No')   out.push('Backup / discharge test was not carried out');
  const rated = ratedBackupMinutes(), actual = num(state.fields.backupActual);
  if (rated && actual != null && actual > 0 && actual < rated * 0.8)
    out.push('Backup achieved ' + actual + ' min against ' + rated + ' min rated');
  if (f('battStatus') === 'Critical') out.push('Engineer marked the battery bank as critical');

  // --- maintenance work not completed ---
  tasksNotDone().forEach(r => {
    out.push((r.critical ? 'Essential activity not carried out' : 'Activity not carried out') + ' — ' + r.item);
  });

  // --- room and safety ---
  if (f('waterLeakage') === 'Yes')          out.push('Water leakage observed at UPS room');
  if (f('fireExtinguisher') === 'No')       out.push('Fire extinguisher not available at UPS room');
  if (f('fireValid') === 'Expired')         out.push('Fire extinguisher refill date has expired');
  if (f('ventilation') === 'Poor')          out.push('Poor ventilation at UPS room');
  if (f('acAvailable') === 'Not Available') out.push('AC not available at UPS room');
  if (f('acWorking') === 'Not Working')     out.push('AC at UPS room is not working');
  if (f('housekeeping') === 'Dusty')     out.push('UPS room is dusty');
  if (f('housekeeping') === 'Cluttered') out.push('UPS room is cluttered');

  // --- electrical ---
  if (f('earthAvailable') === 'No') out.push('Earthing not available');
  const ev = num(state.fields.earthVoltage);
  if (f('earthAvailable') === 'Yes' && ev != null && ev > CONFIG.earthVoltageMax)
    out.push('Neutral to earth voltage ' + ev + ' V — above ' + CONFIG.earthVoltageMax + ' V');

  compareRows().forEach(r => {
    if (r.status === '⚠ Undersized')
      out.push(r.label + ' — undersized against the Line Diagram recommendation');
    if (r.status === '⚠ Oversized — review')
      out.push(r.label + ' — rated above the recommendation, so it may not protect the cable');
    if (r.status === 'Manual engineering review required')
      out.push(r.label + ' — manual engineering review required');
  });

  if (state.loadNA) out.push('Load calculation details not available at the centre');
  if (f('spareRequired') === 'Yes')
    out.push('Spare required' + (state.fields.spareDetails ? ' — ' + state.fields.spareDetails : ''));
  if (f('upsStatus') === 'Critical') out.push('Engineer marked the UPS system as critical');
  return out;
}

function renderIssues() {
  const list = buildIssues(), ul = $('#issueList');
  ul.classList.toggle('clear', list.length === 0);
  ul.innerHTML = list.length
    ? list.map(x => '<li><b>⚠</b><span>' + esc(t(x)) + '</span></li>').join('')
    : '<li><b>✓</b><span>' + esc(t('No issues raised from the answers recorded so far.')) + '</span></li>';
}

/* ============================================================
   8. Steps, completion and validation
   ============================================================ */
const stepVisible = () => true;
const visibleSteps = () => STEPS.filter(s => stepVisible(s.id));

function itemDone(key) {
  if (key === 'loadRows') return state.loadNA || (loadRowsFilled() > 0 && loadErrors().length === 0);
  if (key === 'pmTasks') return tasksAnswered() === taskItems().length;
  if (key === 'inspPhysical' || key === 'inspSafety') {
    const g = key === 'inspPhysical' ? 'physical' : 'safety';
    const rows = inspectionRows(g);
    // A "Not OK" with no remark is not a finished answer — the office cannot
    // act on a flag with no description.
    return rows.every(r => r.status && (r.status !== 'Not OK' || r.remark.trim()));
  }
  if (key.indexOf('photo:') === 0) {
    const k = key.slice(6);
    return state.photos[k].length >= (CONFIG.requiredPhotos[k] || 0);
  }
  return !!fieldValue(key);
}

function sectionStatus(stepId) {
  if (stepId === 'review') {
    const done = visibleSteps().filter(s => s.id !== 'review')
      .every(s => sectionStatus(s.id).state === 'done');
    return { state: done ? 'done' : 'todo', done: done ? 1 : 0, total: 1, missing: [] };
  }
  const keys = MANDATORY[stepId] || [];
  const missing = keys.filter(k => !itemDone(k));
  const done = keys.length - missing.length;
  let st = 'todo';
  if (keys.length && !missing.length) st = 'done';
  else if (done > 0) st = 'warn';
  return { state: st, done, total: keys.length, missing };
}

function completionPct() {
  let done = 0, total = 0;
  visibleSteps().forEach(s => {
    if (s.id === 'review') return;
    const r = sectionStatus(s.id);
    done += r.done; total += r.total;
  });
  return total ? Math.round(done / total * 100) : 0;
}

function renderTracker() {
  const marks = { done:['✓','done'], warn:['⚠','warn'], todo:['○','todo'] };
  $('#tracker').innerHTML = visibleSteps().map(s => {
    const r = sectionStatus(s.id), m = marks[r.state];
    const miss = r.missing.map(k => t(LABELS[k] || k)).join(', ');
    return '<li><span class="mark ' + m[1] + '">' + m[0] + '</span>' +
      '<span>' + esc(t(SECTION_TITLE[s.id])) + '</span>' +
      '<span class="miss">' + esc(r.state === 'done' ? t('Complete') : (miss || t('Not started'))) + '</span></li>';
  }).join('');
  const pct = completionPct();
  $('#pctBig').textContent = pct + '%';
  $('#hdrProgress').style.width = pct + '%';
}

function renderPhotoSummary() {
  const el = $('#photoSummary');
  if (!el) return;
  el.innerHTML = PHOTO_SECTIONS.map(([k, label]) => {
    const n = state.photos[k].length, min = CONFIG.requiredPhotos[k] || 0;
    const ok = n >= min;
    return '<li><span class="mark ' + (ok ? 'done' : 'warn') + '">' + (ok ? '✓' : '⚠') + '</span>' +
      '<span>' + esc(t(label)) + '</span>' +
      '<span class="miss">' + n + (min ? ' / ' + min : '') + '</span></li>';
  }).join('');
}

function validateSection(stepId, showErrors, doScroll) {
  if (doScroll === undefined) doScroll = true;
  if (!stepVisible(stepId)) return true;
  const keys = MANDATORY[stepId] || [];
  let firstBad = null, ok = true;

  keys.forEach(k => {
    const good = itemDone(k);
    if (!good) ok = false;
    if (!showErrors) return;

    if (k === 'pmTasks') {
      const bad = !good;
      const e = $('#err-pmTasks');
      if (e) e.classList.toggle('show', bad);
      if (bad && !firstBad) firstBad = $('#taskList');
      return;
    }
    if (k === 'loadRows') {
      const bad = !good;
      $('#err-load').classList.toggle('show', bad && !state.loadNA);
      if (bad && !firstBad) firstBad = $('#sec-load .card');
      return;
    }
    if (k.indexOf('photo:') === 0) {
      const box = $('#err-photo-' + k.slice(6));
      if (!box) return;
      box.classList.toggle('show', !good);
      if (!good && !firstBad) firstBad = box.closest('.photos');
      return;
    }
    const errEl = $('#err-' + k);
    if (errEl) errEl.classList.toggle('show', !good);
    const input = document.getElementById(k);
    if (input && input.tagName === 'INPUT') input.classList.toggle('invalid', !good);
    if (!good && !firstBad) firstBad = errEl ? (errEl.closest('.f') || errEl.closest('.card')) : input;
  });

  if (stepId === 'load' && loadErrors().length) ok = false;

  if (showErrors && doScroll && firstBad) {
    firstBad.scrollIntoView({ behavior:'smooth', block:'center' });
    const focusable = firstBad.querySelector('input:not([type=hidden]),select,textarea');
    if (focusable) setTimeout(() => focusable.focus({ preventScroll:true }), 320);
  }
  return ok;
}

function allValid(showErrors) {
  const bad = visibleSteps().find(s => !validateSection(s.id, false));
  if (bad && showErrors) { gotoStep(bad.id); validateSection(bad.id, true); }
  return !bad;
}

/* ============================================================
   9. Navigation
   ============================================================ */
function buildStepper() {
  const vis = visibleSteps();
  $('#stepper').innerHTML = vis.map((s, i) =>
    '<button type="button" class="step" data-goto="' + s.id + '">' +
    '<span class="n">' + (i+1) + '</span>' + esc(t(s.label)) + '</button>').join('');
}

function gotoStep(id) {
  if (!stepVisible(id)) id = 'visit';
  state.step = id;
  $$('.sec').forEach(sec => sec.classList.toggle('active', sec.dataset.sec === id));
  window.scrollTo({ top: 0, behavior: 'smooth' });
  refresh();
}

function moveStep(delta) {
  const vis = visibleSteps();
  const i = vis.findIndex(s => s.id === state.step);
  const next = vis[Math.min(Math.max(0, i + delta), vis.length - 1)];
  if (next) gotoStep(next.id);
}

function paintStepper() {
  const vis = visibleSteps();
  if ($$('.step').length !== vis.length ||
      $$('.step').some((b, i) => b.dataset.goto !== vis[i].id)) buildStepper();

  $$('.step').forEach((b, i) => {
    const r = sectionStatus(vis[i].id);
    b.setAttribute('aria-current', String(vis[i].id === state.step));
    b.classList.toggle('done', r.state === 'done');
    b.classList.toggle('warn', r.state === 'warn');
  });
  const i = vis.findIndex(s => s.id === state.step);
  $('#btnPrev').disabled = i <= 0;
  const last = i === vis.length - 1;
  $('#btnNext').style.display   = last ? 'none' : '';
  $('#btnSubmit').style.display = last ? '' : 'none';
  $('#btnSubmit').disabled = state.submitted;
}

/* ============================================================
   10. Survey ID and drafts
   ============================================================ */
function seqMap() { try { return JSON.parse(LS.getItem(CONFIG.seqKey) || '{}'); } catch (e) { return {}; } }

function buildSurveyId(commit) {
  if (!state.site) return '';
  const d = (state.fields.surveyDate || todayISO()).replace(/-/g,'');
  const base = d + '-' + state.site.siteCode;
  const map = seqMap();
  const next = (map[base] || 0) + 1;
  if (commit) { map[base] = next; try { LS.setItem(CONFIG.seqKey, JSON.stringify(map)); } catch (e) {} }
  return 'PM-' + d + '-' + state.site.siteCode + '-' + pad(next, 3);
}

function paintHeader() {
  if (!state.submitted && !state.editingId) state.surveyId = buildSurveyId(false);
  $('#hdrSurveyId').textContent = state.surveyId || t('PM ID pending');
  const p = $('#hdrStatus');
  p.textContent = t(state.submitted ? 'Submitted' : 'Draft');
  p.classList.toggle('submitted', state.submitted);
}

function snapshot() {
  return {
    draftId: state.draftId, surveyId: state.surveyId, submitted: state.submitted,
    submittedAt: state.submittedAt, startedAt: state.startedAt,
    step: state.step, savedAt: new Date().toISOString(),
    siteCode: state.site ? state.site.siteCode : null,
    userId: state.user ? state.user.userId : null,
    gps: state.gps, loadNA: state.loadNA, loadRows: state.loadRows,
    pmTasks: state.pmTasks,
    pmInspect: state.pmInspect,
    packs: state.packs,
    fields: state.fields, photos: state.photos
  };
}

let saveTimer, saveEnabled = false;
function queueSave() { if (!saveEnabled) return; clearTimeout(saveTimer); saveTimer = setTimeout(saveDraft, 700); }

function saveDraft(quiet) {
  if (state.submitted) return true;
  saveEnabled = true;
  if (!state.draftId) state.draftId = 'DR-' + Date.now().toString(36).toUpperCase();
  try {
    LS.setItem(CONFIG.draftKey, JSON.stringify(snapshot()));
    if (!quiet) toast(t('Draft saved on this device.'));
    return true;
  } catch (e) {
    try {
      const lean = snapshot();
      lean.photos = { site:[], ups:[], battery:[], pmwork:[], safety:[], wire:[] };
      lean.photosDropped = true;
      LS.setItem(CONFIG.draftKey, JSON.stringify(lean));
      toast(t('Draft saved without photographs — device storage is full.'));
    } catch (e2) { toast(t('Draft could not be saved. Device storage is full.')); }
    return false;
  }
}

function loadDraftObject() {
  try { return JSON.parse(LS.getItem(CONFIG.draftKey) || 'null'); } catch (e) { return null; }
}

function applyDraft(d) {
  state.draftId = d.draftId || null;
  state.surveyId = d.surveyId || '';
  state.submitted = !!d.submitted;
  state.submittedAt = d.submittedAt || null;
  state.startedAt = d.startedAt || null;
  state.gps = d.gps || null;
  state.loadNA = !!d.loadNA;
  state.fields = d.fields || {};
  if (Array.isArray(d.loadRows) && d.loadRows.length === LOAD_MASTER.length) state.loadRows = d.loadRows;
  if (Array.isArray(d.pmTasks) && d.pmTasks.length === PM_TASK_MASTER.length) state.pmTasks = d.pmTasks;
  // Inspections and packs only restore when the master still matches, so a
  // record written against an older checklist does not load into the wrong rows.
  if (Array.isArray(d.pmInspect) && d.pmInspect.length === PM_INSPECTION_ITEMS.length)
    state.pmInspect = d.pmInspect;
  if (Array.isArray(d.packs)) state.packs = d.packs;
  if (d.photos) Object.keys(state.photos).forEach(k => { state.photos[k] = d.photos[k] || []; });
  if (d.siteCode) { const s = SITE_MASTER.find(x => x.siteCode === d.siteCode); if (s) state.site = s; }

  Object.entries(state.fields).forEach(([k, v]) => {
    if (RADIO_GROUPS.includes(k)) {
      const r = document.querySelector('input[name="' + k + '"][value="' + CSS.escape(v) + '"]');
      if (r) r.checked = true;
    } else {
      const el = document.getElementById(k);
      if (el) el.value = v;
    }
  });
  state.loadRows.forEach(r => {
    if (r.type !== 'item') return;
    ['count','watts','upsCount'].forEach(f => {
      const el = $('[data-load="' + f + '"][data-i="' + r.i + '"]');
      if (el) el.value = r[f] || '';
    });
  });
  if (state.site) { $('#siteSearch').value = state.site.siteCode + ' · ' + state.site.siteName; paintSite(); }
  // A resumed draft carries its own copy of the fields. Re-stamp so the survey
  // belongs to whoever is signed in now — unless this is an edit, where the
  // original engineer stays on the record.
  if (!state.editingId) stampUser();
  paintGps();
  applyLoadNA();
  buildTaskList();
  buildInspectionList('physical', '#physicalList');
  buildInspectionList('safety', '#safetyList');
  buildPackRows();
  applyConditionals();
  calcLoad();
  PHOTO_SECTIONS.forEach(([k]) => renderPhotos(k));
  if (state.submitted) lockSubmitted();
  gotoStep(d.step || 'visit');
}

function resetAll() {
  $$('#minePanel .pbtn').forEach(b => b.disabled = false);
  state.draftId = null; state.surveyId = ''; state.submitted = false; state.submittedAt = null;
  state.site = null; state.gps = null; state.fields = {}; state.loadNA = false;
  state.editingId = null; state.revision = 1;
  state.startedAt = new Date().toISOString();
  state.loadRows = blankLoadRows();
  state.pmTasks = blankPmTasks();
  Object.keys(state.photos).forEach(k => state.photos[k] = []);
  $$('input,select,textarea').forEach(el => {
    if (el.type === 'radio' || el.type === 'checkbox') el.checked = false;
    else if (el.type !== 'file') el.value = '';
    el.classList.remove('invalid'); el.disabled = false; el.readOnly = false;
  });
  $$('.err').forEach(e => e.classList.remove('show'));
  // submitting locks the controls; a new survey has to unlock them again
  $$('#surveyPanel .pbtn').forEach(b => b.disabled = false);
  $$('.clearbtn').forEach(b => b.disabled = false);
  $$('.tbtn').forEach(b => b.disabled = false);
  ['#btnGps','#btnSubmit','#btnSaveDraft','#btnNext','#btnPrev'].forEach(sel => {
    const el = $(sel); if (el) el.disabled = false;
  });
  $('#loginRemember').checked = true;
  $('#surveyDate').value = todayISO(); state.fields.surveyDate = todayISO();
  stampUser();
  $('#submittedCard').style.display = 'none';
  $('#siteBlock').style.display = 'none';
  buildLoadTable();
  applyLoadNA(); paintGps(); applyConditionals(); calcLoad();
  PHOTO_SECTIONS.forEach(([k]) => renderPhotos(k));
  showView('survey');
  gotoStep('visit');
}

/* ============================================================
   11. GPS
   ============================================================ */
function paintGps() {
  const box = $('#gpsBox'), out = $('#gpsOut');
  if (state.gps) {
    box.classList.add('ok');
    out.textContent = state.gps.lat.toFixed(5) + ', ' + state.gps.lng.toFixed(5) +
      (state.gps.accuracy ? ' (±' + Math.round(state.gps.accuracy) + ' m)' : '');
    $('#btnGps').textContent = t('Capture again');
  } else {
    box.classList.remove('ok');
    out.textContent = t(CONFIG.gpsRequired ? 'Location not captured.' : 'Location not captured — optional.');
    $('#btnGps').textContent = t('Capture location');
  }
}

function captureGps() {
  if (!navigator.geolocation) { $('#gpsOut').textContent = t(CONFIG.gpsRequired ? 'This device does not report a location.' : 'This device does not report a location. You can submit without it.'); return; }
  $('#btnGps').disabled = true;
  $('#gpsOut').textContent = t('Reading location…');
  navigator.geolocation.getCurrentPosition(
    p => {
      state.gps = { lat:p.coords.latitude, lng:p.coords.longitude,
                    accuracy:p.coords.accuracy, ts:new Date().toISOString() };
      $('#btnGps').disabled = false;
      paintGps(); refresh(); toast(t('Location captured.'));
    },
    () => {
      $('#btnGps').disabled = false;
      $('#gpsOut').textContent = t(CONFIG.gpsRequired
        ? 'Location unavailable. Allow location access, move near a window or step outside, then try again.'
        : 'Location unavailable. Try again near a window or outside — or carry on, it is optional.');
    },
    { enableHighAccuracy:true, timeout:15000, maximumAge:0 }
  );
}

/* ============================================================
   12. Survey payload and submission
   ============================================================ */
function surveyJSON() {
  const rec = state.site ? findRecommendation(state.site.upsCapacity) : null;
  const { sumW, sumUps, sumCrit } = calcLoad();
  const f = state.fields, u = state.user;

  return {
    surveyId: state.surveyId,
    revision: state.revision || 1,
    surveyDate: f.surveyDate || '',
    startedAt: state.startedAt,
    submittedAt: state.submittedAt,
    lastEditedAt: (state.revision || 1) > 1 ? new Date().toISOString() : null,
    // The signed-in user is the fallback, so a survey can never be filed nameless.
    engineerName: f.engineerName || (u ? u.name : ''),
    engineerId: f.engineerId || (u ? u.userId : ''),
    submittedBy: u ? { userId:u.userId, name:u.name, role:u.role, designation:u.designation,
                       branch:u.branch, zone:u.zone, managerCode:u.managerCode, managerName:u.managerName } : null,
    gps: state.gps,

    // --- what kind of visit this was ---
    siteContact: { name: f.contactName || '', phone: f.contactPhone || '' },

    site: {
      siteCode: state.site ? state.site.siteCode : '',
      siteName: state.site ? state.site.siteName : '',
      address: state.site ? state.site.address : '',
      state: state.site ? state.site.state : '',
      branch: state.site ? state.site.branch : '',
      zone: state.site ? state.site.zone : '',
      upsCapacity: state.site ? state.site.upsCapacity : ''
    },

    // --- the installed unit ---
    upsUnit: {
      make: f.upsMake || '', model: f.upsModel || '', serial: f.upsSerial || '',
      commissioningDate: f.upsCommDate || '',
      runningMode: fieldValue('upsMode'),
      outputVoltage: { r: f.outVoltR || '', y: f.outVoltY || '', b: f.outVoltB || '' },
      outputFrequencyHz: f.outFreq || '',
      loadPercent: { r: f.loadPctR || '', y: f.loadPctY || '', b: f.loadPctB || '' },
      alarmPresent: fieldValue('alarmPresent'),
      alarmText: f.alarmText || ''
    },

    // --- the battery bank, section E ---
    battery: {
      type: fieldValue('battType'), make: f.battMake || '', model: f.battModel || '',
      ratingAh: f.battAh || '', quantity: f.battQty || '',
      configuration: f.battConfig || '',
      nominalVoltage: f.battNominalV || '',
      bankCapacityAh: f.battBankAh || '', bankCapacityKwh: f.battBankKwh || '',
      bmsVersion: f.bmsVersion || '', installationDate: f.battInstallDate || '',
      backupTested: fieldValue('backupTested'),
      backupRatedMinutes: ratedBackupMinutes(),
      backupAchievedMinutes: num(f.backupActual)
    },

    // --- battery electrical and BMS, section G ---
    batteryElectrical: {
      bankVoltage: f.battBankV || '',
      chargingCurrentA: f.battChargeA || '',
      dischargingCurrentA: f.battDischargeA || '',
      stateOfChargePct: f.battSoc || '', stateOfHealthPct: f.battSoh || '',
      cellVoltageMax: f.cellVmax || '', cellVoltageMin: f.cellVmin || '',
      cellVoltageDiffMv: f.cellVdiff || '', cellVoltageDiffLimitMv: f.cellVdiffLimit || '',
      cellTemperatureMax: f.cellTmax || '', cellTemperatureMin: f.cellTmin || '',
      cellTemperatureLimit: f.cellTempLimit || '',
      packTemperatureC: f.battTemp || '', ambientTemperatureC: f.ambientTemp || '',
      bmsCommunication: fieldValue('bmsOk'),
      bmsAlarmStatus: fieldValue('bmsAlarm'), bmsAlarmText: f.bmsAlarmText || '',
      cellBalancing: fieldValue('cellBalance'),
      packCommunication: fieldValue('packComms')
    },

    // --- pack-wise readings ---
    batteryPacks: state.packs.map(p => ({
      pack: p.n, voltage: p.voltage, temperatureC: p.temperature,
      socPct: p.soc, activeAlarm: p.alarm, status: p.status
    })),
    batteryPackTotals: (() => { const c = calcPacks();
      return { total:c.total, inspected:c.inspected, healthy:c.healthy, withAlarms:c.withAlarm }; })(),

    // --- battery inspections, sections F and H ---
    batteryInspections: state.pmInspect.map(r => ({
      i: r.i, group: r.group, item: r.item,
      status: r.status || 'Not Marked', remark: r.remark || ''
    })),
    batteryInspectionTotals: (() => {
      const p = calcInspections('physical'), s = calcInspections('safety');
      return { physicalOk:p.ok, physicalNotOk:p.bad, physicalNa:p.na,
               safetyOk:s.ok, safetyNotOk:s.bad, safetyNa:s.na }; })(),

    // --- the work carried out ---
    pmTasks: state.pmTasks.filter(r => r.type === 'task').map(r => ({
      i: r.i, item: r.item, critical: r.critical, status: r.status || 'Not Marked'
    })),
    pmTaskTotals: (() => { const c = calcTasks();
      return { total:c.total, done:c.done, notDone:c.notDone, notApplicable:c.na, completionPct:c.pct }; })(),
    loadDetailsAvailable: !state.loadNA,
    loadCalculation: state.loadNA ? [] : state.loadRows.filter(r => r.type === 'item').map(r => ({
      i: r.i, item: r.item, count: num(r.count), watts: num(r.watts),
      countOnUps: num(r.upsCount),
      loadW: (num(r.count) || 0) * (num(r.watts) || 0),
      loadOnUpsW: (num(r.upsCount) || 0) * (num(r.watts) || 0),
      critical: r.critical, remarks: r.remarks
    })),
    loadTotals: state.loadNA ? null : {
      totalLoadW: sumW, totalLoadKW: +(sumW/1000).toFixed(3),
      totalUpsLoadW: sumUps, totalUpsLoadKW: +(sumUps/1000).toFixed(3),
      criticalUpsLoadW: sumCrit, criticalUpsLoadKW: +(sumCrit/1000).toFixed(3)
    },
    spaceSafety: {
      branchFloor: fieldValue('branchFloor'), branchFloorOther: f.branchFloorOther || '',
      ventilation: fieldValue('ventilation'),
      acAvailability: fieldValue('acAvailable'), acWorking: fieldValue('acWorking'),
      waterLeakage: fieldValue('waterLeakage'),
      fireExtinguisher: fieldValue('fireExtinguisher'), fireExtinguisherValidity: fieldValue('fireValid'),
      housekeeping: fieldValue('housekeeping')
    },
    powerInputApplicable: true,
    powerInput: {
      ebVoltage: { r:f.voltR || '', y:f.voltY || '', b:f.voltB || '' },
      phaseLoadAmp: { phase1:f.load1 || '', phase2:f.load2 || '', phase3:f.load3 || '' },
      earthingAvailable: fieldValue('earthAvailable'),
      earthingVoltage: fieldValue('earthAvailable') === 'No' ? 'Not Applicable' : (f.earthVoltage || '')
    },
    wireMccb: {
      batteryDcCable:   { sizeSqmm:f.battDcCableSize || '' },
      batteryDcBreaker: { ratingAmp:f.battDcBreaker || '' },
      inputCable:   { sizeSqmm:f.inCableSize || '' },
      outputCable:  { sizeSqmm:f.outCableSize || '' },
      earthingCable:{ sizeSqmm:f.earthCableSize || '' },
      inputMccb:    { ratingAmp:f.inMccbRating || '',  type:fieldValue('inMccbType') },
      outputMccb:   { ratingAmp:f.outMccbRating || '', type:fieldValue('outMccbType') }
    },
    recommendation: rec
      ? { source:'Line Diagram Master', matchedRequirement:rec.requirement, inputWire:rec.inputWire,
          inputMccb:rec.inputMccb, outputWire:rec.outputWire, outputMccb:rec.outputMccb, earthingWire:rec.earthingWire }
      : { source:'Line Diagram Master', matchedRequirement:null, note:'Manual Engineering Review Required' },
    comparison: compareRows(),
    issues: buildIssues(),
    photos: (() => {
      let n = 0;
      return PHOTO_SECTIONS.flatMap(([k, label]) =>
        state.photos[k].map(p => {
          n++;
          return {
            section: k, sectionLabel: label, id: p.id,
            fileName: (PHOTO_CODE[k] || 'PH') + '-' + pad(n, 2) + '.jpg',
            bytes: p.bytes || dataUrlBytes(p.dataUrl),
            width: p.width || null, height: p.height || null,
            timestamp: p.ts, caption: p.caption, dataUrl: p.dataUrl
          };
        }));
    })(),
    // --- the verdict ---
    upsStatus: fieldValue('upsStatus'),
    batteryStatus: fieldValue('battStatus'),
    nextPmDate: f.nextPmDate || '',
    customerProject: f.customerProject || '',
    spareRequired: fieldValue('spareRequired'),
    spareDetails: f.spareDetails || '',

    remarks: { engineer: state.fields.remarkEngineer || '', customer: state.fields.remarkCustomer || '' },
    completionPct: completionPct()
  };
}

/* Swap the body of this function for a fetch() when the backend is ready. */
const stripPhotos = rec => Object.assign({}, rec, {
  photosDropped: true,
  photos: (rec.photos || []).map(p => ({ section:p.section, sectionLabel:p.sectionLabel,
                                         id:p.id, timestamp:p.timestamp, caption:p.caption }))
});

let lastStoreError = '';
let lastBootError = '';
// IndexedDB writes fail asynchronously (unlike localStorage.setItem, which
// threw immediately), so surface a failed background write here for
// Diagnostics and let the person know their most recent change on this
// device may not have persisted past a reload.
LS.onWriteError = function (key, msg) {
  lastStoreError = 'device storage write failed (' + key + '): ' + msg;
  try { toast(t('Could not save to device storage. Free up space and try again.')); } catch (e) {}
};
function tryStore(all) {
  try { LS.setItem(CONFIG.storeKey, JSON.stringify(all)); lastStoreError = ''; return true; }
  catch (e) { lastStoreError = e.name + ': ' + e.message; return false; }
}

/* POST one survey to the Power Automate flow. Resolves to the flow's reply. */
async function postToFlow(payload) {
  if (!CONFIG.flowUrl) throw new Error('no flow configured');
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), CONFIG.flowTimeoutMs);
  try {
    const res = await fetch(CONFIG.flowUrl, {
      method: 'POST',
      headers: { 'Content-Type': CONFIG.flowContentType },
      body: JSON.stringify(payload),
      signal: ctrl.signal
    });
    if (!res.ok) {
      let detail = '';
      try { detail = (await res.text()).slice(0, 200); } catch (e) {}
      throw new Error('flow returned ' + res.status + (detail ? ' — ' + detail : ''));
    }
    const text = await res.text();
    try { return JSON.parse(text); } catch (e) { return { ok: true }; }
  } finally { clearTimeout(timer); }
}

/* Save locally first, then try the flow. The survey is never lost to a bad signal. */
async function submitSurveyToServer(payload) {
  const rec = Object.assign({}, payload, {
    syncStatus: CONFIG.flowUrl ? 'pending' : 'local',
    syncError: '', syncedAt: null, sharePointItemId: null
  });

  // Free the draft copy of the same photographs before writing the submission,
  // or a device near its storage limit has to hold both at once.
  try { LS.removeItem(CONFIG.draftKey); } catch (e) {}

  const all = storedSurveys();
  const existing = all.findIndex(r => r.surveyId === payload.surveyId);
  if (existing === -1) all.push(rec); else all[existing] = rec;   // an edit replaces, never duplicates
  let stored = tryStore(all);
  if (!stored) {
    // Device storage is finite. Give up the oldest photographs first so the most
    // recent surveys keep their images, and never lose the survey data itself.
    for (let i = 0; i < all.length - 1 && !stored; i++) { all[i] = stripPhotos(all[i]); stored = tryStore(all); }
    if (!stored) { all[all.length - 1] = stripPhotos(all[all.length - 1]); stored = tryStore(all); }
  }
  if (!stored) {
    // Nothing was written. Say so rather than reporting a submission that vanished.
    lastStoreError = 'device storage full — checklist not saved on this device';
    toast(t('This device is out of storage. The checklist could not be saved.'));
  }

  if (CONFIG.flowUrl) {
    try {
      const reply = await postToFlow(payload);
      markSynced(payload.surveyId, reply);
      return { ok:true, surveyId:payload.surveyId, synced:true, reply };
    } catch (e) {
      markSyncFailed(payload.surveyId, e.message);
      return { ok:true, surveyId:payload.surveyId, synced:false, queued:true };
    }
  }
  return { ok:true, surveyId:payload.surveyId, storedLocally:true };
}

function updateStored(surveyId, patch) {
  const all = storedSurveys();
  const i = all.findIndex(r => r.surveyId === surveyId);
  if (i === -1) return;
  all[i] = Object.assign({}, all[i], patch);
  tryStore(all);
}
const markSynced = (id, reply) => updateStored(id, {
  syncStatus:'synced', syncedAt:new Date().toISOString(), syncError:'',
  sharePointItemId: (reply && (reply.itemId || reply.ID)) || null
});
const markSyncFailed = (id, msg) => updateStored(id, { syncStatus:'pending', syncError: msg || '' });

const pendingSurveys = () => storedSurveys().filter(r => r.syncStatus === 'pending');

let syncing = false;
async function syncPending(quiet) {
  if (syncing) return;
  if (!CONFIG.flowUrl) { if (!quiet) toast(t('No SharePoint flow is configured on this build.')); return; }
  const queue = pendingSurveys();
  if (!queue.length) { if (!quiet) toast(t('Everything on this device is already sent.')); return; }

  syncing = true;
  const btn = $('#btnSyncNow');
  if (btn) btn.disabled = true;
  let done = 0, failed = 0;
  for (const rec of queue) {
    try { markSynced(rec.surveyId, await postToFlow(rec)); done++; }
    catch (e) { markSyncFailed(rec.surveyId, e.message); failed++; }
  }
  syncing = false;
  if (btn) btn.disabled = false;
  renderMine();
  if (!quiet) toast(done + ' ' + t('sent') + (failed ? ' · ' + failed + ' ' + t('still pending') : ''));
}

const row = (k, v) => '<div class="kv"><span>' + esc(k) + '</span><b>' + esc(v) + '</b></div>';

function openConfirm() {
  if (!allValid(true)) { toast(t('Some mandatory entries are still missing.')); return; }
  const { sumUps } = calcLoad();
  const c = calcTasks();
  $('#confirmSum').innerHTML =
    row(t('Site'), state.site.siteCode + ' · ' + state.site.siteName) +
    row(t('Engineer'), (state.fields.engineerName || '—') + ' (' + (state.fields.engineerId || '—') + ')') +
    row(t('Visit date'), fmtDate(state.fields.surveyDate)) +
    row(t('UPS status'), t(fieldValue('upsStatus') || '—')) +
    row(t('Activities done'), c.done + ' / ' + c.total +
        (c.notDone ? ' · ' + c.notDone + ' ' + t('not done') : '')) +
    row(t('Total load on UPS'), state.loadNA ? t('Details not available') : (sumUps/1000).toFixed(3) + ' kW') +
    row(t('Observations'), String(buildIssues().length)) +
    row(t('Photographs'), String(totalPhotos())) +
    row(t('Completion'), completionPct() + '%');
  $('#confirmModal').classList.add('show');
}

let pendingClear = null;
let submitting = false;
async function doSubmit() {
  if (submitting || state.submitted) return;
  submitting = true;
  $('#btnConfirmSubmit').disabled = true;
  try {
    // An edit keeps its Survey ID so SharePoint updates the same item.
    if (!state.editingId) { state.surveyId = buildSurveyId(true); state.revision = 1; }
    state.submitted = true;
    state.submittedAt = new Date().toISOString();
    const res = await submitSurveyToServer(surveyJSON());
    $('#confirmModal').classList.remove('show');
    lockSubmitted();
    refresh();
    $('#submittedCard').scrollIntoView({ behavior:'smooth', block:'center' });
    const wasEdit = !!state.editingId;
    state.editingId = null;
    paintEditBanner();
    toast(res && res.queued ? t('Checklist saved. It will be sent when a connection is available.')
                            : t(wasEdit ? 'Revision submitted.' : 'Survey submitted.'));
  } catch (e) {
    state.submitted = false;
    toast(t('Submission failed. The draft is still on this device.'));
  } finally {
    submitting = false;
    $('#btnConfirmSubmit').disabled = false;
  }
}

function lockSubmitted() {
  $$('#surveyPanel input, #surveyPanel select, #surveyPanel textarea')
    .forEach(el => { if (el.type !== 'file') el.disabled = true; });
  $$('#surveyPanel .pbtn').forEach(b => b.disabled = true);
  $$('.clearbtn').forEach(b => b.disabled = true);
  $$('.tbtn').forEach(b => b.disabled = true);
  $('#btnGps').disabled = true;
  $('#btnSubmit').disabled = true;
  $('#btnSaveDraft').disabled = true;
  $('#submittedCard').style.display = 'block';
  $('#doneSurveyId').textContent = state.surveyId;
}

/* ============================================================
   13. Report
   ============================================================ */
/* Shared report furniture, used by both the survey report and the load report. */
function reportHead(titleKey, d) {
  return '<div class="rhead">' +
      '<img class="rlogo" src="' + LOGO_FULL + '" alt="ProstarM">' +
      '<div class="rtitle"><h1>' + esc(t(titleKey)) + '</h1><p>' +
        esc(CONFIG.client) + ' · ' + esc(t('Aadhaar centre')) + '</p></div>' +
    '</div>';
}
function reportStrips(d) {
  d = d || {};
  const by = d.submittedBy || {}, v = x => (x === '' || x == null) ? '—' : x;
  const strip = (pairs, cls) => '<div class="strip' + (cls ? ' ' + cls : '') + '">' + pairs.map(p =>
    '<div><span>' + esc(p[0]) + '</span><b>' + esc(p[1]) + '</b></div>').join('') + '</div>';
  return strip([[t('PM ID'), d.surveyId || t('Not generated')],
                [t('Visit date'), fmtDate(d.surveyDate)],
                [t('Status'), t(d.submittedAt ? 'Submitted' : 'Draft')],
                [t('Completion'), d.completionPct + '%']]) +
         strip([[t('Field engineer'), v(d.engineerName)],
                [t('Employee ID'), v(d.engineerId)],
                [t('Designation'), by.designation || '—'],
                [t('Branch / zone'), (by.branch || '—') + (by.zone ? ' · ' + by.zone : '')]], 'eng');
}
function reportFoot(d) {
  return '<div class="rfoot">' +
      '<span><img src="' + LOGO_ICON + '" alt=""> ' + esc(CONFIG.brand) + ' · ' + esc(CONFIG.client) + '</span>' +
      '<span>' + esc(d.surveyId || '') + ' · ' + esc(fmtStamp(new Date())) + '</span>' +
    '</div>';
}

/* Rows the engineer filled, with their group headers. Driven by the payload so a
   survey saved earlier renders exactly the same as the one in progress. */
function filledLoadRows(d) {
  d = d || {};
  const byIndex = {};
  (d.loadCalculation || []).forEach(r => {
    if ((r.count || 0) > 0 || (r.countOnUps || 0) > 0) byIndex[r.i] = r;
  });
  const shown = [];
  LOAD_MASTER.forEach((row, idx) => {
    if (row.type === 'group') {
      let has = false;
      for (let j = idx + 1; j < LOAD_MASTER.length && LOAD_MASTER[j].type === 'item'; j++)
        if (byIndex[j]) { has = true; break; }
      if (has) shown.push({ type:'group', item:row.item });
    } else if (byIndex[idx]) shown.push(Object.assign({ type:'item' }, byIndex[idx]));
  });
  return shown;
}

function loadTableHtml(d) {
  d = normaliseSurvey(d);
  if (!d.loadDetailsAvailable)
    return '<div class="notavail">' + esc(t('Load calculation details are not available at this centre.')) + '</div>';

  const shown = filledLoadRows(d);
  const body = shown.map(row => {
    if (row.type === 'group') return '<tr class="grp"><td colspan="6">' + esc(row.item) + '</td></tr>';
    const c = row.count || 0, w = row.watts || 0, u = row.countOnUps || 0;
    return '<tr><td>' + esc(row.item) + '</td><td class="num">' + c + '</td><td class="num">' + w +
      '</td><td class="num">' + u + '</td><td class="num">' + inr(c*w) + '</td><td class="num">' + inr(u*w) + '</td></tr>';
  }).join('') || '<tr><td colspan="6">' + esc(t('No equipment counts were recorded.')) + '</td></tr>';

  const tt = d.loadTotals;
  return '<table><thead><tr><th>' + esc(t('Electrical equipment')) + '</th><th>' + esc(t('Count')) +
    '</th><th>' + esc(t('Watts')) + '</th><th>' + esc(t('On UPS')) + '</th><th>' + esc(t('Load (W)')) +
    '</th><th>' + esc(t('Load on UPS (W)')) + '</th></tr></thead><tbody>' + body +
    '<tr class="tot"><td colspan="4">' + esc(t('Total (W)')) + '</td><td class="num">' + inr(tt.totalLoadW) +
      '</td><td class="num">' + inr(tt.totalUpsLoadW) + '</td></tr>' +
    '<tr class="tot"><td colspan="4">' + esc(t('Total (kW)')) + '</td><td class="num">' + tt.totalLoadKW.toFixed(3) +
      '</td><td class="num">' + tt.totalUpsLoadKW.toFixed(3) + '</td></tr>' +
    '<tr class="tot"><td colspan="4">' + esc(t('Critical load on UPS (kW)')) + '</td><td class="num">—</td><td class="num">' +
      tt.criticalUpsLoadKW.toFixed(3) + '</td></tr></tbody></table>';
}

function loadSkippedNote(d) {
  if (!d || !d.loadDetailsAvailable) return '';
  const items = LOAD_MASTER.filter(x => x.type === 'item').length;
  const shown = filledLoadRows(d).filter(x => x.type === 'item').length;
  const skipped = items - shown;
  return skipped ? '<span class="note">' + skipped + ' ' + esc(t('items with no count omitted')) + '</span>' : '';
}

let reportData = null;

function normaliseSurvey(d) {
  d = d || {};
  d.site = d.site || {};
  d.spaceSafety = d.spaceSafety || {};
  d.wireMccb = d.wireMccb || {};
  d.powerInput = d.powerInput || {};
  d.recommendation = d.recommendation || {};
  d.remarks = d.remarks || {};
  d.comparison = d.comparison || [];
  d.issues = d.issues || [];
  d.photos = d.photos || [];
  d.loadCalculation = d.loadCalculation || [];
  d.upsUnit = d.upsUnit || {};
  d.battery = d.battery || {};
  d.pmTasks = d.pmTasks || [];
  d.pmTaskTotals = d.pmTaskTotals || {};
  d.siteContact = d.siteContact || {};
  if (d.loadDetailsAvailable && !d.loadTotals)
    d.loadTotals = { totalLoadW:0, totalLoadKW:0, totalUpsLoadW:0,
                     totalUpsLoadKW:0, criticalUpsLoadW:0, criticalUpsLoadKW:0 };
  return d;
}

function buildReport(payload) {
  const d = normaliseSurvey(payload || reportData || surveyJSON()), s = d.site;
  const v = x => (x === '' || x == null) ? '—' : x;
  const tv = x => t(v(x));
  const dim = (o, keys) => {
    o = o || {};
    const vals = keys.map(k => o[k]).filter(x => x !== '' && x != null);
    return vals.length ? vals.join('×') + ' ' + t(o.unit || '') : '—';
  };
  const kvl = (pairs, cls) => '<div class="kvl' + (cls ? ' ' + cls : '') + '">' + pairs.map(p =>
    '<div class="r' + (p[2] ? ' ' + p[2] : '') + '"><span>' + esc(p[0]) + '</span><b>' + esc(p[1]) + '</b></div>').join('') + '</div>';
  const panel = (title, inner) => '<div class="panel"><h4>' + esc(t(title)) + '</h4>' + inner + '</div>';
  /* Full width, readings split into two equal columns — used where a panel has
     too many rows to sit beside another without leaving blank space. */
  const widePanel = (title, left, right) =>
    '<div class="panel wide"><h4>' + esc(t(title)) + '</h4>' +
    '<div class="kvsplit">' + kvl(left) + kvl(right) + '</div></div>';

  const u = d.upsUnit || {}, bt = d.battery || {};
  const ov = u.outputVoltage || {};
  const lpv = u.loadPercent || {};

  const upsPanel = panel('UPS unit', kvl([
    [t('Make'), v(u.make)], [t('Model'), v(u.model)], [t('Serial number'), v(u.serial)],
    [t('Commissioned'), u.commissioningDate ? fmtDate(u.commissioningDate) : '—'],
    [t('Running mode'), tv(u.runningMode)],
    [t('Output R / Y / B'), [ov.r, ov.y, ov.b].map(x => v(x)).join(' / ') + ' V'],
    [t('Output frequency'), v(u.outputFrequencyHz) + ' Hz'],
    [t('Load on UPS R / Y / B'), [lpv.r, lpv.y, lpv.b].map(x => v(x)).join(' / ') + ' %'],
    [t('Alarm on display'), tv(u.alarmPresent) + (u.alarmText ? ' — ' + u.alarmText : '')]
  ]));

  const backup = (bt.backupRatedMinutes && bt.backupAchievedMinutes)
    ? bt.backupAchievedMinutes + ' / ' + bt.backupRatedMinutes + ' ' + t('min') +
      ' (' + Math.round(bt.backupAchievedMinutes / bt.backupRatedMinutes * 100) + '%)'
    : (bt.backupTested === 'Yes' ? v(bt.backupAchievedMinutes) + ' ' + t('min') : t('Not tested'));

  const be = d.batteryElectrical || {};
  const lithium = /^Li-ion/.test(bt.type || '');
  const na = t('Not applicable');

  const batteryPanel = panel('Battery bank', kvl([
    [t('Type / chemistry'), tv(bt.type)],
    [t('Make / model'), v(bt.make) + (bt.model ? ' · ' + bt.model : '')],
    [t('Capacity per module'), v(bt.ratingAh) + ' Ah × ' + v(bt.quantity)],
    [t('Configuration'), v(bt.configuration)],
    [t('Bank nominal voltage'), v(bt.nominalVoltage) + ' V DC'],
    [t('Bank capacity'), v(bt.bankCapacityAh) + ' Ah / ' + v(bt.bankCapacityKwh) + ' kWh'],
    [t('BMS software / version'), lithium ? v(bt.bmsVersion) : na],
    [t('Installed'), bt.installationDate ? fmtDate(bt.installationDate) : '—'],
    [t('Backup achieved'), backup]
  ]));

  const bmsPanel = widePanel('Battery electrical & BMS', [
    [t('Total bank voltage'), v(be.bankVoltage) + ' V DC'],
    [t('Charging / discharging'), v(be.chargingCurrentA) + ' A / ' + v(be.dischargingCurrentA) + ' A'],
    [t('SOC / SOH'), v(be.stateOfChargePct) + ' % / ' + v(be.stateOfHealthPct) + ' %'],
    [t('Cell voltage max / min'), lithium ? v(be.cellVoltageMax) + ' / ' + v(be.cellVoltageMin) + ' V' : na],
    [t('Cell voltage difference'), lithium
      ? v(be.cellVoltageDiffMv) + ' mV' + (be.cellVoltageDiffLimitMv ? ' (' + t('limit') + ' ' + be.cellVoltageDiffLimitMv + ')' : '')
      : na],
    [t('Cell temperature max / min'), lithium ? v(be.cellTemperatureMax) + ' / ' + v(be.cellTemperatureMin) + ' °C' : na]
  ], [
    [t('Pack temperature'), v(be.packTemperatureC) + ' °C'],
    [t('Ambient temperature'), v(be.ambientTemperatureC) + ' °C'],
    [t('BMS communication'), lithium ? tv(be.bmsCommunication) : na],
    [t('BMS alarm'), lithium ? (tv(be.bmsAlarmStatus) + (be.bmsAlarmText ? ' — ' + be.bmsAlarmText : '')) : na],
    [t('Cell balancing'), lithium ? tv(be.cellBalancing) : na],
    [t('Pack communication'), lithium ? tv(be.packCommunication) : na]
  ]);

  /* Inspections print as two compact tables rather than a key/value panel —
     22 lines in a panel would run off the page. */
  const inspRows = g => (d.batteryInspections || []).filter(r => r.group === g).map(r =>
    '<tr class="' + (r.status === 'Not OK' ? 'bad' : '') + '">' +
      '<td>' + esc(t(r.item)) + '</td>' +
      '<td class="st">' + esc(t(r.status)) + '</td>' +
      '<td>' + esc(r.remark || '') + '</td></tr>').join('');
  const inspTable = (g, title) => {
    const rows = inspRows(g);
    if (!rows) return '';
    const c = (d.batteryInspectionTotals || {});
    const bad = g === 'physical' ? c.physicalNotOk : c.safetyNotOk;
    return '<h3 class="rsec">' + esc(t(title)) +
      (bad ? '<span class="note">' + bad + ' ' + esc(t('Not OK')) + '</span>' : '') + '</h3>' +
      '<table class="insptable"><thead><tr><th>' + esc(t('Inspection parameter')) + '</th><th>' +
      esc(t('Status')) + '</th><th>' + esc(t('Remarks')) + '</th></tr></thead><tbody>' +
      rows + '</tbody></table>';
  };

  const packs = d.batteryPacks || [];
  const packTable = packs.length
    ? '<h3 class="rsec">' + esc(t('Pack-wise readings')) +
      '<span class="note">' + packs.length + '</span></h3>' +
      '<table class="packtable"><thead><tr>' +
      ['Pack','Voltage (V)','Temperature (°C)','SOC (%)','Active alarm','Status']
        .map(h => '<th>' + esc(t(h)) + '</th>').join('') + '</tr></thead><tbody>' +
      packs.map(p => '<tr class="' + (p.status === 'Not OK' ? 'bad' : '') + '">' +
        '<td>' + esc(p.pack) + '</td><td>' + esc(p.voltage || '—') + '</td>' +
        '<td>' + esc(p.temperatureC || '—') + '</td><td>' + esc(p.socPct || '—') + '</td>' +
        '<td>' + esc(p.activeAlarm || '—') + '</td><td class="st">' + esc(t(p.status || '—')) + '</td>' +
        '</tr>').join('') + '</tbody></table>'
    : '';

  const safetyPanel = widePanel('Space & safety — UPS room', [
    [t('Branch floor'), tv(d.spaceSafety.branchFloor) + (d.spaceSafety.branchFloorOther ? ' — ' + d.spaceSafety.branchFloorOther : '')],
    [t('Ventilation'), tv(d.spaceSafety.ventilation)],
    [t('AC availability'), tv(d.spaceSafety.acAvailability)],
    [t('AC working'), tv(d.spaceSafety.acWorking)]
  ], [
    [t('Water leakage'), tv(d.spaceSafety.waterLeakage)],
    [t('Fire extinguisher'), tv(d.spaceSafety.fireExtinguisher)],
    [t('Refill validity'), tv(d.spaceSafety.fireExtinguisherValidity)],
    [t('Housekeeping'), tv(d.spaceSafety.housekeeping)]
  ]);

  const eb = d.powerInput.ebVoltage || {}, ph = d.powerInput.phaseLoadAmp || {};
  /* Full width, split into two equal columns of four: supply voltage on the
     left, the current drawn on each phase on the right, earthing at the foot
     of each — so R/Y/B and phase 1/2/3 read across as matching pairs. */
  const powerPanel = d.powerInputApplicable
    ? widePanel('Power input', [
        [t('EB voltage R'), v(eb.r) + ' V'],
        [t('EB voltage Y'), v(eb.y) + ' V'],
        [t('EB voltage B'), v(eb.b) + ' V'],
        [t('Earthing available'), tv(d.powerInput.earthingAvailable)]
      ], [
        [t('Load 1st phase'), v(ph.phase1) + ' A'],
        [t('Load 2nd phase'), v(ph.phase2) + ' A'],
        [t('Load 3rd phase'), v(ph.phase3) + ' A'],
        [t('Earthing voltage'), v(d.powerInput.earthingVoltage) + ' V']
      ])
    : '<div class="panel wide"><h4>' + esc(t('Power input')) + '</h4>' +
      '<div class="notavail">' + esc(t('Power readings were not recorded.')) + '</div></div>';

  const wirePanel = panel('Wire & MCCB — actual at site', kvl([
    [t('Input cable'), wireLine(d.wireMccb.inputCable, 'Sqmm')],
    [t('Output cable'), wireLine(d.wireMccb.outputCable, 'Sqmm')],
    [t('Earthing cable'), wireLine(d.wireMccb.earthingCable, 'Sqmm')],
    [t('Input MCCB'), mccbLine(d.wireMccb.inputMccb)],
    [t('Output MCCB'), mccbLine(d.wireMccb.outputMccb)]
  ]));

  const r = d.recommendation;
  const recoPanel = panel('Engineering recommendation', r.matchedRequirement
    ? kvl([[t('Matched requirement'), r.matchedRequirement],
           [t('Input wire'), r.inputWire + ' Sqmm'],
           [t('Input MCB/MCCB'), r.inputMccb + ' A'],
           [t('Output wire'), r.outputWire + ' Sqmm'],
           [t('Output MCB/MCCB'), r.outputMccb + ' A'],
           [t('Earthing wire'), r.earthingWire + ' Sqmm'],
           [t('Source'), t('Line Diagram Master')]])
    : '<div class="notavail">' + esc(t('Manual engineering review required — no Line Diagram row matches') +
      ' ' + s.upsCapacity + '.') + '</div>');

  const cmpHtml = d.comparison.map(c =>
    '<tr><td>' + esc(t(c.label)) + '</td><td>' + esc(t(c.actual)) + '</td><td>' + esc(t(c.recommended)) + '</td>' +
    '<td><span class="tag ' + c.cls + '">' + esc(t(c.status)) + '</span></td></tr>').join('');

  const shortLabel = { site:'Site', ups:'UPS', battery:'Battery', bms:'BMS screen',
                       pmwork:'Activity', safety:'Safety', wire:'Wire & MCCB' };
  const seen = {};
  // Photos submitted from another phone arrive without their image bytes —
  // those live in SharePoint. Fill them in from flow 3 when it is configured.
  const photoIndex = withRemotePhotos(d);
  const withImages = photoIndex.filter(p => p.dataUrl);
  const missing = photoIndex.length - withImages.length;
  if (missing) requestRemotePhotos(d.surveyId);
  const allPhotos = withImages.map(p => {
    seen[p.section] = (seen[p.section] || 0) + 1;
    return { p, tag: t(shortLabel[p.section] || p.section) + ' ' + seen[p.section] };
  });
  const photoHtml = photoIndex.length
    ? '<h3 class="rsec">' + esc(t('Photographs')) + '<span class="note">' + photoIndex.length + '</span></h3>' +
      (allPhotos.length ? '<div class="rphotos">' + allPhotos.map(x =>
        '<figure><img src="' + x.p.dataUrl + '" alt=""><figcaption><b>' + esc(x.tag) + '</b>' +
        (x.p.caption ? ' — ' + esc(x.p.caption) : '') + '<br>' +
        esc(fmtDay(x.p.timestamp)) + '</figcaption></figure>').join('') + '</div>' : '') +
      (missing ? remotePhotoNote(d.surveyId, missing) : '')
    : '';

  /* The maintenance work, listed out — this is the part a customer signs. */
  const tt = d.pmTaskTotals || {};
  const taskGroups = [];
  let cursor = null;
  PM_TASK_MASTER.forEach((row, idx) => {
    if (row.type === 'group') { cursor = { name: row.item, rows: [] }; taskGroups.push(cursor); return; }
    const rec = (d.pmTasks || []).find(x => x.i === idx);
    if (cursor) cursor.rows.push({ item: row.item, critical: !!row.critical,
                                   status: rec ? rec.status : 'Not Marked' });
  });
  const statusCls = st => st === 'Done' ? 'ok' : st === 'Not Done' ? 'bad' : 'na';
  const taskHtml = taskGroups.filter(g => g.rows.length).map(g =>
    '<tr class="grp"><td colspan="2">' + esc(t(g.name)) + '</td></tr>' +
    g.rows.map(r => '<tr><td>' + esc(t(r.item)) + (r.critical ? ' *' : '') + '</td>' +
      '<td style="width:110px"><span class="tag ' + statusCls(r.status) + '">' +
      esc(t(r.status)) + '</span></td></tr>').join('')).join('');

  const statusTag = d.upsStatus === 'Healthy' ? 'ok' : d.upsStatus === 'Critical' ? 'bad' : 'warn';

  $('#reportBody').innerHTML =
    reportHead('PREVENTIVE MAINTENANCE REPORT', d) + reportStrips(d) +

    '<h3 class="rsec">' + esc(t('Site information')) + '</h3>' +
    kvl([[t('Site code'), v(s.siteCode)], [t('Site name'), v(s.siteName)],
         [t('State'), v(s.state)],
         [t('Site branch / zone'), (s.branch || '—') + (s.zone ? ' · ' + s.zone : '')],
         [t('UPS capacity'), v(s.upsCapacity)],
         [t('GPS'), d.gps ? d.gps.lat.toFixed(5) + ', ' + d.gps.lng.toFixed(5) : t('Not captured')],
         [t('Site contact'), (d.siteContact || {}).name
            ? d.siteContact.name + ((d.siteContact || {}).phone ? ' · ' + d.siteContact.phone : '') : '—'],
         [t('Address'), v(s.address), 'wide']], 'kvcols') +

    '<div class="statusbar ' + statusTag + '">' +
      '<span>' + esc(t('UPS status after this visit')) + '</span>' +
      '<b>' + esc(t(v(d.upsStatus))) + '</b>' +
      '<span>' + esc(t('Battery bank')) + ' ' + esc(t(v(d.batteryStatus))) + '</span>' +
      '<span>' + esc(t('Activities')) + ' ' + (tt.done || 0) + '/' + (tt.total || 0) +
        ' · ' + esc(t('not done')) + ' ' + (tt.notDone || 0) + '</span>' +
    '</div>' +

    '<div class="rgrid">' + upsPanel + batteryPanel + '</div>' +
    '<div class="rgrid rgrid-wide">' + bmsPanel + safetyPanel + powerPanel + '</div>' +

    inspTable('physical', 'Battery physical inspection') +
    packTable +
    inspTable('safety', 'Battery safety and protection') +

    '<h3 class="rsec">' + esc(t('Preventive maintenance activities')) +
      '<span class="note">' + (tt.done || 0) + '/' + (tt.total || 0) + '</span></h3>' +
    '<table class="tasktable"><tbody>' + taskHtml + '</tbody></table>' +
    '<p class="tasknote">' + esc(t('* Essential activity.')) + '</p>' +

    '<div class="rgrid">' + wirePanel + recoPanel + '</div>' +

    '<h3 class="rsec">' + esc(t('Actual against recommended')) + '</h3>' +
    '<table><thead><tr><th>' + esc(t('Item')) + '</th><th>' + esc(t('Actual at site')) + '</th><th>' +
      esc(t('Recommended')) + '</th><th>' + esc(t('Status')) + '</th></tr></thead>' +
      '<tbody>' + cmpHtml + '</tbody></table>' +

    '<h3 class="rsec">' + esc(t('Observations / attention required')) +
      (d.issues.length ? '<span class="note">' + d.issues.length + '</span>' : '') + '</h3>' +
    (d.issues.length ? '<ul class="rissues">' + d.issues.map(i => '<li>' + esc(t(i)) + '</li>').join('') + '</ul>'
                     : '<div class="noissues">' + esc(t('No issues raised from the recorded answers.')) + '</div>') +

    (d.spareRequired === 'Yes'
      ? '<h3 class="rsec">' + esc(t('Spare / replacement required')) + '</h3>' +
        '<div class="remark">' + esc(d.spareDetails || t('No details recorded.')) + '</div>'
      : '') +

    '<div class="rgrid">' +
      panel('Engineer observations / site remarks', '<div class="remark">' + esc(d.remarks.engineer || t('No remarks recorded.')) + '</div>') +
      panel('Customer / site representative remarks', '<div class="remark">' + esc(d.remarks.customer || t('No remarks recorded.')) + '</div>') +
    '</div>' +

    photoHtml +

    '<div class="sign">' +
      '<div>' + esc(d.engineerName || (d.submittedBy || {}).name || '—') + ' (' +
        esc(d.engineerId || (d.submittedBy || {}).userId || '—') + ') — ' +
        esc(t('field engineer, signature and date')) + '</div>' +
      '<div>' + esc(t('Site representative — name, signature and date')) + '</div>' +
    '</div>' + reportFoot(d);

  buildLoadReport(d);
  reportData = d;
}

/* The load calculation lives in its own tab so the survey report stays short. */
function buildLoadReport(d) {
  d = normaliseSurvey(d || reportData || surveyJSON());
  const s = d.site, v = x => (x === '' || x == null) ? '—' : x;
  const kvl = pairs => '<div class="kvl kvcols">' + pairs.map(p =>
    '<div class="r"><span>' + esc(p[0]) + '</span><b>' + esc(p[1]) + '</b></div>').join('') + '</div>';

  $('#reportLoad').innerHTML =
    reportHead('LOAD CALCULATION REPORT', d) + reportStrips(d) +
    '<h3 class="rsec">' + esc(t('Site information')) + '</h3>' +
    kvl([[t('Site code'), v(s.siteCode)], [t('Site name'), v(s.siteName)],
         [t('State'), v(s.state)],
         [t('Site branch / zone'), (s.branch || '—') + (s.zone ? ' · ' + s.zone : '')],
         [t('UPS capacity'), v(s.upsCapacity)]]) +
    '<h3 class="rsec">' + esc(t('Total load calculation — Aadhaar centre')) + loadSkippedNote(d) + '</h3>' +
    loadTableHtml(d) +
    '<div class="sign">' +
      '<div>' + esc(v(d.engineerName)) + ' (' + esc(v(d.engineerId)) + ') — ' + esc(t('field engineer, signature and date')) + '</div>' +
      '<div>' + esc(t('Site representative — name, signature and date')) + '</div>' +
    '</div>' + reportFoot(d);
}

function wireLine(o, unit) {
  o = o || {};
  return o.sizeSqmm ? o.sizeSqmm + ' ' + unit : t('Not recorded');
}
function mccbLine(o) {
  o = o || {};
  return (o.ratingAmp ? o.ratingAmp + ' A' : t('Not recorded')) +
         ' — ' + (o.type ? t(o.type) : t('Not recorded'));
}

/* ------------------------------------------------------------
   Photographs from SharePoint
   Flow 1 writes every photo to PMVisitPhotos/<PM ID>/ and keeps only
   an index (section, file name, caption, time) in the Payload, so a
   visit loaded from SharePoint has no image bytes. Flow 3 reads them
   back for one visit at a time, applying the same role scope as the
   list flow. They are held in memory only — never written to this
   device's storage — so a branch office opening fifty reports does
   not fill the phone.
------------------------------------------------------------ */
const remotePhotos = {};        // PM ID -> { state, photos, error, allowed }
const photoKey = p => (p.section || '') + '|' + (p.fileName || '');

function withRemotePhotos(d) {
  const list = d.photos || [], r = remotePhotos[d.surveyId];
  if (!r || !r.photos || !r.photos.length) return list;
  const map = {};
  r.photos.forEach(x => { map[photoKey(x)] = x.dataUrl; });
  // copies, so the stored visit is never altered
  return list.map(p => (p.dataUrl || !map[photoKey(p)]) ? p : Object.assign({}, p, { dataUrl: map[photoKey(p)] }));
}

function requestRemotePhotos(id) {
  if (!id || !CONFIG.photoUrl || !state.user || remotePhotos[id] || !navigator.onLine) return;
  setTimeout(() => loadRemotePhotos(id), 0);
}

async function loadRemotePhotos(id) {
  const cur = remotePhotos[id];
  if (cur && (cur.state === 'loading' || cur.state === 'done')) return;
  remotePhotos[id] = { state:'loading' };
  rerenderReportFor(id);
  const ctl = typeof AbortController !== 'undefined' ? new AbortController() : null;
  const timer = ctl ? setTimeout(() => ctl.abort(), CONFIG.photoTimeoutMs) : null;
  try {
    const sep = CONFIG.photoUrl.indexOf('?') === -1 ? '?' : '&';
    const url = CONFIG.photoUrl + sep + 'pmId=' + encodeURIComponent(id) +
                '&role=' + encodeURIComponent(state.user.role) +
                '&userId=' + encodeURIComponent(state.user.userId || '') +
                '&branch=' + encodeURIComponent(state.user.branch || '') +
                '&zone=' + encodeURIComponent(state.user.zone || '');
    const res = await fetch(url, ctl ? { method:'GET', signal:ctl.signal } : { method:'GET' });
    if (!res.ok) throw new Error('flow returned ' + res.status);
    const data = await res.json();
    const photos = (Array.isArray(data) ? data : (data.photos || []))
      .filter(x => x && typeof x.dataUrl === 'string' && /^data:image\/[a-z+.-]+;base64,./i.test(x.dataUrl));
    remotePhotos[id] = { state:'done', photos, allowed: data.allowed !== false };
  } catch (e) {
    remotePhotos[id] = { state:'failed',
      error: e && e.name === 'AbortError' ? t('timed out') : (e && e.message) || String(e) };
  } finally {
    if (timer) clearTimeout(timer);
  }
  rerenderReportFor(id);
}

function rerenderReportFor(id) {
  if (reportData && reportData.surveyId === id && $('#reportView').classList.contains('show')) {
    const y = window.scrollY;
    buildReport(reportData);
    window.scrollTo(0, y);
  }
}

function remotePhotoNote(id, missing) {
  const n = missing + ' ';
  const retry = '<button type="button" class="rphoto-retry" data-retry-photos="' + esc(id) + '">' +
                esc(t('Try again')) + '</button>';
  const box = (msg, withRetry) => '<div class="notavail rphoto-note">' + esc(msg) + (withRetry ? ' ' + retry : '') + '</div>';
  if (!CONFIG.photoUrl) return box(t('These photographs are saved in SharePoint, but the photo flow address (photoUrl in data/app-config.js) is not set, so they cannot be shown here.'));
  const r = remotePhotos[id];
  if (!r) return navigator.onLine
    ? box(n + t('photographs are loading from SharePoint…'))
    : box(t('Connect to the internet to load the photographs from SharePoint.'), true);
  if (r.state === 'loading') return box(n + t('photographs are loading from SharePoint…'));
  if (r.state === 'failed') return box(t('Could not load the photographs from SharePoint.') + ' (' + r.error + ')', true);
  if (r.allowed === false) return box(t('This visit\'s photographs are outside your access.'));
  return box(n + t('photographs were not found in SharePoint for this visit.'), true);
}

document.addEventListener('click', e => {
  const b = e.target.closest && e.target.closest('[data-retry-photos]');
  if (!b) return;
  const id = b.getAttribute('data-retry-photos');
  delete remotePhotos[id];
  if (!navigator.onLine) { toast(t('Connect to the internet to load the photographs from SharePoint.')); return; }
  loadRemotePhotos(id);
});

let reportTab = 'survey';
function showReportTab(tab) {
  reportTab = tab;
  $('#reportBody').classList.toggle('hidden', tab !== 'survey');
  $('#reportLoad').classList.toggle('hidden', tab !== 'load');
  $$('#reportTabs button').forEach(b => b.setAttribute('aria-selected', String(b.dataset.tab === tab)));
  window.scrollTo(0, 0);
}

function showReport(payload) {
  reportData = payload || surveyJSON();
  buildReport(reportData);
  showReportTab(reportTab);
  $('#app').style.display = 'none';
  $('#reportView').classList.add('show');
  window.scrollTo(0, 0);
}
function hideReport() {
  $('#reportView').classList.remove('show');
  $('#app').style.display = '';
  reportData = null;
}

/* ============================================================
   14. Data export
   ============================================================ */
function flattenSurvey(d) {
  d = normaliseSurvey(d);
  const g = (o, k) => (o && o[k] != null && o[k] !== '') ? o[k] : '';
  const by = d.submittedBy || {};
  const cmp = {};
  (d.comparison || []).forEach(r => {
    cmp[r.label + ' — actual'] = r.actual;
    cmp[r.label + ' — recommended'] = r.recommended;
    cmp[r.label + ' — status'] = r.status;
  });
  const load = {};
  (d.loadCalculation || []).forEach(r => {
    load[r.item + ' — count'] = r.count == null ? '' : r.count;
    load[r.item + ' — watts'] = r.watts == null ? '' : r.watts;
    load[r.item + ' — on UPS'] = r.countOnUps == null ? '' : r.countOnUps;
    load[r.item + ' — load W'] = r.loadW || '';
  });
  const ss = d.spaceSafety || {}, pi = d.powerInput || {}, wm = d.wireMccb || {}, rc = d.recommendation || {};
  const uu = d.upsUnit || {}, bt = d.battery || {}, sc = d.siteContact || {};
  const be = d.batteryElectrical || {}, bpt = d.batteryPackTotals || {},
        bit = d.batteryInspectionTotals || {};
  const tt = d.pmTaskTotals || {};
  const t = d.loadTotals;
  const tasks = {};
  (d.pmTasks || []).forEach(r => { tasks['PM — ' + r.item] = r.status || ''; });

  return Object.assign({
    'PM ID': d.surveyId, 'Revision': d.revision || 1, 'Visit date': d.surveyDate,
    'Started at': d.startedAt || '', 'Submitted at': d.submittedAt || '',
    'Engineer name': d.engineerName, 'Engineer code': d.engineerId,
    'Designation': g(by,'designation'), 'Branch': g(by,'branch'), 'Zone': g(by,'zone'),
    'Role': g(by,'role'), 'Manager code': g(by,'managerCode'), 'Manager name': g(by,'managerName'),
    'Site code': d.site.siteCode, 'Site name': d.site.siteName, 'Address': d.site.address,
    'State': d.site.state,
    'Site branch': d.site.branch || '', 'Site zone': d.site.zone || '',
    'UPS capacity': d.site.upsCapacity,
    'Site contact name': g(sc,'name'), 'Site contact number': g(sc,'phone'),
    'GPS latitude': d.gps ? d.gps.lat : '', 'GPS longitude': d.gps ? d.gps.lng : '',
    'GPS accuracy (m)': d.gps && d.gps.accuracy ? Math.round(d.gps.accuracy) : '',

    'UPS make': g(uu,'make'), 'UPS model': g(uu,'model'), 'UPS serial': g(uu,'serial'),
    'UPS commissioning date': g(uu,'commissioningDate'),
    'UPS running mode': g(uu,'runningMode'),
    'Output voltage R (V)': g(uu.outputVoltage,'r'), 'Output voltage Y (V)': g(uu.outputVoltage,'y'),
    'Output voltage B (V)': g(uu.outputVoltage,'b'),
    'Output frequency (Hz)': g(uu,'outputFrequencyHz'),
    'Load on UPS R (%)': g(uu.loadPercent || {}, 'r'),
    'Load on UPS Y (%)': g(uu.loadPercent || {}, 'y'),
    'Load on UPS B (%)': g(uu.loadPercent || {}, 'b'),
    'Alarm present': g(uu,'alarmPresent'), 'Alarm text': g(uu,'alarmText'),

    'Battery type': g(bt,'type'), 'Battery make': g(bt,'make'), 'Battery model': g(bt,'model'),
    'Capacity per module (Ah)': g(bt,'ratingAh'), 'Total modules': g(bt,'quantity'),
    'Battery configuration': g(bt,'configuration'),
    'Bank nominal voltage (V)': g(bt,'nominalVoltage'),
    'Bank capacity (Ah)': g(bt,'bankCapacityAh'), 'Bank capacity (kWh)': g(bt,'bankCapacityKwh'),
    'BMS version': g(bt,'bmsVersion'), 'Battery installation date': g(bt,'installationDate'),

    'Total bank voltage (V)': g(be,'bankVoltage'),
    'Charging current (A)': g(be,'chargingCurrentA'),
    'Discharging current (A)': g(be,'dischargingCurrentA'),
    'Battery SOC (%)': g(be,'stateOfChargePct'), 'Battery SOH (%)': g(be,'stateOfHealthPct'),
    'Cell voltage max (V)': g(be,'cellVoltageMax'), 'Cell voltage min (V)': g(be,'cellVoltageMin'),
    'Cell voltage difference (mV)': g(be,'cellVoltageDiffMv'),
    'Cell voltage diff limit (mV)': g(be,'cellVoltageDiffLimitMv'),
    'Cell temperature max (C)': g(be,'cellTemperatureMax'),
    'Cell temperature min (C)': g(be,'cellTemperatureMin'),
    'Cell temperature limit (C)': g(be,'cellTemperatureLimit'),
    'Pack temperature (C)': g(be,'packTemperatureC'),
    'Ambient temperature (C)': g(be,'ambientTemperatureC'),
    'BMS communication': g(be,'bmsCommunication'),
    'BMS alarm status': g(be,'bmsAlarmStatus'), 'BMS alarm text': g(be,'bmsAlarmText'),
    'Cell balancing': g(be,'cellBalancing'), 'Pack communication': g(be,'packCommunication'),

    'Packs total': g(bpt,'total'), 'Packs inspected': g(bpt,'inspected'),
    'Packs healthy': g(bpt,'healthy'), 'Packs with alarms': g(bpt,'withAlarms'),
    'Physical inspection Not OK': g(bit,'physicalNotOk'),
    'Safety inspection Not OK': g(bit,'safetyNotOk'),
    'Battery bank condition': d.batteryStatus || '',
    'Next PM due': d.nextPmDate || '',
    'Customer / project': d.customerProject || '',
    'Battery inspection findings': (d.batteryInspections || [])
      .filter(r => r.status === 'Not OK')
      .map(r => r.item + (r.remark ? ': ' + r.remark : '')).join(' | '),

    'Backup tested': g(bt,'backupTested'),
    'Backup rated (min)': bt.backupRatedMinutes == null ? '' : bt.backupRatedMinutes,
    'Backup achieved (min)': bt.backupAchievedMinutes == null ? '' : bt.backupAchievedMinutes,

    'PM activities total': tt.total == null ? '' : tt.total,
    'PM activities done': tt.done == null ? '' : tt.done,
    'PM activities not done': tt.notDone == null ? '' : tt.notDone,
    'PM activities not applicable': tt.notApplicable == null ? '' : tt.notApplicable,
    'PM activity completion (%)': tt.completionPct == null ? '' : tt.completionPct,

    'Branch floor': g(ss,'branchFloor') + (ss.branchFloorOther ? ' - ' + ss.branchFloorOther : ''),
    'Ventilation': g(ss,'ventilation'), 'AC availability': g(ss,'acAvailability'),
    'AC working': g(ss,'acWorking'),
    'Water leakage': g(ss,'waterLeakage'), 'Fire extinguisher': g(ss,'fireExtinguisher'),
    'Fire extinguisher validity': g(ss,'fireExtinguisherValidity'),
    'Housekeeping': g(ss,'housekeeping'),
    'EB voltage R (V)': g(pi.ebVoltage,'r'), 'EB voltage Y (V)': g(pi.ebVoltage,'y'), 'EB voltage B (V)': g(pi.ebVoltage,'b'),
    'Load 1st phase (A)': g(pi.phaseLoadAmp,'phase1'), 'Load 2nd phase (A)': g(pi.phaseLoadAmp,'phase2'),
    'Load 3rd phase (A)': g(pi.phaseLoadAmp,'phase3'),
    'Earthing available': g(pi,'earthingAvailable'), 'Earthing voltage (V)': g(pi,'earthingVoltage'),
    'Input cable size (Sqmm)': g(wm.inputCable,'sizeSqmm'),
    'Output cable size (Sqmm)': g(wm.outputCable,'sizeSqmm'),
    'Earthing cable size (Sqmm)': g(wm.earthingCable,'sizeSqmm'),
    'Battery DC cable size (Sqmm)': g(wm.batteryDcCable,'sizeSqmm'),
    'Battery DC breaker (A)': g(wm.batteryDcBreaker,'ratingAmp'),
    'Input MCCB rating (A)': g(wm.inputMccb,'ratingAmp'), 'Input MCCB type': g(wm.inputMccb,'type'),
    'Output MCCB rating (A)': g(wm.outputMccb,'ratingAmp'), 'Output MCCB type': g(wm.outputMccb,'type'),
    'Recommendation source': g(rc,'source'),
    'Matched requirement': rc.matchedRequirement || 'Manual Engineering Review Required',
    'Recommended input wire': g(rc,'inputWire'), 'Recommended input MCCB': g(rc,'inputMccb'),
    'Recommended output wire': g(rc,'outputWire'), 'Recommended output MCCB': g(rc,'outputMccb'),
    'Recommended earthing wire': g(rc,'earthingWire')
  }, cmp, {
    'Load details available': d.loadDetailsAvailable ? 'Yes' : 'No',
    'Total load (W)': t ? t.totalLoadW : '', 'Total load (kW)': t ? t.totalLoadKW : '',
    'Total load on UPS (W)': t ? t.totalUpsLoadW : '', 'Total load on UPS (kW)': t ? t.totalUpsLoadKW : '',
    'Critical load on UPS (kW)': t ? t.criticalUpsLoadKW : ''
  }, tasks, load, {
    'UPS status': d.upsStatus || '',
    'Spare required': d.spareRequired || '', 'Spare details': d.spareDetails || '',
    'Observations': (d.issues || []).join(' | '),
    'Observation count': (d.issues || []).length,
    'Photos — site': (d.photos || []).filter(p => p.section === 'site').length,
    'Photos — UPS': (d.photos || []).filter(p => p.section === 'ups').length,
    'Photos — battery': (d.photos || []).filter(p => p.section === 'battery').length,
    'Photos — activity': (d.photos || []).filter(p => p.section === 'pmwork').length,
    'Photos — safety': (d.photos || []).filter(p => p.section === 'safety').length,
    'Photos — wire & MCCB': (d.photos || []).filter(p => p.section === 'wire').length,
    'Photo captions': (d.photos || []).filter(p => p.caption).map(p => p.sectionLabel + ': ' + p.caption).join(' | '),
    'Engineer remarks': d.remarks.engineer, 'Customer remarks': d.remarks.customer,
    'Completion %': d.completionPct, 'Status': d.submittedAt ? 'Submitted' : 'Draft'
  });
}

function toCSV(rows) {
  if (!rows.length) return '';
  const cols = [];
  rows.forEach(r => Object.keys(r).forEach(k => { if (cols.indexOf(k) === -1) cols.push(k); }));
  const cell = x => {
    const s = x == null ? '' : String(x);
    return /[",\n]/.test(s) ? '"' + s.replace(/"/g,'""') + '"' : s;
  };
  return '\ufeff' + [cols.join(',')].concat(rows.map(r => cols.map(c => cell(r[c])).join(','))).join('\r\n');
}

function download(filename, text, mime) {
  const blob = new Blob([text], { type:(mime || 'text/plain') + ';charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = filename;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

function exportCurrent(kind) {
  const d = reportData || surveyJSON();
  const name = (d.surveyId || 'site-survey') + (kind === 'json' ? '.json' : '.csv');
  if (kind === 'json') download(name, JSON.stringify(d, null, 2), 'application/json');
  else download(name, toCSV([flattenSurvey(d)]), 'text/csv');
  toast('Data exported as ' + name);
}

function storedSurveys() {
  try { return JSON.parse(LS.getItem(CONFIG.storeKey) || '[]'); } catch (e) { return []; }
}

/* Exports what the list is showing, so "Critical visits in November" is
   filter, then export — no spreadsheet work afterwards. */
function exportAll() {
  const all = mineShown();
  if (!all.length) { toast(t('No PM visits match these filters.')); return; }
  download('pm-visits-' + todayISO().replace(/-/g,'') + (mineFilterActive() ? '-filtered' : '') + '.csv',
           toCSV(all.map(flattenSurvey)), 'text/csv');
  toast(all.length + ' ' + t('PM visits exported.'));
}

/* Turn a stored submission back into the draft shape the form understands,
   so a submitted survey can be corrected and sent again as a new revision. */
function recordToDraft(rec) {
  const ss = rec.spaceSafety || {}, pi = rec.powerInput || {}, wm = rec.wireMccb || {};
  const uu = rec.upsUnit || {}, bt = rec.battery || {}, sc = rec.siteContact || {};
  const be = rec.batteryElectrical || {};
  const ov = uu.outputVoltage || {};
  const f = {
    engineerName: rec.engineerName || '', engineerId: rec.engineerId || '',
    surveyDate: rec.surveyDate || todayISO(),
    contactName: sc.name || '', contactPhone: sc.phone || '',

    upsMake: uu.make || '', upsModel: uu.model || '', upsSerial: uu.serial || '',
    upsCommDate: uu.commissioningDate || '', upsMode: uu.runningMode || '',
    outVoltR: ov.r || '', outVoltY: ov.y || '', outVoltB: ov.b || '',
    outFreq: uu.outputFrequencyHz || '',
    loadPctR: (uu.loadPercent || {}).r || '', loadPctY: (uu.loadPercent || {}).y || '',
    loadPctB: (uu.loadPercent || {}).b || '',
    alarmPresent: uu.alarmPresent || '', alarmText: uu.alarmText || '',

    battType: bt.type || '', battMake: bt.make || '', battModel: bt.model || '',
    battAh: bt.ratingAh || '', battQty: bt.quantity || '',
    battConfig: bt.configuration || '', battNominalV: bt.nominalVoltage || '',
    battBankAh: bt.bankCapacityAh || '', battBankKwh: bt.bankCapacityKwh || '',
    bmsVersion: bt.bmsVersion || '', battInstallDate: bt.installationDate || '',
    backupTested: bt.backupTested || '',
    backupActual: bt.backupAchievedMinutes == null ? '' : String(bt.backupAchievedMinutes),

    battBankV: be.bankVoltage || '', battChargeA: be.chargingCurrentA || '',
    battDischargeA: be.dischargingCurrentA || '',
    battSoc: be.stateOfChargePct || '', battSoh: be.stateOfHealthPct || '',
    cellVmax: be.cellVoltageMax || '', cellVmin: be.cellVoltageMin || '',
    cellVdiff: be.cellVoltageDiffMv || '', cellVdiffLimit: be.cellVoltageDiffLimitMv || '',
    cellTmax: be.cellTemperatureMax || '', cellTmin: be.cellTemperatureMin || '',
    cellTempLimit: be.cellTemperatureLimit || '',
    battTemp: be.packTemperatureC || '', ambientTemp: be.ambientTemperatureC || '',
    bmsOk: be.bmsCommunication || '', bmsAlarm: be.bmsAlarmStatus || '',
    bmsAlarmText: be.bmsAlarmText || '', cellBalance: be.cellBalancing || '',
    packComms: be.packCommunication || '',

    battDcCableSize: (wm.batteryDcCable || {}).sizeSqmm || '',
    battDcBreaker: (wm.batteryDcBreaker || {}).ratingAmp || '',

    upsStatus: rec.upsStatus || '', battStatus: rec.batteryStatus || '',
    nextPmDate: rec.nextPmDate || '', customerProject: rec.customerProject || '',
    spareRequired: rec.spareRequired || '', spareDetails: rec.spareDetails || '',

    branchFloor: ss.branchFloor || '', branchFloorOther: ss.branchFloorOther || '',
    ventilation: ss.ventilation || '', acAvailable: ss.acAvailability || '',
    acWorking: ss.acWorking || '',
    waterLeakage: ss.waterLeakage || '', fireExtinguisher: ss.fireExtinguisher || '',
    fireValid: ss.fireExtinguisherValidity || '', housekeeping: ss.housekeeping || '',
    voltR: (pi.ebVoltage || {}).r || '', voltY: (pi.ebVoltage || {}).y || '', voltB: (pi.ebVoltage || {}).b || '',
    load1: (pi.phaseLoadAmp || {}).phase1 || '', load2: (pi.phaseLoadAmp || {}).phase2 || '',
    load3: (pi.phaseLoadAmp || {}).phase3 || '',
    earthAvailable: pi.earthingAvailable || '',
    earthVoltage: (pi.earthingVoltage === 'Not Applicable') ? '' : (pi.earthingVoltage || ''),
    inCableSize: (wm.inputCable || {}).sizeSqmm || '',
    outCableSize: (wm.outputCable || {}).sizeSqmm || '',
    earthCableSize: (wm.earthingCable || {}).sizeSqmm || '',
    inMccbRating: (wm.inputMccb || {}).ratingAmp || '',
    inMccbType: (wm.inputMccb || {}).type || '',
    outMccbRating: (wm.outputMccb || {}).ratingAmp || '',
    outMccbType: (wm.outputMccb || {}).type || '',
    remarkEngineer: (rec.remarks || {}).engineer || '', remarkCustomer: (rec.remarks || {}).customer || ''
  };

  const rows = blankLoadRows();
  (rec.loadCalculation || []).forEach(r => {
    const row = rows.find(x => x.i === r.i && x.type === 'item');
    if (!row) return;
    row.count    = r.count == null ? '' : String(r.count);
    row.watts    = r.watts == null ? '' : String(r.watts);
    row.upsCount = r.countOnUps == null ? '' : String(r.countOnUps);
  });

  const tasks = blankPmTasks();
  (rec.pmTasks || []).forEach(r => {
    const row = tasks.find(x => x.i === r.i && x.type === 'task');
    if (row) row.status = (r.status === 'Not Marked') ? '' : (r.status || '');
  });

  const photos = { site:[], ups:[], battery:[], pmwork:[], safety:[], wire:[] };
  (rec.photos || []).forEach(p => {
    if (!p.dataUrl || !photos[p.section]) return;
    photos[p.section].push({ id:p.id, dataUrl:p.dataUrl, ts:p.timestamp, caption:p.caption || '' });
  });

  return {
    draftId: null, surveyId: rec.surveyId, submitted: false, submittedAt: null,
    startedAt: rec.startedAt || null, step: 'visit',
    siteCode: (rec.site || {}).siteCode || null,
    userId: (rec.submittedBy || {}).userId || null,
    gps: rec.gps || null, loadNA: !rec.loadDetailsAvailable,
    loadRows: rows, pmTasks: tasks, fields: f, photos: photos
  };
}

function editSurvey(rec) {
  showView('survey');
  resetAll();
  state.editingId = rec.surveyId;
  state.revision = (rec.revision || 1) + 1;
  applyDraft(recordToDraft(rec));
  state.surveyId = rec.surveyId;
  paintEditBanner();
  refresh();
  toast(t('Editing') + ' ' + rec.surveyId + ' · ' + t('revision') + ' ' + state.revision);
}

function paintEditBanner() {
  const bar = $('#editBar');
  if (!bar) return;
  bar.style.display = state.editingId ? '' : 'none';
  if (state.editingId)
    $('#editBarText').textContent = t('Editing a submitted checklist') + ' — ' + state.editingId +
      ' · ' + t('revision') + ' ' + state.revision;
}

function cancelEdit() {
  state.editingId = null;
  state.revision = 1;
  resetAll();
  paintEditBanner();
  refresh();
  toast(t('Edit cancelled. Nothing was changed.'));
}

/* ============================================================
   14b. Saved surveys
   ============================================================ */
let appView = 'survey';

let remoteSurveys = [];          // pulled from SharePoint, read-only
let remoteLoadedAt = null;       // when that last succeeded
let remoteLoading = false;
let lastRemoteError = '';
const isEngineer = () => !state.user || state.user.role === 'engineer';

/* HO Admin sees every zone, a Regional Manager their own zone, a Branch Official
   their own branch, a Field Engineer only what they submitted themselves. */
/* A visit belongs to the office of the engineer who made it AND to the office
   that owns the site. The list flow scopes by the site, so the app accepts
   either — otherwise a Regional Manager would lose every visit made in their
   zone by an engineer based in another one. */
function inScope(r) {
  if (!state.user) return false;
  const by = r.submittedBy || {}, s = r.site || {};
  const mine = (a, b) => !!a && a === b;
  switch (state.user.role) {
    case 'admin':    return true;
    case 'regional': return mine(by.zone, state.user.zone) || mine(s.zone, state.user.zone);
    case 'branch':   return mine(by.branch, state.user.branch) || mine(s.branch, state.user.branch);
    default:         return by.userId === state.user.userId ||
                            (r.engineerId && r.engineerId === state.user.userId);
  }
}

/* ---- My PM visits: filters -------------------------------------------------
   One set of filters drives three things: the list on screen, the export, and —
   when SharePoint is connected — what the list flow is asked for. The last is
   what keeps older visits reachable once there are more than the 500 newest. */
const mineFilter = { from:'', to:'', status:'', battery:'', state:'', site:'', issues:false };

const mineFilterActive = () => Object.keys(mineFilter).some(k => !!mineFilter[k]);

// A site code typed in full is sent to SharePoint; anything looser is matched
// on screen only, against what has been loaded.
const exactSiteCode = s => /^[A-Za-z]{2}\d{6,}$/.test((s || '').trim());

function mineFilterQuery() {
  if (!mineFilterActive()) return '';
  const f = mineFilter, q = [];
  if (f.from)    q.push('from='    + encodeURIComponent(f.from));
  if (f.to)      q.push('to='      + encodeURIComponent(f.to));
  if (f.status)  q.push('status='  + encodeURIComponent(f.status));
  if (f.battery) q.push('battery=' + encodeURIComponent(f.battery));
  if (f.state)   q.push('state='   + encodeURIComponent(f.state));
  if (exactSiteCode(f.site)) q.push('site=' + encodeURIComponent(f.site.trim().toUpperCase()));
  if (f.issues)  q.push('issues=1');
  q.push('top=2000');                     // a filtered result is small; let it be complete
  return '&' + q.join('&');
}

function passesMineFilter(r) {
  const f = mineFilter, s = r.site || {};
  const day = r.surveyDate || '';
  if (f.from && (!day || day < f.from)) return false;
  if (f.to && (!day || day > f.to)) return false;
  if (f.status && r.upsStatus !== f.status) return false;
  if (f.battery && r.batteryStatus !== f.battery) return false;
  if (f.state && s.state !== f.state) return false;
  if (f.site) {
    const n = f.site.trim().toLowerCase();
    if (!((s.siteCode || '').toLowerCase().includes(n) || (s.siteName || '').toLowerCase().includes(n)))
      return false;
  }
  if (f.issues && !(r.issues || []).length) return false;
  return true;
}

const mineShown = () => mySurveys().filter(passesMineFilter);

function activeFilterText() {
  const f = mineFilter, bits = [];
  if (f.from)    bits.push(t('From') + ' ' + fmtDate(f.from));
  if (f.to)      bits.push(t('To') + ' ' + fmtDate(f.to));
  if (f.status)  bits.push(t('UPS') + ' ' + t(f.status));
  if (f.battery) bits.push(t('Battery') + ' ' + t(f.battery));
  if (f.state)   bits.push(f.state);
  if (f.site)    bits.push(t('Site') + ' "' + f.site.trim() + '"');
  if (f.issues)  bits.push(t('with observations'));
  return bits.join(' · ');
}

/* States the signed-in person can actually see, so a Regional Manager is not
   offered the whole country. */
function statesInScope() {
  const u = state.user || {};
  return Array.from(new Set(SITE_MASTER.filter(s =>
      u.role === 'regional' ? s.zone === u.zone
    : u.role === 'branch'   ? s.branch === u.branch
    : true).map(s => s.state))).sort();
}

function buildMineFilters() {
  const opt = (v, label, cur) => '<option value="' + esc(v) + '"' + (v === cur ? ' selected' : '') + '>' +
                                 esc(label) + '</option>';
  const st = $('#mfStatus');
  if (st) st.innerHTML = opt('', t('All'), mineFilter.status) +
    ['Healthy','Attention Required','Critical'].map(v => opt(v, t(v), mineFilter.status)).join('');
  const bt = $('#mfBattery');
  if (bt) bt.innerHTML = opt('', t('All'), mineFilter.battery) +
    ['Healthy','Warning','Critical'].map(v => opt(v, t(v), mineFilter.battery)).join('');
  const sw = $('#mfStateWrap'), ss = $('#mfState');
  const states = statesInScope();
  if (sw) sw.style.display = states.length > 1 ? '' : 'none';
  if (ss) ss.innerHTML = opt('', t('All'), mineFilter.state) +
    states.map(v => opt(v, v, mineFilter.state)).join('');
  const set = (id, v) => { const e = $(id); if (e) { if (e.type === 'checkbox') e.checked = !!v; else e.value = v; } };
  set('#mfFrom', mineFilter.from); set('#mfTo', mineFilter.to);
  set('#mfSite', mineFilter.site); set('#mfIssues', mineFilter.issues);
}

function applyMineFilter() {
  const val = id => { const e = $(id); return e ? e.value.trim() : ''; };
  const next = {
    from: val('#mfFrom'), to: val('#mfTo'), status: val('#mfStatus'),
    battery: val('#mfBattery'), state: val('#mfState'), site: val('#mfSite'),
    issues: !!($('#mfIssues') && $('#mfIssues').checked)
  };
  const err = $('#mfErr');
  if (next.from && next.to && next.from > next.to) {
    if (err) { err.style.display = ''; err.textContent = t('The From date is after the To date.'); }
    return;
  }
  if (err) err.style.display = 'none';
  Object.assign(mineFilter, next);
  renderMine();
  if (appView === 'dash') renderDashboard();
  // Ask SharePoint for exactly this, so the answer is complete rather than
  // whatever happened to be among the newest 500.
  if (CONFIG.listUrl && navigator.onLine) fetchAllSurveys(false);
}

function clearMineFilter() {
  Object.keys(mineFilter).forEach(k => { mineFilter[k] = k === 'issues' ? false : ''; });
  buildMineFilters();
  const err = $('#mfErr'); if (err) err.style.display = 'none';
  renderMine();
  if (appView === 'dash') renderDashboard();
  if (CONFIG.listUrl && navigator.onLine) fetchAllSurveys(false);
}

function paintFilterLines() {
  const txt = activeFilterText();
  const line = (id, lead) => {
    const el = $(id); if (!el) return;
    if (!txt) { el.style.display = 'none'; el.innerHTML = ''; return; }
    el.style.display = '';
    el.innerHTML = esc(lead) + ' <b>' + esc(txt) + '</b>' +
      '<button type="button" data-clear-filter="1">' + esc(t('Clear filters')) + '</button>';
  };
  line('#mineFilterLine', t('Filtered:'));
  line('#dashFilterLine', t('Figures below are for filtered visits only:'));
}

function mySurveys() {
  const all = storedSurveys();
  const local = all.filter(inScope);
  // A survey already held on this device wins over the SharePoint copy of itself.
  const here = {};
  local.forEach(r => { here[r.surveyId] = true; });
  return local.concat(remoteSurveys.filter(r => !here[r.surveyId])).reverse();
}

const fetchLabel = () => t(isEngineer() ? 'Load my PM visits from SharePoint'
                                       : 'Load all PM visits from SharePoint');

/* Reads surveys back from SharePoint through the list flow. The flow filters by
   role, and inScope() applies the same rule again to whatever comes back — so a
   field engineer gets their own work and nobody else's. */
async function fetchAllSurveys(quiet) {
  if (!CONFIG.listUrl) {
    if (!quiet) toast(t('No SharePoint list flow is configured on this build.'));
    return;
  }
  if (remoteLoading) return;
  remoteLoading = true;
  const btn = $('#btnFetchAll');
  if (btn) { btn.disabled = true; btn.textContent = t('Loading from SharePoint…'); }
  try {
    const sep = CONFIG.listUrl.indexOf('?') === -1 ? '?' : '&';
    const url = CONFIG.listUrl + sep + 'role=' + encodeURIComponent(state.user.role) +
                '&userId=' + encodeURIComponent(state.user.userId || '') +
                '&branch=' + encodeURIComponent(state.user.branch || '') +
                '&zone=' + encodeURIComponent(state.user.zone || '') +
                mineFilterQuery();
    const res = await fetch(url, { method:'GET' });
    if (!res.ok) throw new Error('flow returned ' + res.status);
    const data = await res.json();
    const rows = Array.isArray(data) ? data : (data.value || data.surveys || []);
    remoteSurveys = rows.map(r => {
      // The list keeps the whole visit in one Payload column. RawPayload is
      // still accepted so a flow imported from an older package keeps working.
      const raw = typeof r === 'string' ? r : (r.Payload || r.RawPayload || '');
      const payload = raw ? JSON.parse(raw) : r;
      return Object.assign({}, payload, { syncStatus:'synced', fromSharePoint:true });
    }).filter(r => r && r.surveyId && inScope(r));
    remoteLoadedAt = new Date();
    lastRemoteError = '';
    renderMine();
    if (appView === 'dash') renderDashboard();
    renderDiagnostics();
    if (!quiet) toast(remoteSurveys.length + ' ' + t('PM visits loaded from SharePoint.') +
                      (mineFilterActive() ? ' ' + t('(filtered)') : ''));
  } catch (e) {
    lastRemoteError = e.message;
    renderMine();
    if (!quiet) toast(t('Could not reach SharePoint.') + ' ' + e.message);
  } finally {
    remoteLoading = false;
    if (btn) { btn.disabled = false; btn.textContent = fetchLabel(); }
  }
}

/* Pull the person's surveys as soon as they sign in, so nobody has to know to
   press a button to see their own work. Quiet: no toast, and a failure simply
   leaves the manual button in place. */
function autoLoadSurveys() {
  if (!CONFIG.listUrl || !state.user || !navigator.onLine) return;
  setTimeout(() => fetchAllSurveys(true), 400);
}

function showView(v) {
  if (v === 'dash' && !isAdmin()) v = 'survey';
  appView = v;
  $$('#viewTabs button').forEach(b => b.setAttribute('aria-selected', String(b.dataset.view === v)));
  $('#surveyPanel').style.display = v === 'survey' ? '' : 'none';
  $('#minePanel').style.display   = v === 'mine' ? '' : 'none';
  $('#dashPanel').style.display   = v === 'dash' ? '' : 'none';
  $('#stepper').style.display     = v === 'survey' ? '' : 'none';
  $('.bottomnav').style.display   = v === 'survey' ? '' : 'none';
  if (v === 'dash') { buildDashFilters(); renderDashboard(); }
  if (v === 'mine') { buildMineFilters(); renderMine(); renderDiagnostics(); }
  if (v === 'dash') paintFilterLines();
  if ((v === 'mine' || v === 'dash') && !remoteLoadedAt && !lastRemoteError) autoLoadSurveys();
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

function storageUsedKB() {
  try {
    let n = 0;
    for (let i = 0; i < LS.length; i++) {
      const k = LS.key(i);
      n += (k.length + (LS.getItem(k) || '').length);
    }
    return Math.round(n / 512);   // UTF-16, two bytes a character
  } catch (e) { return -1; }
}

function renderDiagnostics() {
  const box = $('#diagBox');
  if (!box) return;
  const all = storedSurveys();
  const lines = [
    [t('App version'), APP_VERSION],
    [t('Signed in as'), state.user ? state.user.userId + ' · ' + t(roleLabel(state.user.role)) : '—'],
    [t('Can see'), state.user ? t(roleScope(state.user.role)) +
       (state.user.role === 'regional' ? ' (' + (state.user.zone || '—') + ')'
      : state.user.role === 'branch'   ? ' (' + (state.user.branch || '—') + ')' : '') : '—'],
    [t('PM visits stored on this device'), String(all.length)],
    [t('Shown in this list'), String(mySurveys().length)],
    [t('Device storage used'), storageUsedKB() < 0 ? '—' : storageUsedKB() + ' KB'],
    [t('Submit flow'), CONFIG.flowUrl ? t('configured') : t('not configured — device only')],
    [t('List flow'), CONFIG.listUrl ? t('configured') : t('not configured — device only')],
    [t('Photo flow'), CONFIG.photoUrl ? t('configured') : t('not configured — device only')],
    [t('Sign-in directory'), CONFIG.authUrl ? t('SharePoint') : t('bundled user list')],
    [t('Loaded from SharePoint'), remoteLoadedAt ? remoteSurveys.length + ' · ' + remoteLoadedAt.toLocaleTimeString()
       : (lastRemoteError || '—')],
    [t('Last start-up error'), lastBootError || '—'],
    [t('Last storage error'), lastStoreError || '—'],
    [t('Last send error'), (all.filter(r => r.syncError).slice(-1)[0] || {}).syncError || '—']
  ];
  box.innerHTML = lines.map(l =>
    '<div class="r"><span>' + esc(l[0]) + '</span><b>' + esc(l[1]) + '</b></div>').join('');
}

function renderMine() {
  const all = mySurveys();
  const list = all.filter(passesMineFilter);
  $('#mineCount').textContent = all.length;
  $('#mineBig').textContent = mineFilterActive() ? list.length + ' / ' + all.length : list.length;
  paintFilterLines();
  const titleEl = $('#mineTitle'), scopeEl = $('#mineScopeLine');
  const role = state.user ? state.user.role : 'engineer';
  const scopeText = {
    admin:    'Every zone — all PM visits',
    regional: 'Zone',
    branch:   'Branch',
    engineer: 'Submitted by you'
  }[role] || '';
  if (titleEl) titleEl.textContent = t(role === 'engineer' ? 'My PM visits' : 'PM reports');
  if (scopeEl) scopeEl.textContent =
    role === 'regional' ? t('Zone') + ' ' + (state.user.zone || '—')
  : role === 'branch'   ? t('Branch') + ' ' + (state.user.branch || '—')
  : t(scopeText);
  if (!titleEl) return;
  const fetchBtn = $('#btnFetchAll');
  if (fetchBtn) {
    fetchBtn.style.display = CONFIG.listUrl ? '' : 'none';
    if (!remoteLoading) fetchBtn.textContent = remoteLoadedAt ? t('Refresh from SharePoint') : fetchLabel();
  }
  const rl = $('#remoteLine');
  if (rl) {
    rl.style.display = CONFIG.listUrl ? '' : 'none';
    rl.textContent = remoteLoading ? t('Loading from SharePoint…')
      : remoteLoadedAt ? t('Loaded from SharePoint at') + ' ' + remoteLoadedAt.toLocaleTimeString()
      : lastRemoteError ? t('Could not reach SharePoint.') + ' ' + lastRemoteError
      : '';
  }
  const ex = $('#btnMineExportAll');
  ex.style.display = list.length ? '' : 'none';
  ex.textContent = mineFilterActive() ? t('Export shown visits') : t('Export all visits');

  const pending = pendingSurveys().length;
  const btn = $('#btnSyncNow');
  if (btn) {
    btn.style.display = CONFIG.flowUrl ? '' : 'none';
    btn.textContent = pending ? t('Send') + ' ' + pending + ' ' + t('pending to SharePoint') : t('Everything sent');
    btn.disabled = !pending || syncing;
  }
  const line = $('#syncLine');
  if (!line) return renderMineRows(list);
  line.style.display = CONFIG.flowUrl ? '' : 'none';
  line.textContent = CONFIG.flowUrl
    ? (pending ? t('PM visits send automatically. These are waiting for a connection.')
               : t('All PM visits on this device have reached SharePoint.'))
    : '';
  renderMineRows(list);
}

function renderMineRows(list) {
  if (!list.length && mineFilterActive()) {
    $('#mineList').innerHTML = '<div class="card"><div class="cbody"><div class="empty-state">' +
      esc(t('No PM visits match these filters.')) + '</div></div></div>';
    return;
  }
  if (!list.length) {
    $('#mineList').innerHTML = '<div class="card"><div class="cbody"><div class="empty-state">' +
      esc(t('No PM checklists submitted from this device yet.')) +
      (CONFIG.listUrl ? '<br>' + esc(t('Use the button above to load them from SharePoint.')) : '') +
      '</div></div></div>';
    return;
  }

  $('#mineList').innerHTML = list.map(r => {
    const s = r.site || {};
    const photos = (r.photos || []).length;
    const issues = (r.issues || []).length;
    const health = r.upsStatus || '';
    const healthCls = health === 'Critical' ? 'bad' : health === 'Healthy' ? 'ok' : 'warn';
    const tt = r.pmTaskTotals || {};
    const sync = { synced:['ok','Sent to SharePoint'], pending:['warn','Waiting to send'],
                   local:['na','On this device'] }[r.syncStatus || 'local'] || ['na','On this device'];
    return '<div class="srow">' +
      '<div class="top"><div><b>' + esc(s.siteCode || '—') + ' · ' + esc(s.siteName || '') + '</b>' +
        '<span class="sid">' + esc(r.surveyId || '') + '</span></div>' +
        '<span class="when">' + esc(fmtDate(r.surveyDate)) +
          '<br><span class="tag ' + sync[0] + '">' + esc(t(sync[1])) + '</span></span></div>' +
      '<div class="facts">' +
        (isEngineer() ? '' :
          '<div><span>' + esc(t('Field engineer')) + '</span><b>' +
          esc((r.submittedBy || {}).name || r.engineerName || r.engineerId || '—') + '</b></div>') +
        '<div><span>' + esc(t('UPS status')) + '</span><b>' +
          (health ? '<span class="tag ' + healthCls + '">' + esc(t(health)) + '</span>' : '—') + '</b></div>' +
        '<div><span>' + esc(t('Activities')) + '</span><b>' +
          (tt.total ? (tt.done || 0) + '/' + tt.total : '—') + '</b></div>' +
        '<div><span>' + esc(t('Observations')) + '</span><b>' + issues + '</b></div>' +
        '<div><span>' + esc(t('Photographs')) + '</span><b>' + photos + '</b></div>' +
      '</div>' +
      '<div class="acts">' +
        '<button type="button" class="prim" data-survey="' + esc(r.surveyId) + '" data-act="survey">' +
          esc(t('PM Report')) + '</button>' +
        '<button type="button" data-survey="' + esc(r.surveyId) + '" data-act="load">' +
          esc(t('Load Calculation Report')) + '</button>' +
        '<button type="button" data-survey="' + esc(r.surveyId) + '" data-act="csv">' +
          esc(t('Export CSV')) + '</button>' +
        (r.fromSharePoint ? '' :
          '<button type="button" data-survey="' + esc(r.surveyId) + '" data-act="edit">' +
          esc(t('Edit checklist')) + '</button>') +
      '</div>' +
      ((r.revision || 1) > 1 ? '<div class="note">' + esc(t('revision') + ' ' + r.revision) + '</div>' : '') +
      (r.fromSharePoint ? '<div class="note">' + esc(t('From SharePoint — open or export only.')) + '</div>' : '') +
      (r.photosDropped ? '<div class="note">' + esc(t('Photographs were not kept on this device for this visit.')) + '</div>' : '') +
      (r.syncError ? '<div class="note">' + esc(r.syncError) + '</div>' : '') +
    '</div>';
  }).join('');
}

/* ============================================================
   14c. HO Admin dashboard
   ------------------------------------------------------------
   Every site in the master measured against the surveys received:
   which have been visited, which are still waiting, and what was
   flagged at the ones that were.
   ============================================================ */
const isAdmin = () => !!state.user && state.user.role === 'admin';
let dashOpen = {};          // which state rows are expanded
let dashFilters = { q:'', zone:'', status:'' };

/* One survey per site — the newest revision wins, so an edited survey
   replaces the version it corrected rather than counting twice. */
/* The dashboard follows the same filters as the list, applied to device and
   SharePoint records alike, so its counts describe exactly what is filtered —
   "PM completed" for November means visits made in November. */
function surveysBySite() {
  const best = {};
  mineShown().forEach(r => {
    const code = (r.site || {}).siteCode;
    if (!code) return;
    const cur = best[code];
    if (!cur) { best[code] = r; return; }
    const newer = (r.revision || 1) > (cur.revision || 1) ||
                  String(r.submittedAt || '') > String(cur.submittedAt || '');
    if (newer) best[code] = r;
  });
  return best;
}

function dashboardModel() {
  const done = surveysBySite();
  const q = dashFilters.q.trim().toLowerCase();
  const states = {};
  let totals = { total:0, completed:0, pending:0, issues:0, sitesWithIssues:0,
                 critical:0, attention:0, healthy:0 };
  const today = todayISO();

  SITE_MASTER.forEach(s => {
    if (dashFilters.zone && s.zone !== dashFilters.zone) return;
    const survey = done[s.siteCode] || null;
    const status = survey ? 'completed' : 'pending';
    if (q && !(s.siteCode.toLowerCase().includes(q) || s.siteName.toLowerCase().includes(q) ||
               s.state.toLowerCase().includes(q) || (s.branch || '').toLowerCase().includes(q))) return;

    const issues = survey ? (survey.issues || []) : [];
    const health = survey ? (survey.upsStatus || '') : '';

    const f = dashFilters.status;
    if (f === 'completed' || f === 'pending') { if (f !== status) return; }
    else if (f === 'critical')  { if (health !== 'Critical') return; }
    else if (f === 'attention') { if (health !== 'Attention Required') return; }

    const st = states[s.state] || (states[s.state] = {
      state:s.state, total:0, completed:0, pending:0, issues:0, critical:0, rows:[] });
    st.total++; totals.total++;
    if (survey) { st.completed++; totals.completed++; } else { st.pending++; totals.pending++; }
    st.issues += issues.length; totals.issues += issues.length;
    if (issues.length) totals.sitesWithIssues++;
    if (health === 'Critical')           { st.critical++; totals.critical++; }
    else if (health === 'Attention Required') totals.attention++;
    else if (health === 'Healthy')            totals.healthy++;

    st.rows.push({ site:s, survey:survey, issues:issues, health:health });
  });

  // Sites that flagged something come first, then the ones still to visit, then
  // the clean completed ones — the order an admin chasing work needs.
  // Critical first, then anything flagged, then still-to-visit, then clean.
  const rank = r => r.health === 'Critical' ? 0
                  : r.issues.length ? 1
                  : r.survey ? 3 : 2;
  const list = Object.values(states).sort((a,b) =>
    b.critical - a.critical || b.issues - a.issues || b.pending - a.pending ||
    a.state.localeCompare(b.state));
  list.forEach(st => st.rows.sort((a,b) =>
    rank(a) - rank(b) || a.site.siteName.localeCompare(b.site.siteName)));
  return { list, totals };
}

function renderDashboard() {
  if (!$('#dashPanel')) return;
  const m = dashboardModel(), tt = m.totals;
  const pct = tt.total ? Math.round(tt.completed / tt.total * 100) : 0;

  $('#dashKpis').innerHTML = [
    ['Sites under PM', tt.total, ''],
    ['PM completed', tt.completed, 'done'],
    ['PM pending', tt.pending, 'wait'],
    ['UPS critical', tt.critical, 'bad'],
    ['Coverage', pct + '%', '']
  ].map(k => '<div class="kpi ' + k[2] + '"><span>' + esc(t(k[0])) + '</span><b>' + esc(String(k[1])) + '</b></div>').join('');

  const loadBtn = $('#btnDashLoad');
  if (loadBtn) loadBtn.style.display = CONFIG.listUrl ? '' : 'none';

  if (!m.list.length) {
    $('#dashList').innerHTML = '<div class="card"><div class="cbody"><div class="empty-state">' +
      esc(t('No sites match these filters.')) + '</div></div></div>';
    return;
  }

  $('#dashList').innerHTML = m.list.map(st => {
    const p = st.total ? Math.round(st.completed / st.total * 100) : 0;
    const rows = st.rows.map(r => {
      const s = r.site, sv = r.survey;
      return '<div class="siterow">' +
        '<div class="who"><b>' + esc(s.siteCode) + ' · ' + esc(s.siteName) + '</b>' +
          '<span>' + esc(s.state) + ' · ' + esc(s.branch || '—') + ' · ' + esc(s.upsCapacity) + '</span>' +
          (sv ? '<span>' + esc(fmtDate(sv.surveyDate)) + ' · ' + esc(sv.engineerName || '—') +
                ((sv.revision || 1) > 1 ? ' · ' + esc(t('revision') + ' ' + sv.revision) : '') + '</span>' : '') +
        '</div>' +
        '<span class="st tag ' +
          (!sv ? 'warn' : r.health === 'Critical' ? 'bad' : r.health === 'Healthy' ? 'ok' : 'warn') + '">' +
          esc(t(!sv ? 'PM pending' : (r.health || 'PM completed'))) + '</span>' +
        (sv ? '<button type="button" class="open" data-dashopen="' + esc(sv.surveyId) + '">' +
              esc(t('Report')) + '</button>' : '') +
        (r.issues.length
          ? '<div class="issues"><b>' + esc(t('Observations')) + ' (' + r.issues.length + ')</b>' +
            r.issues.map(i => '• ' + esc(t(i))).join('<br>') + '</div>'
          : (sv ? '' : '')) +
      '</div>';
    }).join('');

    return '<div class="strow"' + (dashOpen[st.state] ? ' open' : '') + '>' +
      '<div class="head" data-dashstate="' + esc(st.state) + '">' +
        '<span class="plus">' + (dashOpen[st.state] ? '−' : '+') + '</span>' +
        '<span class="stname">' + esc(st.state) + '</span>' +
        '<div class="nums">' +
          '<div><span>' + esc(t('Sites')) + '</span><b>' + st.total + '</b></div>' +
          '<div class="c"><span>' + esc(t('Done')) + '</span><b>' + st.completed + '</b></div>' +
          '<div class="p"><span>' + esc(t('Pending')) + '</span><b>' + st.pending + '</b></div>' +
          '<div class="i"><span>' + esc(t('Observations')) + '</span><b>' + st.issues + '</b></div>' +
          '<div class="i"><span>' + esc(t('Critical')) + '</span><b>' + st.critical + '</b></div>' +
        '</div>' +
      '</div>' +
      '<div class="meter"><i style="width:' + p + '%"></i></div>' +
      '<div class="sitelist">' + rows + '</div>' +
    '</div>';
  }).join('');
}

function buildDashFilters() {
  const z = $('#dashZone'), s = $('#dashStatus');
  if (!z) return;
  const zones = [];
  SITE_MASTER.forEach(x => { if (x.zone && zones.indexOf(x.zone) === -1) zones.push(x.zone); });
  zones.sort();
  z.innerHTML = '<option value="">' + esc(t('All zones')) + '</option>' +
    zones.map(x => '<option value="' + esc(x) + '">' + esc(x) + '</option>').join('');
  z.value = dashFilters.zone;
  s.innerHTML = '<option value="">' + esc(t('All statuses')) + '</option>' +
    '<option value="completed">' + esc(t('Visit completed')) + '</option>' +
    '<option value="pending">' + esc(t('Visit pending')) + '</option>' +
    '<option value="critical">' + esc(t('UPS critical')) + '</option>' +
    '<option value="attention">' + esc(t('UPS attention required')) + '</option>';
  s.value = dashFilters.status;
}

function exportDashboard() {
  const m = dashboardModel();
  const rows = [];
  m.list.forEach(st => st.rows.forEach(r => {
    const s = r.site, sv = r.survey;
    rows.push({
      'State': s.state, 'Zone': s.zone, 'Branch': s.branch,
      'Site code': s.siteCode, 'Site name': s.siteName,
      'UPS capacity': s.upsCapacity,
      'PM status': sv ? 'Completed' : 'Pending',
      'UPS status': sv ? (sv.upsStatus || '') : '',
      'PM ID': sv ? sv.surveyId : '', 'Revision': sv ? (sv.revision || 1) : '',
      'Visit date': sv ? sv.surveyDate : '',
      'Engineer': sv ? sv.engineerName : '', 'Engineer code': sv ? sv.engineerId : '',
      'Activities done': sv && sv.pmTaskTotals ? sv.pmTaskTotals.done : '',
      'Activities not done': sv && sv.pmTaskTotals ? sv.pmTaskTotals.notDone : '',
      'Observation count': r.issues.length, 'Observations': r.issues.join(' | ')
    });
  }));
  if (!rows.length) { toast(t('No sites match these filters.')); return; }
  download('pm-status-' + todayISO().replace(/-/g,'') + '.csv', toCSV(rows), 'text/csv');
  toast(rows.length + ' ' + t('rows exported.'));
}

/* ============================================================
   15. User login
   ------------------------------------------------------------
   Users come from USER_MASTER (user-master.js). This is a
   device-side check suitable for a field app that runs without a
   server. Move authenticate() to a server call when the backend
   goes live.
   ============================================================ */
function findUser(id) {
  const key = String(id || '').trim().toLowerCase();
  return USER_MASTER.find(u => String(u.userId).trim().toLowerCase() === key) || null;
}

function sessionUser(u) {
  return { userId:u.userId, name:u.name, role:u.role || 'engineer', branch:u.branch || '',
           zone:u.zone || '', designation:u.designation || '',
           managerCode:u.managerCode || '', managerName:u.managerName || '' };
}

/* The role always comes from the directory, never from the page. The picker only
   has to agree with it, so a wrong choice is caught and named plainly. */
function checkRole(user, role) {
  if (role && (user.role || 'engineer') !== role)
    return { ok:false, msg:'This employee code is registered as ' + roleLabel(user.role || 'engineer') +
                           '. Choose that role and sign in again.' };
  return { ok:true, user: user };
}

/* ---- offline re-entry ----------------------------------------------------
   A phone that has signed in once against SharePoint keeps a salted SHA-256 of
   that password so the same person can get back in with no signal. The password
   itself is never written to the device. */
async function hashPassword(userId, pwd, salt) {
  if (!(window.crypto && crypto.subtle)) return null;
  const data = new TextEncoder().encode(salt + '|' + String(userId).toLowerCase() + '|' + pwd);
  const buf = await crypto.subtle.digest('SHA-256', data);
  return Array.from(new Uint8Array(buf)).map(b => b.toString(16).padStart(2,'0')).join('');
}

function authCache() { try { return JSON.parse(LS.getItem(CONFIG.authCacheKey) || '{}'); } catch (e) { return {}; } }

async function rememberCredentials(user, pwd) {
  try {
    const cache = authCache();
    if (!cache.salt) cache.salt = Math.random().toString(36).slice(2) + Date.now().toString(36);
    const hash = await hashPassword(user.userId, pwd, cache.salt);
    if (!hash) return;
    cache.users = cache.users || {};
    cache.users[String(user.userId).toLowerCase()] = { hash:hash, user:user, at:new Date().toISOString() };
    LS.setItem(CONFIG.authCacheKey, JSON.stringify(cache));
  } catch (e) {}
}

async function authenticateOffline(id, pwd) {
  const cache = authCache();
  const entry = (cache.users || {})[String(id).trim().toLowerCase()];
  if (!entry || !cache.salt) return null;
  const hash = await hashPassword(entry.user.userId, pwd, cache.salt);
  if (!hash || hash !== entry.hash) return { ok:false, msg:'Wrong password. Try again.' };
  return { ok:true, user: entry.user, offline:true };
}

/* Bundled list — used when no directory flow is configured, and as nothing more
   than a fallback once one is. */
function authenticateLocal(id, pwd) {
  const u = findUser(id);
  if (!u) return { ok:false, msg:'No user found with that ID. Check the employee code.' };
  if (u.active === false) return { ok:false, msg:'This user is not active. Contact the regional office.' };
  if (String(u.password) !== String(pwd)) return { ok:false, msg:'Wrong password. Try again.' };
  return { ok:true, user: sessionUser(u) };
}

async function authenticate(id, pwd, role) {
  id = String(id || '').trim();

  if (!CONFIG.authUrl) {
    const r = authenticateLocal(id, pwd);
    return r.ok ? checkRole(r.user, role) : r;
  }

  try {
    const res = await fetch(CONFIG.authUrl, {
      method: 'POST',
      headers: { 'Content-Type': CONFIG.flowContentType },   // text/plain, so no CORS preflight
      body: JSON.stringify({ userId: id, password: pwd })
    });
    if (!res.ok && res.status !== 401)
      throw new Error('directory returned ' + res.status);

    const text = await res.text();
    let data = {};
    try { data = JSON.parse(text); } catch (e) { throw new Error('directory sent an unreadable reply'); }

    if (!data.ok)
      return { ok:false, msg: data.message || 'No user found with that ID. Check the employee code.' };

    const user = sessionUser(data.user || {});
    if (!user.userId) return { ok:false, msg:'The directory returned a record with no employee code.' };
    await rememberCredentials(user, pwd);
    return checkRole(user, role);

  } catch (e) {
    // The directory is unreachable. Let someone who has signed in on this phone
    // before back in, and say plainly what happened to anyone who has not.
    const cached = await authenticateOffline(id, pwd);
    if (cached && cached.ok) {
      const r = checkRole(cached.user, role);
      if (r.ok) r.offline = true;
      return r;
    }
    if (cached && !cached.ok) return cached;

    const local = findUser(id) ? authenticateLocal(id, pwd) : null;
    if (local && local.ok) return checkRole(local.user, role);

    return { ok:false, msg:'Cannot reach the user directory, and this phone has no signed-in record yet. Connect once and try again.' };
  }
}

function saveSession(user, remember) {
  try { LS.setItem(CONFIG.sessionKey, JSON.stringify({ user, at:new Date().toISOString(), remember:!!remember })); } catch (e) {}
}
function readSession() { try { return JSON.parse(LS.getItem(CONFIG.sessionKey) || 'null'); } catch (e) { return null; } }
function clearSession() { try { LS.removeItem(CONFIG.sessionKey); } catch (e) {} }

function showLogin(msg) {
  $('#loginView').classList.add('show');
  $('#app').style.display = 'none';
  $('#reportView').classList.remove('show');
  showLoginMsg(msg || '');
  setTimeout(() => $('#loginUser').focus(), 120);
}
function showLoginMsg(m) {
  const el = $('#loginMsg');
  el.textContent = m; el.classList.toggle('show', !!m);
}

function stampUser() {
  if (!state.user) return;
  const n = $('#engineerName'), i = $('#engineerId');
  n.value = state.user.name;   state.fields.engineerName = state.user.name;
  i.value = state.user.userId; state.fields.engineerId  = state.user.userId;
}

function enterApp(user) {
  state.user = user;
  $('#loginView').classList.remove('show');
  $('#app').style.display = '';
  $('#userChip').textContent = user.name + ' · ' + t(roleLabel(user.role)) +
    (user.branch ? ' · ' + user.branch : '');
  $('#userChipWrap').style.display = '';
  $('#btnExportAll').style.display = (user.role === 'engineer') ? 'none' : '';
  $('#tabDash').style.display = (user.role === 'admin') ? '' : 'none';
  $$('.pbtn, .clearbtn').forEach(b => b.disabled = false);
  siteScope = 'branch';
  stateFilterValue = '';
  buildStateFilter();
  paintScope();
  stampUser();
  showView('survey');
  measureBar();
  refresh();
  autoLoadSurveys();
}

let selectedRole = '';

function paintRolePicker() {
  const box = $('#rolePicker');
  if (!box) return;
  box.innerHTML = ROLES.map(r =>
    '<button type="button" data-role="' + r.id + '" aria-pressed="' + (selectedRole === r.id) + '">' +
      '<b>' + esc(t(r.label)) + '</b><span>' + esc(t(r.scope)) + '</span>' +
    '</button>').join('');
}

let signingIn = false;

async function doLogin() {
  if (signingIn) return;
  const id = $('#loginUser').value, pwd = $('#loginPass').value;
  if (!selectedRole) { showLoginMsg(t('Choose your role to continue.')); return; }
  if (!id.trim()) { showLoginMsg(t('Enter your user ID.')); return; }

  const btn = $('#btnLogin');
  signingIn = true;
  if (CONFIG.authUrl) { btn.disabled = true; btn.textContent = t('Checking…'); }

  let r;
  try { r = await authenticate(id, pwd, selectedRole); }
  finally {
    signingIn = false;
    btn.disabled = false;
    btn.textContent = t('Sign in');
  }

  if (!r.ok) { showLoginMsg(t(r.msg)); return; }
  saveSession(r.user, $('#loginRemember').checked);
  showLoginMsg('');
  $('#loginPass').value = '';
  enterApp(r.user);
  if (r.offline) toast(t('Signed in from this phone\'s saved record — the directory was unreachable.'));

  const d = loadDraftObject();
  if (d && d.userId && d.userId !== r.user.userId) {
    try { LS.removeItem(CONFIG.draftKey); } catch (e) {}
    saveEnabled = true;
    toast(t('Welcome') + ', ' + r.user.name.split(' ')[0] + '.');
  } else if (!offerDraft()) {
    saveEnabled = true;
    toast(t('Welcome') + ', ' + r.user.name.split(' ')[0] + '.');
  }
}

function doLogout() {
  if (!state.submitted && (state.site || Object.keys(state.fields).length > 2)) saveDraft(true);
  clearSession();
  state.user = null;
  $('#userChipWrap').style.display = 'none';
  showLogin('Signed out. Your draft is saved on this device.');
}

/* ============================================================
   16. Refresh + wiring
   ============================================================ */
function refresh() {
  renderReco();
  renderCompare();
  renderIssues();
  renderTracker();
  calcTasks();
  calcInspections('physical');
  calcInspections('safety');
  paintPackSummary();
  paintBattSummary();
  paintBackupVerdict();
  paintEarthVerdict();
  renderPhotoSummary();
  paintStepper();
  paintHeader();
  $('#mineCount').textContent = mySurveys().length;
  queueSave();
}

function registerServiceWorker() {
  if (!('serviceWorker' in navigator)) return;
  if (location.protocol !== 'http:' && location.protocol !== 'https:') return;  // not on file://
  navigator.serviceWorker.register('sw.js').catch(() => {});
}

function applyBranding() {
  $('#hdrLogo').src = LOGO_FULL;
  $('#loginLogo').src = LOGO_FULL;
  $('#loginBanner').src = BANNER;
  const icon = document.createElement('link');
  icon.rel = 'icon'; icon.href = LOGO_ICON;
  document.head.appendChild(icon);
}

function wireButtons() {
  on('#btnPrev','click', () => moveStep(-1));
  on('#btnNext','click', () => { validateSection(state.step, true, false); moveStep(1); });
  on('#btnSaveDraft','click', () => saveDraft(false));
  on('#btnSubmit','click', openConfirm);
  on('#btnCancelSubmit','click', () => $('#confirmModal').classList.remove('show'));
  on('#btnConfirmSubmit','click', doSubmit);
  on('#btnViewReport','click', () => showReport());
  on('#btnBackToSurvey','click', hideReport);
  on('#btnPrint','click', () => window.print());
  $('#reportTabs').addEventListener('click', e => {
    const b = e.target.closest('[data-tab]');
    if (b) showReportTab(b.dataset.tab);
  });
  $$('.langtoggle').forEach(box => box.addEventListener('click', e => {
    const b = e.target.closest('[data-lang]');
    if (b) setLang(b.dataset.lang);
  }));
  on('#btnPdf','click', () => { toast('Choose "Save as PDF" as the printer destination.'); setTimeout(() => window.print(), 700); });
  on('#btnExportCsv','click', () => exportCurrent('csv'));
  on('#btnExportJson','click', () => exportCurrent('json'));
  on('#btnExportAll','click', exportAll);
  on('#btnExportDone','click', () => exportCurrent('csv'));
  on('#btnGps','click', captureGps);
  ['#btnNewSurvey','#btnNewSurvey2'].forEach(sel =>
    on(sel,'click', () => { hideReport(); resetAll(); refresh(); toast(t('New PM checklist started.')); }));

  document.addEventListener('click', e => {
    const b = e.target.closest('[data-clear]');
    if (!b || b.disabled) return;
    pendingClear = b.dataset.clear;
    $('#clearWhat').textContent = t(SECTION_TITLE[pendingClear] || pendingClear);
    $('#clearModal').classList.add('show');
  });
  on('#btnClearCancel','click', () => $('#clearModal').classList.remove('show'));
  on('#btnClearConfirm','click', () => {
    $('#clearModal').classList.remove('show');
    if (pendingClear) clearSection(pendingClear);
    pendingClear = null;
  });

  $('#stepper').addEventListener('click', e => {
    const b = e.target.closest('[data-goto]');
    if (b) gotoStep(b.dataset.goto);
  });

  on('#btnLogin','click', doLogin);
  $('#rolePicker').addEventListener('click', e => {
    const b = e.target.closest('[data-role]');
    if (!b) return;
    selectedRole = b.dataset.role;
    paintRolePicker();
    showLoginMsg('');
    $('#loginUser').focus();
  });
  on('#btnLogout','click', doLogout);
  on('#loginPass','keydown', e => { if (e.key === 'Enter') doLogin(); });
  on('#loginUser','keydown', e => { if (e.key === 'Enter') $('#loginPass').focus(); });
  on('#btnShowPass','click', () => {
    const p = $('#loginPass'), show = p.type === 'password';
    p.type = show ? 'text' : 'password';
    $('#btnShowPass').textContent = t(show ? 'Hide' : 'Show');
  });

  window.addEventListener('beforeunload', () => { if (!state.submitted) saveDraft(true); });
  window.addEventListener('beforeprint', () => { if (!$('#reportBody').innerHTML.trim()) buildReport(); });
  $('#viewTabs').addEventListener('click', e => {
    const b = e.target.closest('[data-view]');
    if (b) showView(b.dataset.view);
  });
  $('#mineList').addEventListener('click', e => {
    const b = e.target.closest('[data-survey]');
    if (!b) return;
    const rec = mySurveys().find(x => x.surveyId === b.dataset.survey);
    if (!rec) { toast(t('That checklist is no longer on this device.')); return; }
    if (b.dataset.act === 'edit') {
      if (rec.fromSharePoint) { toast(t('From SharePoint — open or export only.')); return; }
      editSurvey(rec);
      return;
    }
    if (b.dataset.act === 'csv') {
      download((rec.surveyId || 'site-survey') + '.csv', toCSV([flattenSurvey(rec)]), 'text/csv');
      toast(t('Data exported as') + ' ' + rec.surveyId + '.csv');
    } else {
      reportTab = (b.dataset.act === 'load') ? 'load' : 'survey';
      showReport(rec);
    }
  });
  on('#btnMineExportAll','click', exportAll);
  on('#btnMfApply','click', applyMineFilter);
  on('#btnMfClear','click', clearMineFilter);
  ['#mfSite'].forEach(id => { const e = $(id);
    if (e) e.addEventListener('keydown', ev => { if (ev.key === 'Enter') applyMineFilter(); }); });
  document.addEventListener('click', e => {
    if (e.target.closest('[data-clear-filter]')) clearMineFilter();
  });
  on('#btnFetchAll','click', fetchAllSurveys);
  on('#btnAllDone','click', () => markAllTasks('Done'));
  on('#btnClearTasks','click', () => markAllTasks(''));
  $('#taskList').addEventListener('click', e => {
    const b = e.target.closest('.tbtn');
    if (b && !b.disabled) setTask(+b.dataset.i, b.dataset.v);
  });

  // Battery inspections: one delegated handler covers both lists.
  document.addEventListener('click', e => {
    const b = e.target.closest('[data-insp-i]');
    if (b && !b.disabled) setInspection(+b.dataset.inspI, b.dataset.v);
    const del = e.target.closest('[data-pack-del]');
    if (del) removePack(+del.dataset.packDel);
  });
  document.addEventListener('input', e => {
    const r = e.target.closest('[data-insp-remark]');
    if (r) {
      const row = state.pmInspect[+r.dataset.inspRemark];
      if (row) { row.remark = r.value; queueSave(); renderIssues(); }
    }
    const p = e.target.closest('[data-pack-f]');
    if (p) {
      const row = state.packs[+p.dataset.pi];
      if (row) { row[p.dataset.packF] = p.value; paintPackSummary(); paintBattSummary();
                 renderIssues(); queueSave(); }
    }
  });
  document.addEventListener('change', e => {
    const p = e.target.closest('select[data-pack-f]');
    if (p) {
      const row = state.packs[+p.dataset.pi];
      if (row) { row[p.dataset.packF] = p.value; paintPackSummary(); paintBattSummary();
                 renderIssues(); queueSave(); }
    }
  });
  on('#btnAddPack','click', addPack);
  on('#btnDashLoad','click', async () => { await fetchAllSurveys(); renderDashboard(); });
  on('#btnDashExport','click', exportDashboard);
  on('#dashSearch','input', e => { dashFilters.q = e.target.value; renderDashboard(); });
  on('#dashZone','change', e => { dashFilters.zone = e.target.value; renderDashboard(); });
  on('#dashStatus','change', e => { dashFilters.status = e.target.value; renderDashboard(); });
  $('#dashList').addEventListener('click', e => {
    const head = e.target.closest('[data-dashstate]');
    if (head) {
      const k = head.dataset.dashstate;
      dashOpen[k] = !dashOpen[k];
      renderDashboard();
      return;
    }
    const open = e.target.closest('[data-dashopen]');
    if (open) {
      const rec = mySurveys().find(x => x.surveyId === open.dataset.dashopen);
      if (rec) { reportTab = 'survey'; showReport(rec); }
      else toast(t('That checklist is no longer on this device.'));
    }
  });
  on('#btnDiag','click', () => {
    const d = $('#diagCard');
    d.style.display = d.style.display === 'none' ? '' : 'none';
    renderDiagnostics();
  });
  on('#btnFlushCache','click', async () => {
    try {
      if ('caches' in window) for (const k of await caches.keys()) await caches.delete(k);
      const regs = navigator.serviceWorker ? await navigator.serviceWorker.getRegistrations() : [];
      for (const r of regs) await r.unregister();
    } catch (e) {}
    location.reload(true);
  });
  on('#btnCancelEdit','click', cancelEdit);
  on('#btnSyncNow','click', () => syncPending(false));
  // A phone that regains signal should catch up without being asked.
  window.addEventListener('online', () => syncPending(true));
}

function offerDraft() {
  const d = loadDraftObject();
  if (!d) return false;
  const site = d.siteCode ? (SITE_MASTER.find(x => x.siteCode === d.siteCode) || {}).siteName : null;
  $('#draftInfo').textContent =
    'Draft ' + (d.draftId || '') + ' · ' +
    (d.siteCode ? d.siteCode + (site ? ' · ' + site : '') : 'no site selected') +
    ' · saved ' + (d.savedAt ? fmtStamp(d.savedAt) : 'earlier') +
    (d.photosDropped ? ' · photographs were not saved (device storage was full)' : '');
  $('#draftModal').classList.add('show');
  $('#btnResume').onclick = () => { $('#draftModal').classList.remove('show'); saveEnabled = true; applyDraft(d); refresh(); toast(t('Draft resumed.')); };
  $('#btnStartNew').onclick = () => { $('#draftModal').classList.remove('show'); saveEnabled = true; try { LS.removeItem(CONFIG.draftKey); } catch (e) {} resetAll(); refresh(); };
  $('#btnDeleteDraft').onclick = () => { $('#draftModal').classList.remove('show'); saveEnabled = true; try { LS.removeItem(CONFIG.draftKey); } catch (e) {} resetAll(); refresh(); toast(t('Draft deleted.')); };
  return true;
}

function measureBar() {
  document.documentElement.style.setProperty('--appbar-h', $('#appbar').offsetHeight + 'px');
}

/* ---- Boot ---- */
document.addEventListener('DOMContentLoaded', async () => {
 try {
  // Wait for the IndexedDB-backed store to finish loading its in-memory
  // mirror. Every LS.getItem() call below (session, drafts, language,
  // etc.) depends on this having completed first.
  await LS.ready;
  registerServiceWorker();
  applyBranding();
  let saved = 'en';
  try { saved = LS.getItem(CONFIG.langKey) || 'en'; } catch (e) {}
  LANG = (saved === 'hi') ? 'hi' : 'en';
  document.documentElement.lang = LANG;
  $('#surveyDate').value = todayISO();
  state.fields.surveyDate = todayISO();
  state.startedAt = new Date().toISOString();
  buildStepper();
  buildLoadTable();
  buildPhotoBlocks();
  buildTaskList();
  buildInspectionList('physical', '#physicalList');
  buildInspectionList('safety', '#safetyList');
  buildPackRows();
  buildClearButtons();
  buildSiteSearch();
  bindFields();
  paintScope();
  applyLoadNA();
  applyConditionals();
  paintGps();
  PHOTO_SECTIONS.forEach(([k]) => renderPhotos(k));
  wireButtons();
  applyLang();
  measureBar();
  window.addEventListener('resize', measureBar);
  refresh();

  const sess = readSession();
  // With a directory flow the bundled list may be empty, so the session record
  // itself is what restores the user.
  const fromMaster = sess && sess.user ? findUser(sess.user.userId) : null;
  const u = CONFIG.authUrl
    ? (sess && sess.user && sess.user.userId ? sess.user : null)
    : (fromMaster && fromMaster.active !== false ? sessionUser(fromMaster) : null);
  if (u) {
    enterApp(sessionUser(u));
    if (!offerDraft()) saveEnabled = true;
    if (CONFIG.flowUrl && navigator.onLine) setTimeout(() => syncPending(true), 1500);
  } else {
    clearSession();
    showLogin('');
  }

 } catch (e) {
  // Something in start-up failed — a half-updated cache is the usual reason.
  // Never leave the survey on screen with nobody signed in: fall back to the
  // sign-in card and say what happened.
  lastBootError = (e && e.message) ? e.message : String(e);
  try { $('#app').style.display = 'none'; } catch (e2) {}
  try {
    $('#loginView').classList.add('show');
    showLoginMsg(t('The app did not start cleanly. Sign in again, and if this repeats use Diagnostics to clear the cached app.') +
                 ' (' + lastBootError + ')');
  } catch (e2) {}
 }

 // Whatever happened above, an unsigned page shows the sign-in card.
 if (!state.user) {
   $('#app').style.display = 'none';
   $('#loginView').classList.add('show');
 }
});
