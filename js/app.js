/* js/app.js: routing, tester passcode gate, home screen, recents, viewer shell. */

/* ============================================================
   ★ APP CONFIG: EDIT THESE VALUES
   ============================================================ */

// ▶ TESTER PASSCODE: change this before sharing the link with testers.
// This gate is for testing convenience, NOT enterprise security. The value is
// visible in the page source to anyone who opens it.
const TESTER_PASSCODE = 'CHANGE-ME-1st';

const MAX_FILE_MB = 100;                    // refuse files larger than this
const UNLOCK_KEY = 'dv_tester_unlocked';    // per-tab unlock flag (sessionStorage)
const BUILD_LABEL = 'Phase 1 · Tester Preview';

/* ============================================================ */

const ACCEPT = {
  docx: '.docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx: '.xlsx,.xlsm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  csv:  '.csv,text/csv',
  pdf:  '.pdf,application/pdf',
  txt:  '.txt,text/plain',
  doc:  '.doc,application/msword',
  xls:  '.xls,application/vnd.ms-excel',
};
const TOOL_ACCEPT = {
  docx: ACCEPT.docx,
  xlsx: `${ACCEPT.xlsx},${ACCEPT.csv}`,
  pdf: ACCEPT.pdf,
  txt: ACCEPT.txt,
};

const $main = document.getElementById('main');
const $lock = document.getElementById('lockBtn');
const $file = document.getElementById('fileInput');

let viewSeq = 0;   // bumps whenever the viewer is torn down; stale async work checks it
let view = null;   // { handle } for the currently open document

/* ---------- Routing ---------- */

const isUnlocked = () => sessionStorage.getItem(UNLOCK_KEY) === '1';

function teardownViewer() {
  viewSeq++;
  try { view?.handle?.destroy?.(); } catch (e) { console.warn(e); }
  view = null;
}

function go() {
  teardownViewer();
  $lock.classList.toggle('hidden', !isUnlocked());
  if (isUnlocked()) showHome();
  else showGate();
}

$lock.addEventListener('click', () => {
  sessionStorage.removeItem(UNLOCK_KEY);
  go();
});

/* ---------- Passcode gate ---------- */

function showGate(errorText = '') {
  const input = h('input', {
    class: 'input', type: 'password', autocomplete: 'off',
    placeholder: 'Tester passcode', 'aria-label': 'Tester passcode',
  });

  const submit = () => {
    if (input.value.trim() === TESTER_PASSCODE) {
      sessionStorage.setItem(UNLOCK_KEY, '1');
      go();
    } else {
      showGate('Incorrect passcode. Check with your test coordinator.');
    }
  };
  input.addEventListener('keydown', e => { if (e.key === 'Enter') submit(); });

  $main.replaceChildren(h('section', { class: 'gate card' },
    h('div', { class: 'gate-logo', text: '📄' }),
    h('h1', { text: 'Tester Preview' }),
    h('p', { class: 'muted', text: 'Enter the tester passcode to open the workspace.' }),
    input,
    h('p', { class: 'error', role: 'alert', text: errorText }),
    h('button', { class: 'btn primary big', type: 'button', onclick: submit }, 'Unlock workspace'),
    h('p', {
      class: 'fine center',
      text: 'Testing convenience only. This passcode gate is not enterprise security, and the code is visible to anyone who views the page source. Your files are processed on this device either way.',
    }),
  ));
  input.focus();
}

/* ---------- Home ---------- */

async function showHome() {
  const [recents, usage] = await Promise.all([
    CACHE.list().catch(() => []),
    CACHE.usage().catch(() => null),
  ]);
  const cachedBytes = recents.filter(m => m.cached).reduce((s, m) => s + m.size, 0);

  const tools = [
    { label: 'Word', sub: '.docx', kind: 'docx', color: '#2b579a', letter: 'W' },
    { label: 'Excel & CSV', sub: '.xlsx · .csv', kind: 'xlsx', color: '#217346', letter: 'X' },
    { label: 'PDF', sub: '.pdf', kind: 'pdf', color: '#c62828', letter: 'P' },
    { label: 'Text', sub: '.txt', kind: 'txt', color: '#5f6368', letter: 'T' },
  ];

  const grid = h('div', { class: 'tool-grid' }, tools.map(t => h('button', {
    class: 'tool-card', type: 'button', onclick: () => pickFile(TOOL_ACCEPT[t.kind]),
  },
    h('span', { class: 'tool-badge', style: `background:${t.color}`, text: t.letter }),
    h('strong', { text: t.label }),
    h('small', { class: 'muted', text: t.sub }),
  )));

  const recentList = recents.length
    ? h('ul', { class: 'recent-list' }, recents.map(recentRow))
    : h('p', { class: 'empty muted', text: 'No recent files yet. Pick a tool above to get started.' });

  const storage = h('div', { class: 'card storage' },
    h('strong', { text: 'Local storage on this device' }),
    h('p', { class: 'fine', text: `Recent files cached: ${fmtBytes(cachedBytes)} of ${fmtBytes(CACHE.MAX_CACHE_BYTES)} budget.` }),
    usage && usage.quota
      ? h('p', { class: 'fine', text: `Browser storage used by this site: ${fmtBytes(usage.used)}.` })
      : null,
    h('button', { class: 'btn ghost', type: 'button', onclick: clearCache }, 'Clear Local Cache'),
  );

  $main.replaceChildren(h('div', { class: 'home' },
    h('div', { class: 'banner' },
      h('span', { class: 'banner-icon', text: '🔒' }),
      h('div', null,
        h('strong', { text: '100% Local • No Cloud Upload' }),
        h('div', { class: 'banner-sub', text: 'Files are read and rendered in this browser. They are never sent to any server.' }),
      ),
    ),
    h('h2', { class: 'section-title', text: 'Open a document' }),
    grid,
    h('h2', { class: 'section-title', text: 'Recent on this device' }),
    recentList,
    storage,
    h('p', { class: 'fine center', text: BUILD_LABEL }),
  ));
}

function recentRow(m) {
  const openBtn = h('button', { class: 'recent-main', type: 'button', onclick: () => openRecent(m) },
    h('span', { class: 'recent-name', text: m.name }),
    h('small', {
      text: `${fmtBytes(m.size)} · opened ${fmtDate(m.lastOpened)} · ${m.cached ? 'Cached on device' : 'Not cached: tap to reselect'}`,
    }),
  );
  const del = h('button', {
    class: 'icon-btn', type: 'button', 'aria-label': `Remove ${m.name} from recents`,
    onclick: async () => { await CACHE.remove(m.id).catch(() => {}); showHome(); },
  }, '✕');
  return h('li', { class: 'recent' }, openBtn, del);
}

async function clearCache() {
  if (!confirm('Clear all cached files and recents from this device? This cannot be undone.')) return;
  try {
    await CACHE.clear();
    toast('Local cache cleared.');
  } catch {
    toast('Could not clear the cache. Please try again.');
  }
  showHome();
}

/* ---------- Opening files ---------- */

function pickFile(accept) {
  $file.value = '';
  $file.accept = accept;
  $file.onchange = () => {
    const f = $file.files && $file.files[0];
    if (f) handleFile(f);
  };
  $file.click();
}

async function handleFile(file) {
  const kind = VIEWERS.kindOf(file.name);
  if (!kind) {
    toast(`“${file.name}” isn't supported. Choose a .docx, .xlsx, .csv, .pdf or .txt file.`);
    return;
  }
  if (file.size > MAX_FILE_MB * 1024 * 1024) {
    toast(`This file is ${fmtBytes(file.size)}. The limit in this tester build is ${MAX_FILE_MB} MB.`);
    return;
  }
  openDocument(file, kind);
}

async function openRecent(m) {
  if (m.cached) {
    try {
      const rec = await CACHE.open(m.id);
      if (rec) return openDocument(rec.blob, m.kind, { fromCache: true });
    } catch (e) {
      console.warn(e);
    }
    toast('That cached copy is no longer available. Please reselect the file.');
  }
  pickFile(ACCEPT[m.kind] || '*/*');
}

/** Opens a file in the viewer shell, renders it, then saves it to recents. */
async function openDocument(file, kind, { fromCache = false } = {}) {
  teardownViewer();
  const seq = viewSeq;

  const body = h('div', { class: 'vbody' },
    h('div', { class: 'loading' }, h('div', { class: 'spinner' }), h('p', { text: 'Opening on this device…' })));
  const tools = h('div', { class: 'vtools' });

  $main.replaceChildren(h('section', { class: 'viewer' },
    h('div', { class: 'vbar' },
      h('button', { class: 'btn ghost small', type: 'button', onclick: go, 'aria-label': 'Back to files' }, '← Back'),
      h('div', { class: 'vtitle' },
        h('div', { class: 'vname', title: file.name, text: file.name }),
        h('span', { class: 'badge', text: '🔒 Read-only' }),
      ),
    ),
    tools,
    body,
  ));

  try {
    const buf = await readFileBuffer(file);
    if (seq !== viewSeq) return;               // user already left this screen
    body.replaceChildren();
    const handle = await VIEWERS.render(kind, buf, body, tools);
    if (seq !== viewSeq) { handle?.destroy?.(); return; }
    view = { handle };
    if (!fromCache) await rememberFile(file, kind);
  } catch (err) {
    if (seq !== viewSeq) return;
    console.error(err);
    body.replaceChildren(errorCard(err));
  }
}

async function rememberFile(file, kind) {
  try {
    const res = await CACHE.remember(file, kind);
    if (!res.cached && res.reason === 'too-large') {
      toast(`Opened. Files over ${fmtBytes(CACHE.MAX_BLOB_BYTES)} aren't kept on the device, so you'll reselect this one next time.`);
    } else if (!res.cached && res.reason === 'quota') {
      toast('Opened. Device storage is full, so this file wasn\'t cached. Clear the local cache to free space.');
    }
  } catch (e) {
    console.warn('Local cache unavailable:', e);
  }
}

function errorCard(err) {
  const msg = err instanceof VIEWERS.ViewerError
    ? err.message
    : 'Something went wrong while opening this file. It may be corrupted or unsupported.';
  return h('div', { class: 'error-card' },
    h('div', { class: 'err-icon', text: '!' }),
    h('h2', { text: "Can't open this file" }),
    h('p', { class: 'err-msg', text: msg }),
    h('button', { class: 'btn primary', type: 'button', onclick: go }, 'Back to files'),
  );
}

/* ---------- Toast ---------- */

let toastTimer = 0;
function toast(message) {
  let t = document.getElementById('toast');
  if (!t) {
    t = h('div', { id: 'toast', class: 'toast', role: 'status' });
    document.body.append(t);
  }
  t.textContent = message;
  t.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => t.classList.remove('show'), 4200);
}

/* ---------- Start ---------- */
go();
