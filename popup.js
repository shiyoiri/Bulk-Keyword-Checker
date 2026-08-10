// popup.js — Bulk Keyword Checker

const isWindow = new URL(location.href).searchParams.get('mode') === 'window';

let lastResult = null;
let xlsxData = null;

const $ = (id) => document.getElementById(id);
const keywordsEl = $('keywords');
const statusEl = $('status');
const summaryEl = $('summary');
const tabRow = $('tabRow');
const resultBox = $('resultBox');
const btnSearch = $('btnSearch');
const btnClear = $('btnClear');
const btnCopy = $('btnCopy');
const btnImport = $('btnImport');
const fileInput = $('fileInput');
const importInfo = $('importInfo');
const picker = $('picker');
const chipRow = $('chipRow');
const btnModeCol = $('btnModeCol');
const btnModeRow = $('btnModeRow');
const btnPin = $('btnPin');
const footerEl = $('footer');

// ── Window mode setup ─────────────────────────────────────
if (isWindow) {
  document.body.classList.add('window-mode');
  btnPin.textContent = '📌 已固定';
  btnPin.classList.add('pinned');
  btnPin.disabled = true;
  footerEl.textContent = '独立窗口模式 — 切换标签页后仍可继续使用 | Ctrl+Enter 搜索';
  document.title = 'Bulk Keyword Checker — 已固定';
}

// ── Auto-save / restore ──────────────────────────────────
const STORAGE_KEY = 'bkc_state';

async function saveState() {
  const state = {
    keywords: keywordsEl.value,
    importText: importInfo.textContent,
    matchMode: document.querySelector('input[name="matchMode"]:checked')?.value || 'smart'
  };
  try {
    await chrome.storage.local.set({ [STORAGE_KEY]: state });
  } catch (e) { /* ignore */ }
}

async function restoreState() {
  try {
    const result = await chrome.storage.local.get(STORAGE_KEY);
    const state = result[STORAGE_KEY];
    if (state) {
      if (state.keywords) keywordsEl.value = state.keywords;
      if (state.importText) importInfo.textContent = state.importText;
      if (state.matchMode) {
        const radio = document.querySelector(`input[name="matchMode"][value="${state.matchMode}"]`);
        if (radio) radio.checked = true;
      }
    }
  } catch (e) { /* ignore */ }
}

// Auto-save on changes
keywordsEl.addEventListener('input', saveState);
document.querySelectorAll('input[name="matchMode"]').forEach(r =>
  r.addEventListener('change', saveState)
);

// ── Pin button ────────────────────────────────────────────
btnPin.addEventListener('click', async () => {
  if (isWindow) return; // already pinned

  await saveState();

  // Open as standalone window
  chrome.windows.create({
    url: chrome.runtime.getURL('popup.html?mode=window'),
    type: 'popup',
    width: 520,
    height: 750,
    left: 100,
    top: 100
  });

  // Close the popup (the new window will restore state)
  window.close();
});

// ── Helper: column index → Excel letter ─────────────────────
function colLetter(idx) {
  let s = '';
  while (idx >= 0) {
    s = String.fromCharCode(65 + (idx % 26)) + s;
    idx = Math.floor(idx / 26) - 1;
  }
  return s;
}

// ── XLSX Import ─────────────────────────────────────────────
btnImport.addEventListener('click', () => fileInput.click());

fileInput.addEventListener('change', async (e) => {
  const file = e.target.files[0];
  if (!file) return;

  try {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });

    const sheets = wb.SheetNames.map((name, i) => {
      const ws = wb.Sheets[name];
      const ref = XLSX.utils.decode_range(ws['!ref'] || 'A1');
      const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
      return {
        name,
        rows: data.length,
        cols: Math.max(ref.e.c + 1, data[0]?.length || 0)
      };
    });

    xlsxData = { wb, sheets, currentSheet: 0, mode: 'col' };
    importInfo.innerHTML = `已加载 <strong>${file.name}</strong>（${sheets.length} 个工作表）`;
    saveState();
    showPicker();
  } catch (err) {
    statusEl.textContent = `xlsx 解析失败: ${err.message}`;
    statusEl.className = 'status error';
    xlsxData = null;
    picker.classList.remove('show');
  }

  fileInput.value = '';
});

function showPicker() {
  if (!xlsxData) return;
  const { wb, sheets, currentSheet, mode } = xlsxData;
  const sheet = sheets[currentSheet];

  chipRow.innerHTML = '';
  picker.classList.add('show');

  const count = mode === 'col' ? sheet.cols : sheet.rows;

  for (let i = 0; i < Math.min(count, 50); i++) {
    const chip = document.createElement('span');
    chip.className = 'col-chip';
    chip.textContent = mode === 'col' ? colLetter(i) : `第${i + 1}行`;
    chip.title = mode === 'col'
      ? `导入 ${colLetter(i)} 列（${sheet.rows} 行数据）`
      : `导入第 ${i + 1} 行（${sheet.cols} 列数据）`;
    chip.addEventListener('click', () => importFromXlsx(i));
    chipRow.appendChild(chip);
  }

  if (count > 50) {
    const more = document.createElement('span');
    more.className = 'col-chip';
    more.textContent = `...共${count}${mode === 'col' ? '列' : '行'}`;
    more.style.color = '#888';
    more.style.cursor = 'default';
    chipRow.appendChild(more);
  }
}

// Mode toggle
btnModeCol.addEventListener('click', () => {
  btnModeCol.classList.add('active');
  btnModeRow.classList.remove('active');
  if (xlsxData) { xlsxData.mode = 'col'; showPicker(); }
});
btnModeRow.addEventListener('click', () => {
  btnModeRow.classList.add('active');
  btnModeCol.classList.remove('active');
  if (xlsxData) { xlsxData.mode = 'row'; showPicker(); }
});

function importFromXlsx(index) {
  if (!xlsxData) return;
  const { wb, sheets, currentSheet, mode } = xlsxData;
  const ws = wb.Sheets[sheets[currentSheet].name];
  const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

  let values = [];
  if (mode === 'col') {
    for (const row of data) {
      const v = row[index];
      if (v !== '' && v !== null && v !== undefined) {
        values.push(String(v).trim());
      }
    }
  } else {
    const row = data[index] || [];
    for (const v of row) {
      if (v !== '' && v !== null && v !== undefined) {
        values.push(String(v).trim());
      }
    }
  }

  if (values.length === 0) {
    statusEl.textContent = '所选列/行为空';
    statusEl.className = 'status error';
    return;
  }

  const seen = new Set();
  const deduped = [];
  for (const v of values) {
    if (v && !seen.has(v.toLowerCase())) {
      seen.add(v.toLowerCase());
      deduped.push(v);
    }
    if (deduped.length >= 2000) break;
  }

  keywordsEl.value = deduped.join('\n');
  picker.classList.remove('show');
  importInfo.textContent = `✅ 已导入 ${deduped.length} 个关键词（${mode === 'col' ? '列 ' + colLetter(index) : '第 ' + (index + 1) + ' 行'}）`;
  saveState();
  statusEl.textContent = '';
  statusEl.className = 'status';
}

// ── Parse keywords from textarea ────────────────────────────
function parseKeywords(raw) {
  const parts = raw.split(/[\n,;，；]+/);
  const seen = new Set();
  const keywords = [];
  for (const p of parts) {
    const kw = p.trim();
    if (kw && !seen.has(kw.toLowerCase())) {
      seen.add(kw.toLowerCase());
      keywords.push(kw);
    }
    if (keywords.length >= 2000) break;
  }
  return keywords;
}

// ── Send message to content script (inject if needed) ──────
async function searchPage(keywords, smartMatch = true) {
  // Find the active tab in the user's main browser window
  // (in window mode, 'currentWindow' is the popup window itself, so we search all windows)
  let tab = null;
  if (isWindow) {
    // Find active tab across all windows, excluding extension pages
    const allTabs = await chrome.tabs.query({ active: true });
    tab = allTabs.find(t => t.url && !t.url.startsWith('chrome-extension://') && !t.url.startsWith('edge://') && !t.url.startsWith('chrome://'));
  } else {
    [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  }

  if (!tab || !tab.url) {
    throw new Error('无法获取当前标签页');
  }
  if (tab.url.startsWith('edge://') || tab.url.startsWith('chrome://') ||
      tab.url.startsWith('about:') || tab.url.startsWith('chrome-extension://')) {
    throw new Error('此页面不支持搜索（系统页面或扩展页面）');
  }

  const msg = { type: 'search', keywords, smartMatch };

  try {
    const resp = await chrome.tabs.sendMessage(tab.id, msg);
    return resp;
  } catch (e) {
    if (e.message.includes('receiving end does not exist') ||
        e.message.includes('Could not establish connection')) {
      await chrome.scripting.executeScript({
        target: { tabId: tab.id },
        files: ['content.js']
      });
      await new Promise(r => setTimeout(r, 100));
      const resp = await chrome.tabs.sendMessage(tab.id, msg);
      return resp;
    }
    throw e;
  }
}

// ── Render results ──────────────────────────────────────────
function renderResults(keywords, foundSet) {
  const found = [];
  const missing = [];
  for (const kw of keywords) {
    if (foundSet.has(kw.toLowerCase())) {
      found.push(kw);
    } else {
      missing.push(kw);
    }
  }

  lastResult = { keywords, found, missing };

  summaryEl.style.display = 'flex';
  $('numTotal').textContent = keywords.length;
  $('numFound').textContent = found.length;
  $('numMissing').textContent = missing.length;

  tabRow.style.display = 'flex';
  resultBox.style.display = 'block';

  showTab('missing');
}

function showTab(tabName) {
  document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
  document.querySelector(`.tab[data-tab="${tabName}"]`).classList.add('active');

  if (!lastResult) return;

  if (tabName === 'missing') {
    const list = lastResult.missing;
    if (list.length === 0) {
      resultBox.className = 'result-box found-list';
      resultBox.textContent = '✅ 所有关键词均已在页面中找到！';
    } else {
      resultBox.className = 'result-box missing-list';
      resultBox.textContent = list.join('\n');
    }
  } else {
    const list = lastResult.found;
    if (list.length === 0) {
      resultBox.className = 'result-box missing-list';
      resultBox.textContent = '❌ 页面上没有找到任何关键词';
    } else {
      resultBox.className = 'result-box found-list';
      resultBox.textContent = list.join('\n');
    }
  }
}

// ── Events ──────────────────────────────────────────────────
btnSearch.addEventListener('click', async () => {
  const raw = keywordsEl.value.trim();
  if (!raw) {
    statusEl.textContent = '请先粘贴关键词或导入xlsx';
    statusEl.className = 'status error';
    return;
  }

  const keywords = parseKeywords(raw);
  if (keywords.length === 0) {
    statusEl.textContent = '未识别到有效关键词';
    statusEl.className = 'status error';
    return;
  }

  const smartMatch = document.querySelector('input[name="matchMode"]:checked').value === 'smart';

  summaryEl.style.display = 'none';
  tabRow.style.display = 'none';
  resultBox.style.display = 'none';
  lastResult = null;

  btnSearch.disabled = true;
  statusEl.textContent = `正在搜索 ${keywords.length} 个关键词（${smartMatch ? '智能分词' : '精确匹配'}）...`;
  statusEl.className = 'status';

  try {
    const result = await searchPage(keywords, smartMatch);
    if (result.error) {
      statusEl.textContent = result.error;
      statusEl.className = 'status error';
    } else {
      const foundSet = new Set(result.found.map(k => k.toLowerCase()));
      renderResults(keywords, foundSet);
      statusEl.textContent = `搜索完成 · 耗时 ${result.timeMs ?? '?'}ms`;
      statusEl.className = 'status';
    }
  } catch (err) {
    statusEl.textContent = `错误: ${err.message}`;
    statusEl.className = 'status error';
  } finally {
    btnSearch.disabled = false;
  }
});

btnClear.addEventListener('click', () => {
  keywordsEl.value = '';
  summaryEl.style.display = 'none';
  tabRow.style.display = 'none';
  resultBox.style.display = 'none';
  statusEl.textContent = '';
  importInfo.textContent = '';
  picker.classList.remove('show');
  xlsxData = null;
  lastResult = null;
  saveState();
});

btnCopy.addEventListener('click', async () => {
  if (!lastResult || lastResult.missing.length === 0) return;
  await navigator.clipboard.writeText(lastResult.missing.join('\n'));
  const orig = btnCopy.textContent;
  btnCopy.textContent = '已复制!';
  setTimeout(() => { btnCopy.textContent = orig; }, 1500);
});

// Tab switching
document.querySelectorAll('.tab').forEach(tab => {
  tab.addEventListener('click', () => showTab(tab.dataset.tab));
});

// Keyboard shortcuts
document.addEventListener('keydown', (e) => {
  if (!isWindow && e.key === 'Escape') window.close();
  if (e.ctrlKey && e.key === 'Enter') btnSearch.click();
});

// ── Init ────────────────────────────────────────────────────
restoreState().then(() => {
  keywordsEl.focus();
});
