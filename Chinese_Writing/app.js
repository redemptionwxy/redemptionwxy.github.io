// Ordinary script, not a module, so the page also works when opened directly from disk (file://).
(() => {
'use strict';

const { COLUMNS, ROWS, PAGE_SIZE, SAMPLE, extractWords, generateCells, normalizeCell, decodeText, readDocxXml, docxXmlToText } = WritingCore;

const $ = id => document.getElementById(id);
const STORAGE_KEY = 'tianzi-worksheet-v1';
const defaults = { text: SAMPLE, source: 'wordlist', mode: 'practice', repeats: 2, blanks: 7, newRow: true, keepLineBreaks: false, font: 'chillkai', color: '#c65b50', opacity: 65, title: 'My daily practice', edits: {} };
let state = structuredClone(defaults);
let page = 0;
let cells = [];
let saveTimer;
let toastTimer;
let customFont = null;
let importVersion = 0;
let printing = false;
let defaultFontStatus = 'Loading the supplied calligraphy font…';
let customFontName = '';
const fontFamilies = { chillkai: "ChillKai,'KaiTi','STKaiti',serif", serif: "'SimSun','Songti SC','Noto Serif CJK SC',serif", sans: "'Microsoft YaHei','PingFang SC','Noto Sans CJK SC',sans-serif", custom: "UserFont,ChillKai,'KaiTi',serif" };

function notify(message) {
  clearTimeout(toastTimer);
  $('toast').textContent = message;
  $('toast').classList.add('visible');
  toastTimer = setTimeout(() => $('toast').classList.remove('visible'), 3200);
}
function showError(message) { $('error-banner').textContent = message; $('error-banner').hidden = false; }
function clearError() { $('error-banner').hidden = true; }
function save() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => {
    try { localStorage.setItem(STORAGE_KEY, JSON.stringify({ ...state, font: state.font === 'custom' ? 'chillkai' : state.font })); }
    catch { notify('Browser storage is unavailable. Keep this tab open to retain your worksheet.'); }
  }, 250);
}
function restore() {
  try {
    const stored = JSON.parse(localStorage.getItem(STORAGE_KEY));
    if (!stored || typeof stored !== 'object') return;
    state = { ...defaults,
      text: typeof stored.text === 'string' ? stored.text.slice(0, 20000) : defaults.text,
      source: stored.source === 'paragraph' ? 'paragraph' : 'wordlist',
      mode: stored.mode === 'tracing' ? 'tracing' : 'practice',
      repeats: Math.max(1, Math.min(10, Math.round(Number(stored.repeats)) || 2)),
      blanks: Math.max(0, Math.min(30, Math.round(Number(stored.blanks)) || 0)),
      newRow: stored.newRow !== false,
      keepLineBreaks: stored.keepLineBreaks === true,
      font: ['chillkai', 'serif', 'sans'].includes(stored.font) ? stored.font : 'chillkai',
      color: /^#[0-9a-f]{6}$/i.test(stored.color) ? stored.color : defaults.color,
      opacity: Math.max(15, Math.min(100, Number(stored.opacity) || 65)),
      title: typeof stored.title === 'string' ? stored.title.slice(0, 60) : defaults.title,
      edits: Object.fromEntries(Object.entries(stored.edits || {}).filter(([key, value]) => /^\d+$/.test(key) && Number(key) < 16500 && typeof value === 'string').map(([key, value]) => [key, normalizeCell(value)]))
    };
    generateCells(extractWords(state.text, state.source, { keepLineBreaks: state.mode === 'tracing' && state.keepLineBreaks }), state);
  } catch { state = structuredClone(defaults); }
}

function gridSvg() {
  const ns = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(ns, 'svg');
  svg.classList.add('grid-lines');
  svg.setAttribute('viewBox', '0 0 187 255');
  svg.setAttribute('aria-hidden', 'true');
  const path = (className, d) => {
    const element = document.createElementNS(ns, 'path');
    element.setAttribute('d', d);
    element.setAttribute('fill', 'none');
    element.setAttribute('class', className);
    svg.append(element);
  };
  let borders = '';
  let guides = '';
  for (let x = 0; x <= COLUMNS; x++) borders += `M${x * 17} 0V255`;
  for (let y = 0; y <= ROWS; y++) borders += `M0 ${y * 17}H187`;
  for (let x = 0; x < COLUMNS; x++) guides += `M${x * 17 + 8.5} 0V255`;
  for (let y = 0; y < ROWS; y++) guides += `M0 ${y * 17 + 8.5}H187`;
  path('guides', guides);
  path('outer', borders);
  return svg;
}

function cellValue(index) { return Object.hasOwn(state.edits, index) ? state.edits[index] : cells[index]; }
function pageLabel(number) { return `${String(number + 1).padStart(2, '0')} / ${String(cells.length / PAGE_SIZE).padStart(2, '0')}`; }
function updateReset() { $('reset-edits').disabled = Object.keys(state.edits).length === 0; }
function renderPage() {
  const grid = $('writing-grid');
  grid.replaceChildren(gridSvg());
  const fragment = document.createDocumentFragment();
  for (let n = 0; n < PAGE_SIZE; n++) {
    const index = page * PAGE_SIZE + n;
    const input = document.createElement('input');
    input.className = 'cell' + (Object.hasOwn(state.edits, index) ? ' edited' : '');
    input.type = 'text';
    input.value = cellValue(index);
    input.setAttribute('lang', 'zh');
    input.setAttribute('aria-label', `Page ${page + 1}, row ${Math.floor(n / COLUMNS) + 1}, column ${n % COLUMNS + 1}`);
    input.setAttribute('autocomplete', 'off');
    input.setAttribute('spellcheck', 'false');
    input.dataset.index = index;
    input.addEventListener('focus', () => input.select());
    const commit = () => {
      input.value = normalizeCell(input.value);
      if (input.value === cells[index]) delete state.edits[index];
      else state.edits[index] = input.value;
      input.classList.toggle('edited', Object.hasOwn(state.edits, index));
      updateReset(); save();
    };
    input.addEventListener('input', event => { if (!event.isComposing) commit(); });
    input.addEventListener('compositionend', commit);
    input.addEventListener('keydown', event => {
      if (event.isComposing) return;
      const offsets = { ArrowRight: 1, ArrowLeft: -1, ArrowDown: COLUMNS, ArrowUp: -COLUMNS, Enter: 1 };
      if (event.key in offsets) {
        event.preventDefault();
        const target = index + offsets[event.key];
        if (target < 0 || target >= cells.length) return;
        const targetPage = Math.floor(target / PAGE_SIZE);
        if (targetPage !== page) { page = targetPage; renderPage(); }
        $('writing-grid').querySelector(`[data-index="${target}"]`)?.focus();
      }
    });
    fragment.append(input);
  }
  grid.append(fragment);
  $('preview-paper').querySelector('.paper-page').textContent = pageLabel(page);
  $('page-indicator').textContent = `Page ${page + 1} of ${cells.length / PAGE_SIZE}`;
  $('previous-page').disabled = page === 0;
  $('next-page').disabled = page + 1 >= cells.length / PAGE_SIZE;
  updateReset();
}

function applyAppearance() {
  const paper = $('preview-paper');
  paper.style.setProperty('--trace-color', state.color);
  paper.style.setProperty('--trace-opacity', state.opacity / 100);
  paper.style.setProperty('--character-font', fontFamilies[state.font]);
  paper.querySelector('.paper-title').textContent = state.title;
  $('color-value').textContent = state.color.toUpperCase();
  $('custom-color').value = state.color;
  $('opacity-value').textContent = `${state.opacity}%`;
  for (const swatch of document.querySelectorAll('.swatch')) {
    const selected = swatch.dataset.color === state.color;
    swatch.classList.toggle('selected', selected);
    swatch.setAttribute('aria-pressed', selected);
  }
}

function syncControls() {
  $('source-text').value = state.text;
  $('trace-count').value = state.repeats;
  $('blank-count').value = state.blanks;
  $('new-row').checked = state.newRow;
  $('keep-line-breaks').checked = state.keepLineBreaks;
  $('font-select').value = state.font;
  $('opacity').value = state.opacity;
  $('worksheet-title').value = state.title;
  syncMode(); applyAppearance(); updateFontStatus();
}
function syncMode() {
  document.querySelectorAll('[data-source]').forEach(button => button.setAttribute('aria-pressed', button.dataset.source === state.source));
  document.querySelectorAll('[data-mode]').forEach(button => button.setAttribute('aria-pressed', button.dataset.mode === state.mode));
  $('practice-settings').hidden = state.mode !== 'practice';
  $('tracing-settings').hidden = state.mode !== 'tracing';
  $('source-hint').textContent = state.source === 'wordlist' ? 'One word per line. We’ll leave out pinyin and English.' : 'Paste a paragraph. Only Chinese characters will be used.';
}
function regenerate() {
  try {
    const words = extractWords(state.text, state.source, { keepLineBreaks: state.mode === 'tracing' && state.keepLineBreaks });
    const nextCells = generateCells(words, state);
    cells = nextCells;
    page = Math.min(page, cells.length / PAGE_SIZE - 1);
    const count = words.reduce((total, word) => total + Array.from(word).length, 0);
    $('character-count').textContent = `${count} characters`;
    $('worksheet-stats').textContent = `${count} characters · ${cells.length / PAGE_SIZE} ${cells.length === PAGE_SIZE ? 'page' : 'pages'} · 11 × 15 grid`;
    renderPage(); clearError(); save();
    return true;
  } catch (error) { showError(error.message + ' The preview still shows your last valid worksheet.'); return false; }
}
function changeLayout(update) {
  const previous = structuredClone(state);
  Object.assign(state, update);
  if (!regenerate()) state = previous;
  syncControls();
}

document.querySelectorAll('[data-source]').forEach(button => button.addEventListener('click', () => {
  if (state.source !== button.dataset.source) changeLayout({ source: button.dataset.source });
}));
document.querySelectorAll('[data-mode]').forEach(button => button.addEventListener('click', () => {
  if (state.mode !== button.dataset.mode) changeLayout({ mode: button.dataset.mode });
}));
let textTimer;
$('source-text').addEventListener('input', () => {
  clearTimeout(textTimer);
  textTimer = setTimeout(() => changeLayout({ text: $('source-text').value }), 220);
});
function flushText() {
  clearTimeout(textTimer);
  if ($('source-text').value !== state.text) changeLayout({ text: $('source-text').value });
}
$('source-text').addEventListener('blur', flushText);
for (const [id, key] of [['trace-count', 'repeats'], ['blank-count', 'blanks']]) {
  $(id).addEventListener('change', () => {
    const input = $(id);
    const value = Math.round(Math.max(Number(input.min), Math.min(Number(input.max), Number(input.value) || 0)));
    changeLayout({ [key]: value });
  });
}
document.querySelectorAll('[data-step]').forEach(button => button.addEventListener('click', () => {
  const input = $(button.dataset.for);
  input.value = Math.max(Number(input.min), Math.min(Number(input.max), Number(input.value) + Number(button.dataset.step)));
  input.dispatchEvent(new Event('change'));
}));
$('new-row').addEventListener('change', () => changeLayout({ newRow: $('new-row').checked }));
$('keep-line-breaks').addEventListener('change', () => changeLayout({ keepLineBreaks: $('keep-line-breaks').checked }));
$('worksheet-title').addEventListener('input', () => { state.title = $('worksheet-title').value; applyAppearance(); save(); });
$('opacity').addEventListener('input', () => { state.opacity = Number($('opacity').value); applyAppearance(); save(); });
document.querySelectorAll('[data-color]').forEach(button => button.addEventListener('click', () => { state.color = button.dataset.color; applyAppearance(); save(); }));
$('custom-color').addEventListener('input', () => { state.color = $('custom-color').value; applyAppearance(); save(); });
$('reset-edits').addEventListener('click', () => { state.edits = {}; regenerate(); notify('Your original generated characters are back.'); });
$('previous-page').addEventListener('click', () => { if (page > 0) { page--; renderPage(); } });
$('next-page').addEventListener('click', () => { if (page + 1 < cells.length / PAGE_SIZE) { page++; renderPage(); } });
$('sample-button').addEventListener('click', () => { page = 0; changeLayout({ text: SAMPLE, source: 'wordlist' }); notify('A few good words to get you started.'); });
$('clear-button').addEventListener('click', () => { clearTimeout(textTimer); importVersion++; state = { ...structuredClone(defaults), text: '' }; page = 0; $('file-input').value = ''; $('import-status').textContent = ''; syncControls(); regenerate(); notify('A fresh page. Add your words or edit any box.'); });

async function importFile(file) {
  if (!file) return;
  const version = ++importVersion;
  clearError();
  try {
    if (!/\.(txt|docx)$/i.test(file.name)) throw new Error('Please choose a .txt or .docx file. Legacy .doc files are not supported.');
    if (file.size > 5 * 1024 * 1024) throw new Error('Please choose a file smaller than 5 MB.');
    $('import-status').textContent = 'Reading your file…';
    const buffer = await file.arrayBuffer();
    const text = /\.docx$/i.test(file.name) ? docxXmlToText(await readDocxXml(buffer)) : decodeText(buffer);
    if (version !== importVersion) return;
    if (!extractWords(text, state.source).length) throw new Error('No Chinese characters were found in this file.');
    if (text.length > 20000) throw new Error('This file contains more than 20,000 text characters. Please split it into smaller files.');
    const previous = structuredClone(state);
    state.text = text;
    page = 0;
    if (!regenerate()) { state = previous; syncControls(); $('import-status').textContent = 'Import could not fit within 100 pages.'; return; }
    clearTimeout(textTimer);
    syncControls();
    $('import-status').textContent = `Imported: ${file.name}`;
    notify('Your words are ready to practice.');
  } catch (error) {
    if (version !== importVersion) return;
    $('import-status').textContent = 'Import unsuccessful.';
    showError(error.message || 'Could not read this file. Try a TXT copy.');
  } finally { $('file-input').value = ''; }
}
$('file-input').addEventListener('change', () => importFile($('file-input').files[0]));
const zone = $('upload-zone');
for (const eventName of ['dragenter', 'dragover']) zone.addEventListener(eventName, event => { event.preventDefault(); zone.classList.add('dragging'); });
for (const eventName of ['dragleave', 'drop']) zone.addEventListener(eventName, event => { event.preventDefault(); zone.classList.remove('dragging'); });
zone.addEventListener('drop', event => importFile(event.dataTransfer.files[0]));

async function loadDefaultFont() {
  try {
    await document.fonts.load('32px ChillKai', '你好中国学习写');
    defaultFontStatus = 'Supplied calligraphy font · ready to write';
  } catch { defaultFontStatus = 'Calligraphy font could not load. Using a system fallback; please reload to retry.'; }
  updateFontStatus();
}
function updateFontStatus() {
  $('font-status').textContent = state.font === 'custom' ? `Your font: ${customFontName} · reselect after reloading` : state.font === 'chillkai' ? defaultFontStatus : 'Uses the fonts available on your device.';
}
$('font-select').addEventListener('change', () => {
  const value = $('font-select').value;
  if (value === 'custom' && !customFont) { $('font-select').value = state.font; return; }
  state.font = value;
  updateFontStatus(); applyAppearance(); save();
});
$('choose-font').addEventListener('keydown', event => { if (event.key === 'Enter' || event.key === ' ') { event.preventDefault(); $('font-upload').click(); } });
$('font-upload').addEventListener('change', async () => {
  const file = $('font-upload').files[0];
  if (!file) return;
  try {
    if (!/\.(ttf|otf|woff2?)$/i.test(file.name) || file.size > 50 * 1024 * 1024) throw new Error('Choose a TTF, OTF, WOFF, or WOFF2 font smaller than 50 MB.');
    const font = new FontFace('UserFont', await file.arrayBuffer());
    await font.load();
    if (customFont) document.fonts.delete(customFont);
    customFont = font;
    document.fonts.add(font);
    state.font = 'custom';
    customFontName = file.name;
    $('custom-font-option').hidden = false;
    $('font-select').value = 'custom';
    updateFontStatus(); applyAppearance(); save(); clearError(); notify('Your font is ready.');
  } catch (error) { showError(error.message || 'This font could not be loaded. Please try another font.'); }
  finally { $('font-upload').value = ''; }
});

function preparePrint() {
  const root = $('print-root');
  root.replaceChildren();
  const fragment = document.createDocumentFragment();
  for (let p = 0; p < cells.length / PAGE_SIZE; p++) {
    const paper = $('preview-paper').cloneNode(true);
    paper.removeAttribute('id');
    const grid = paper.querySelector('.writing-grid');
    grid.removeAttribute('id');
    grid.removeAttribute('role');
    grid.removeAttribute('aria-label');
    grid.replaceChildren(gridSvg());
    for (let n = 0; n < PAGE_SIZE; n++) {
      const cell = document.createElement('span');
      cell.className = 'cell';
      cell.textContent = cellValue(p * PAGE_SIZE + n);
      grid.append(cell);
    }
    paper.querySelector('.paper-page').textContent = pageLabel(p);
    fragment.append(paper);
  }
  root.append(fragment);
}
window.addEventListener('beforeprint', () => { flushText(); preparePrint(); });
window.addEventListener('afterprint', () => { $('print-root').replaceChildren(); });
$('print-button').addEventListener('click', async () => {
  if (printing) return;
  printing = true;
  $('print-button').disabled = true;
  try {
    flushText();
    // Wait for every font needed by all pages, including characters outside the preview.
    await document.fonts.load(`32px ${fontFamilies[state.font]}`, [...new Set(cells.concat(Object.values(state.edits)))].join(''));
    await document.fonts.ready;
    preparePrint();
    window.print();
  } catch { showError('The selected font could not load for printing. Choose a system font and try again.'); }
  finally { printing = false; $('print-button').disabled = false; }
});
$('help-button').addEventListener('click', () => $('help-dialog').showModal());
for (const id of ['close-help', 'help-done']) $(id).addEventListener('click', () => $('help-dialog').close());
$('help-dialog').addEventListener('click', event => { if (event.target === $('help-dialog') && (event.clientX < $('help-dialog').getBoundingClientRect().left || event.clientX > $('help-dialog').getBoundingClientRect().right)) $('help-dialog').close(); });
window.addEventListener('pagehide', () => { try { localStorage.setItem(STORAGE_KEY, JSON.stringify({ ...state, font: state.font === 'custom' ? 'chillkai' : state.font })); } catch {} });
restore(); syncControls(); regenerate(); loadDefaultFont();
})();
