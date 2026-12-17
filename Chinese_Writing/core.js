// Ordinary script, not a module, so the page also works when opened directly from disk (file://).
const WritingCore = (() => {
'use strict';

const COLUMNS = 11;
const ROWS = 15;
const PAGE_SIZE = COLUMNS * ROWS;
const MAX_PAGES = 100;
const SAMPLE = '你好 nǐ hǎo hello\n中国 Zhōng guó China\n学习 xué xí to study\n汉字 Hàn zì Chinese characters\n朋友 péng you friend\n快乐 kuài lè happy\n春天 chūn tiān spring\n山水 shān shuǐ landscape\n书法 shū fǎ calligraphy\n每天 měi tiān every day\n用心 yòng xīn with care\n进步 jìn bù progress';

function extractWords(text, sourceType, { keepLineBreaks = false } = {}) {
  const lines = text.normalize('NFC').split(/\r\n?|\n/);
  if (keepLineBreaks) {
    const rows = lines.map(line => ({ text: (line.match(/\p{Script=Han}/gu) || []).join(''), blank: line.trim() === '' }))
      .filter(line => line.text || line.blank).map(line => line.text);
    // A final Enter should not create an extra blank worksheet page.
    while (rows.at(-1) === '') rows.pop();
    return rows;
  }
  const words = lines.map(line => (line.match(/\p{Script=Han}/gu) || []).join('')).filter(Boolean);
  return sourceType === 'paragraph' ? Array.from(words.join('')) : words;
}

function generateCells(words, { mode = 'practice', repeats = 2, blanks = 7, newRow = true, keepLineBreaks = false, edits = {} } = {}) {
  repeats = Math.max(1, Math.min(10, Number(repeats) || 1));
  blanks = Math.max(0, Math.min(30, Number(blanks) || 0));
  const cells = [];
  const append = value => {
    if (cells.length >= MAX_PAGES * PAGE_SIZE) throw new Error('This worksheet exceeds 100 pages. Please use a smaller section of your text.');
    cells.push(value);
  };
  for (const word of words) {
    if (((mode === 'practice' && newRow) || (mode === 'tracing' && keepLineBreaks)) && cells.length % COLUMNS) {
      while (cells.length % COLUMNS) append('');
    }
    if (mode === 'tracing' && keepLineBreaks && word === '') {
      for (let i = 0; i < COLUMNS; i++) append('');
      continue;
    }
    const characters = Array.from(word);
    const count = mode === 'practice' ? repeats : 1;
    for (let i = 0; i < count; i++) characters.forEach(append);
    if (mode === 'practice') for (let i = 0; i < blanks; i++) append('');
  }
  // Keep manually edited boxes reachable even if the source text becomes shorter.
  let minimumCells = PAGE_SIZE;
  for (const key of Object.keys(edits)) {
    const index = Number(key);
    if (Number.isInteger(index) && index >= 0 && index < MAX_PAGES * PAGE_SIZE) minimumCells = Math.max(minimumCells, index + 1);
  }
  const total = Math.ceil(Math.max(cells.length, minimumCells) / PAGE_SIZE) * PAGE_SIZE;
  while (cells.length < total) append('');
  return cells;
}

function normalizeCell(value) {
  return Array.from(value.normalize('NFC').replace(/\s/g, '')).at(-1) || '';
}

function decodeText(buffer) {
  const bytes = new Uint8Array(buffer);
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(bytes); }
  catch { return new TextDecoder('gb18030').decode(bytes); }
}

function crc32(bytes) {
  let crc = 0xffffffff;
  for (const byte of bytes) {
    crc ^= byte;
    for (let i = 0; i < 8; i++) crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1));
  }
  return (crc ^ 0xffffffff) >>> 0;
}

// DOCX is a ZIP archive. Read only its document XML; no server or third-party script is needed.
async function readDocxXml(buffer) {
  const bytes = new Uint8Array(buffer);
  const view = new DataView(buffer);
  const corrupt = () => { throw new Error('This DOCX file is damaged or unsupported. Try saving it again in Word, or import a TXT file.'); };
  if (bytes.length < 22) return corrupt();
  let end = -1;
  for (let p = bytes.length - 22; p >= Math.max(0, bytes.length - 65557); p--) {
    if (view.getUint32(p, true) === 0x06054b50 && p + 22 + view.getUint16(p + 20, true) === bytes.length) { end = p; break; }
  }
  if (end < 0 || view.getUint16(end + 4, true) !== 0 || view.getUint16(end + 6, true) !== 0) return corrupt();
  const entries = view.getUint16(end + 10, true);
  let p = view.getUint32(end + 16, true);
  for (let i = 0; i < entries; i++) {
    if (p + 46 > bytes.length || view.getUint32(p, true) !== 0x02014b50) return corrupt();
    const flags = view.getUint16(p + 8, true);
    const method = view.getUint16(p + 10, true);
    const expectedCrc = view.getUint32(p + 16, true);
    const compressedSize = view.getUint32(p + 20, true);
    const uncompressedSize = view.getUint32(p + 24, true);
    const nameLength = view.getUint16(p + 28, true);
    const extraLength = view.getUint16(p + 30, true);
    const commentLength = view.getUint16(p + 32, true);
    const offset = view.getUint32(p + 42, true);
    if (p + 46 + nameLength + extraLength + commentLength > bytes.length) return corrupt();
    const name = new TextDecoder().decode(bytes.subarray(p + 46, p + 46 + nameLength));
    if (name === 'word/document.xml') {
      if (flags & 1) throw new Error('Password-protected DOCX files cannot be imported. Please use an unprotected copy.');
      if (uncompressedSize > 20 * 1024 * 1024) throw new Error('The document is too large. Please import a shorter word list.');
      if (offset + 30 > bytes.length || view.getUint32(offset, true) !== 0x04034b50) return corrupt();
      const start = offset + 30 + view.getUint16(offset + 26, true) + view.getUint16(offset + 28, true);
      if (start + compressedSize > bytes.length) return corrupt();
      let data = bytes.slice(start, start + compressedSize);
      if (method === 8) {
        if (typeof DecompressionStream === 'undefined') throw new Error('DOCX import needs a current browser. Please update your browser or use a TXT file.');
        let stream;
        try { stream = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw')); }
        catch { throw new Error('This browser does not support DOCX decompression. Please use a current Chrome, Edge, Firefox, or Safari, or import TXT.'); }
        const reader = stream.getReader();
        const chunks = [];
        let length = 0;
        while (true) {
          const { value, done } = await reader.read();
          if (done) break;
          length += value.length;
          if (length > 20 * 1024 * 1024) { await reader.cancel(); throw new Error('The expanded document is too large. Please import a shorter list.'); }
          chunks.push(value);
        }
        data = new Uint8Array(length);
        let cursor = 0;
        for (const chunk of chunks) { data.set(chunk, cursor); cursor += chunk.length; }
      } else if (method !== 0) return corrupt();
      if (data.length !== uncompressedSize || crc32(data) !== expectedCrc) return corrupt();
      return new TextDecoder('utf-8', { fatal: true }).decode(data);
    }
    p += 46 + nameLength + extraLength + commentLength;
  }
  throw new Error('No document text was found. Please select a valid DOCX file.');
}

function docxXmlToText(xml) {
  const document = new DOMParser().parseFromString(xml, 'application/xml');
  if (document.getElementsByTagName('parsererror').length) throw new Error('The document XML could not be read. Try saving the file again.');
  const namespaces = ['http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'http://purl.oclc.org/ooxml/wordprocessingml/main'];
  const namespace = namespaces.find(ns => document.getElementsByTagNameNS(ns, 'p').length);
  if (!namespace) return '';
  return Array.from(document.getElementsByTagNameNS(namespace, 'p'), paragraph => {
    const parts = [];
    const walk = node => {
      if (node.namespaceURI === namespace && ['del', 'moveFrom'].includes(node.localName)) return;
      if (node.namespaceURI === namespace && node.localName === 't') parts.push(node.textContent);
      else if (node.namespaceURI === namespace && ['br', 'cr'].includes(node.localName)) parts.push('\n');
      else if (node.namespaceURI === namespace && node.localName === 'tab') parts.push('\t');
      else for (const child of node.childNodes) walk(child);
    };
    walk(paragraph);
    return parts.join('');
  }).join('\n');
}

return { COLUMNS, ROWS, PAGE_SIZE, MAX_PAGES, SAMPLE, extractWords, generateCells, normalizeCell, decodeText, readDocxXml, docxXmlToText };
})();
