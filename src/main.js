import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.mjs?url';
import mammoth from 'mammoth/mammoth.browser';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { Capacitor } from '@capacitor/core';
import { Directory, Filesystem } from '@capacitor/filesystem';
import { Share } from '@capacitor/share';
import './style.css';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

const $ = (selector) => document.querySelector(selector);
const fileInput = $('#file-input');
const dropZone = $('#drop-zone');
const fileList = $('#file-list');
const fileCount = $('#file-count');
const clearFilesButton = $('#clear-files');
const welcomeView = $('#welcome-view');
const readerView = $('#reader-view');
const loadingView = $('#loading-view');
const documentContent = $('#document-content');
const searchInput = $('#search-input');
const searchStatus = $('#search-status');
const toast = $('#toast');

const documents = new Map();
let activeId = null;
let toastTimer;

const extensionOf = (name) => name.split('.').pop().toLowerCase();
const formatBytes = (bytes) => {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
};
const escapeHtml = (value) => value.replace(/[&<>"']/g, (char) => ({
  '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
}[char]));
const iconClass = (ext) => ({ pdf: 'doc-pdf', docx: 'doc-word', doc: 'doc-word', xlsx: 'doc-sheet', xls: 'doc-sheet', pptx: 'doc-slide', ppt: 'doc-slide', csv: 'doc-sheet', txt: 'doc-text', md: 'doc-text', html: 'doc-code', htm: 'doc-code', rtf: 'doc-text', odt: 'doc-word', ods: 'doc-sheet', odp: 'doc-slide' }[ext] || 'doc-text');
const iconLabel = (ext) => ({ docx: 'DOC', doc: 'DOC', xlsx: 'XLS', xls: 'XLS', pptx: 'PPT', ppt: 'PPT', csv: 'CSV', txt: 'TXT', md: 'MD', html: 'HTML', htm: 'HTML', rtf: 'RTF', odt: 'ODT', ods: 'ODS', odp: 'ODP' }[ext] || ext.toUpperCase());

function showToast(message, isError = false) {
  toast.textContent = message;
  toast.classList.toggle('error', isError);
  toast.classList.add('visible');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => toast.classList.remove('visible'), 3200);
}

function setView(view) {
  welcomeView.hidden = view !== 'welcome';
  readerView.hidden = view !== 'reader';
  loadingView.hidden = view !== 'loading';
}

function renderFileList() {
  fileCount.textContent = documents.size;
  clearFilesButton.disabled = documents.size === 0;
  if (!documents.size) {
    fileList.innerHTML = '<div class="empty-list">Belum ada dokumen.<br />Tambahkan file untuk mulai membaca.</div>';
    return;
  }

  fileList.innerHTML = [...documents.values()].map((doc) => `
    <button class="file-item ${doc.id === activeId ? 'active' : ''}" type="button" data-id="${doc.id}">
      <span class="doc-icon ${iconClass(doc.ext)}">${iconLabel(doc.ext)}</span>
      <span class="file-item-copy"><strong title="${escapeHtml(doc.name)}">${escapeHtml(doc.name)}</strong><small>${formatBytes(doc.size)} · ${doc.status === 'error' ? 'Gagal dibaca' : 'Siap dibaca'}</small></span>
      <span class="file-item-arrow" aria-hidden="true">›</span>
    </button>
  `).join('');
}

function showLoading(name) {
  $('#loading-title').textContent = `Membaca ${name}`;
  $('#loading-subtitle').textContent = 'Sedang mengekstrak isi file di perangkatmu.';
  setView('loading');
}

async function readFile(file) {
  const ext = extensionOf(file.name);
  const buffer = await file.arrayBuffer();

  if (ext === 'pdf') return readPdf(buffer);
  if (ext === 'docx') {
    const result = await mammoth.extractRawText({ arrayBuffer: buffer });
    return result.value.trim() || '(Dokumen tidak memiliki teks yang dapat diekstrak.)';
  }
  if (ext === 'xlsx' || ext === 'xls') return readSpreadsheet(buffer, ext);
  if (ext === 'pptx') return readPowerPoint(buffer);
  if (ext === 'txt' || ext === 'md' || ext === 'csv' || ext === 'rtf') {
    const decoded = new TextDecoder('utf-8').decode(buffer);
    return ext === 'rtf' ? stripRtf(decoded) : decoded;
  }
  if (ext === 'html' || ext === 'htm') {
    const html = new TextDecoder('utf-8').decode(buffer);
    const parsed = new DOMParser().parseFromString(html, 'text/html');
    parsed.querySelectorAll('script, style, noscript').forEach((node) => node.remove());
    return parsed.body.innerText || parsed.body.textContent || '';
  }
  if (ext === 'odt' || ext === 'ods' || ext === 'odp') return readOpenDocument(buffer, ext);
  if (['doc', 'ppt'].includes(ext)) {
    throw new Error(`Format .${ext} lama belum didukung. Buka di Microsoft Word/LibreOffice, lalu simpan sebagai .${ext === 'doc' ? 'docx' : 'pptx'}.`);
  }
  throw new Error(`Format .${ext} belum didukung.`);
}

async function readPdf(buffer) {
  const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(buffer) }).promise;
  const pages = [];
  for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
    const page = await pdf.getPage(pageNumber);
    const content = await page.getTextContent();
    const lines = [];
    let previousY = null;
    let line = '';
    for (const item of content.items) {
      if (!('str' in item)) continue;
      const y = Math.round(item.transform?.[5] ?? 0);
      if (previousY !== null && Math.abs(y - previousY) > 3 && line.trim()) {
        lines.push(line.trim());
        line = '';
      }
      line += item.str;
      if (item.hasEOL) {
        if (line.trim()) lines.push(line.trim());
        line = '';
      }
      previousY = y;
    }
    if (line.trim()) lines.push(line.trim());
    pages.push(`HALAMAN ${pageNumber}\n${lines.join('\n')}`);
  }
  return pages.join('\n\n');
}

function readSpreadsheet(buffer, ext) {
  const workbook = XLSX.read(buffer, { type: 'array' });
  return workbook.SheetNames.map((sheetName) => {
    const sheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false, defval: '' });
    const content = rows.map((row) => row.map((cell) => String(cell).replace(/\s+/g, ' ').trim()).join('\t')).join('\n');
    return `LEMBAR: ${sheetName}\n${content || '(Lembar kosong)'}`;
  }).join('\n\n' + '─'.repeat(48) + '\n\n');
}

async function readPowerPoint(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const slideFiles = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    .sort((a, b) => Number(a.match(/slide(\d+)/)[1]) - Number(b.match(/slide(\d+)/)[1]));
  const slides = [];
  for (let index = 0; index < slideFiles.length; index += 1) {
    const xml = await zip.file(slideFiles[index]).async('text');
    const parsed = new DOMParser().parseFromString(xml, 'application/xml');
    const paragraphs = [...parsed.getElementsByTagName('a:p')].map((paragraph) =>
      [...paragraph.getElementsByTagName('a:t')].map((node) => node.textContent).join('')
    ).filter(Boolean);
    slides.push(`SLIDE ${index + 1}\n${paragraphs.join('\n')}`);
  }
  return slides.join('\n\n') || '(Tidak ada teks yang dapat diekstrak dari presentasi.)';
}

async function readOpenDocument(buffer, ext) {
  const zip = await JSZip.loadAsync(buffer);
  const xmlName = ext === 'odt' ? 'content.xml' : 'content.xml';
  const entry = zip.file(xmlName);
  if (!entry) throw new Error('Struktur file OpenDocument tidak dikenali.');
  const xml = await entry.async('text');
  const parsed = new DOMParser().parseFromString(xml, 'application/xml');
  const paragraphs = [...parsed.getElementsByTagNameNS('*', 'p')].map((node) => node.textContent.trim()).filter(Boolean);
  const tables = [...parsed.getElementsByTagNameNS('*', 'table')].map((table) => {
    const rows = [...table.getElementsByTagNameNS('*', 'table-row')].map((row) =>
      [...row.getElementsByTagNameNS('*', 'table-cell')].map((cell) => cell.textContent.trim()).join('\t')
    );
    return rows.join('\n');
  });
  return [...paragraphs, ...tables].join('\n\n') || '(Tidak ada teks yang dapat diekstrak.)';
}

function stripRtf(value) {
  return value
    .replace(/\\'[0-9a-fA-F]{2}/g, '')
    .replace(/\\u-?\d+\??/g, '')
    .replace(/\\par[d]?/g, '\n')
    .replace(/\\tab/g, '\t')
    .replace(/\\[a-zA-Z]+-?\d* ?/g, '')
    .replace(/[{}]/g, '')
    .replace(/\\\\/g, '\\')
    .trim();
}

async function addFiles(fileArray) {
  const files = [...fileArray];
  if (!files.length) return;
  for (const file of files) {
    const ext = extensionOf(file.name);
    const id = `${file.name}-${file.size}-${file.lastModified}`;
    if (documents.has(id)) continue;
    const doc = { id, name: file.name, ext, size: file.size, status: 'reading', text: '', error: '' };
    documents.set(id, doc);
    renderFileList();
    activeId = id;
    showLoading(file.name);
    try {
      doc.text = await readFile(file);
      doc.status = 'ready';
    } catch (error) {
      doc.status = 'error';
      doc.error = error?.message || 'Terjadi kesalahan saat membaca file.';
      doc.text = `Tidak dapat membaca dokumen ini.\n\n${doc.error}`;
    }
    renderFileList();
    renderActiveDocument();
  }
}

function renderActiveDocument() {
  const doc = documents.get(activeId);
  if (!doc) {
    setView('welcome');
    return;
  }
  if (doc.status === 'reading') {
    showLoading(doc.name);
    return;
  }
  setView('reader');
  $('#active-file-icon').className = `doc-icon ${iconClass(doc.ext)}`;
  $('#active-file-icon').textContent = iconLabel(doc.ext);
  $('#active-file-name').textContent = doc.name;
  $('#active-file-meta').textContent = `${formatBytes(doc.size)} · ${doc.status === 'error' ? 'Tidak berhasil dibaca' : 'Berhasil diekstrak'}`;
  $('#content-stats').textContent = `${doc.text.length.toLocaleString('id-ID')} karakter · ${doc.text.split(/\s+/).filter(Boolean).length.toLocaleString('id-ID')} kata`;
  searchInput.value = '';
  renderDocumentText(doc.text, '');
  searchStatus.textContent = '';
  renderFileList();
}

function renderDocumentText(content, query) {
  if (!query) {
    documentContent.innerHTML = `<pre>${escapeHtml(content)}</pre>`;
    return;
  }
  const escaped = escapeHtml(content);
  const safeQuery = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const regex = new RegExp(`(${safeQuery})`, 'gi');
  const matches = content.match(new RegExp(safeQuery, 'gi')) || [];
  documentContent.innerHTML = `<pre>${escaped.replace(regex, '<mark>$1</mark>')}</pre>`;
  searchStatus.textContent = `${matches.length} hasil`;
  const firstMatch = documentContent.querySelector('mark');
  firstMatch?.scrollIntoView({ block: 'center', behavior: 'smooth' });
}

async function blobToBase64(blob) {
  const bytes = new Uint8Array(await blob.arrayBuffer());
  let binary = '';
  const chunkSize = 0x8000;
  for (let offset = 0; offset < bytes.length; offset += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(offset, offset + chunkSize));
  }
  return btoa(binary);
}

async function downloadBlob(blob, filename) {
  const safeFilename = filename.replace(/[\\/:*?"<>|]/g, '_');

  // Android: save a temporary copy and open the native share sheet. From there,
  // the user can save the exported TXT/Markdown file to a file manager or Drive.
  if (Capacitor.isNativePlatform()) {
    try {
      const data = await blobToBase64(blob);
      const savedFile = await Filesystem.writeFile({
        path: safeFilename,
        data,
        directory: Directory.Cache,
        recursive: true,
      });
      await Share.share({
        title: safeFilename,
        text: 'Dokumen hasil ekspor dari RuangBaca.',
        files: [savedFile.uri],
        dialogTitle: 'Simpan atau bagikan dokumen',
      });
      showToast('File siap disimpan atau dibagikan.');
    } catch (error) {
      showToast(error?.message || 'Tidak dapat mengekspor file.', true);
    }
    return;
  }

  // Browser: use the normal download flow.
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = safeFilename;
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1500);
}

function activeDocument() {
  return documents.get(activeId);
}

function downloadText() {
  const doc = activeDocument();
  if (!doc) return;
  downloadBlob(new Blob([doc.text], { type: 'text/plain;charset=utf-8' }), `${doc.name.replace(/\.[^.]+$/, '')}.txt`);
}

function downloadMarkdown() {
  const doc = activeDocument();
  if (!doc) return;
  const markdown = `# ${doc.name}\n\n> Diekstrak oleh RuangBaca.\n\n\`\`\`text\n${doc.text}\n\`\`\`\n`;
  downloadBlob(new Blob([markdown], { type: 'text/markdown;charset=utf-8' }), `${doc.name.replace(/\.[^.]+$/, '')}.md`);
}

fileInput.addEventListener('change', async (event) => {
  await addFiles(event.target.files);
  fileInput.value = '';
});

dropZone.addEventListener('click', () => fileInput.click());
dropZone.addEventListener('keydown', (event) => {
  if (event.key === 'Enter' || event.key === ' ') {
    event.preventDefault();
    fileInput.click();
  }
});

for (const eventName of ['dragenter', 'dragover']) {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.add('drag-over');
  });
}
for (const eventName of ['dragleave', 'drop']) {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.remove('drag-over');
  });
}
dropZone.addEventListener('drop', (event) => addFiles(event.dataTransfer.files));

fileList.addEventListener('click', (event) => {
  const button = event.target.closest('[data-id]');
  if (!button) return;
  activeId = button.dataset.id;
  renderActiveDocument();
});

clearFilesButton.addEventListener('click', () => {
  documents.clear();
  activeId = null;
  renderFileList();
  setView('welcome');
});

searchInput.addEventListener('input', () => {
  const doc = activeDocument();
  if (!doc) return;
  const query = searchInput.value.trim();
  if (!query) {
    searchStatus.textContent = '';
    renderDocumentText(doc.text, '');
    return;
  }
  renderDocumentText(doc.text, query);
});

$('#download-text').addEventListener('click', downloadText);
$('#download-markdown').addEventListener('click', downloadMarkdown);

window.addEventListener('keydown', (event) => {
  if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'k') {
    event.preventDefault();
    if (!readerView.hidden) searchInput.focus();
  }
});

renderFileList();
