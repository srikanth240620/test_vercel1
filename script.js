/* Textify OCR: all processing happens in the visitor's browser. */
'use strict';

/* =====================================================================
   1. Settings you may want to change
   ===================================================================== */
const CONFIG = {
  contactEmail: 'hello@example.com',

  // Google AdSense. While `client` is empty, or a slot id is empty, that ad space stays hidden.
  ads: {
    client: '',            // e.g. 'ca-pub-1234567890123456'
    slots: {
      header: '',          // numeric ad unit ids, e.g. '1234567890'
      belowHero: '',
      belowResult: '',
      betweenTools: '',
      footer: ''
    }
  },

  maxFileBytes: 10 * 1024 * 1024,
  loadTimeoutMs: 120000    // give up if an engine or language download makes no progress for this long
};

/* Loaded on demand, pinned to exact versions and checked against their hashes. */
const LIBS = {
  tesseract: {
    global: 'Tesseract',
    src: 'https://cdn.jsdelivr.net/npm/tesseract.js@7.0.0/dist/tesseract.min.js',
    integrity: 'sha256-AAwn2c0N72Vfd7NscqOJwKsTeTqjHLTXqrVtCcCvvH4='
  },
  jspdf: {
    global: 'jspdf',
    src: 'https://cdn.jsdelivr.net/npm/jspdf@4.2.1/dist/jspdf.umd.min.js',
    integrity: 'sha256-5lUfzcMvCdaFOyxRJtGNAdlEfg2mGKQaEevu4PbCDVQ='
  },
  // docx 9 ships its browser build as .cjs, which jsDelivr serves with a type browsers refuse to run.
  docx: {
    global: 'docx',
    src: 'https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.js',
    integrity: 'sha256-AtVo0gPAGArzdgm89f9sCRnSIPkzqIyoluugVWoI+q0='
  }
};

/* =====================================================================
   2. Before first paint: theme and reserved ad space
   ===================================================================== */
const root = document.documentElement;

const savedTheme = (() => {
  try { return localStorage.getItem('textify-theme'); } catch { return null; }
})();
root.dataset.bsTheme = ['light', 'dark'].includes(savedTheme)
  ? savedTheme
  : (matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light');

const activeAdSlots = /^ca-pub-\d+$/.test(CONFIG.ads.client)
  ? Object.keys(CONFIG.ads.slots).filter((name) => /^\d+$/.test(CONFIG.ads.slots[name]))
  : [];
if (activeAdSlots.length) root.dataset.ads = activeAdSlots.join(' ');

/* =====================================================================
   3. Shared helpers
   ===================================================================== */
const $ = (id) => document.getElementById(id);

const pendingLibs = {};
function loadLib(name) {
  const lib = LIBS[name];
  if (window[lib.global]) return Promise.resolve(window[lib.global]);
  pendingLibs[name] ??= new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = lib.src;
    script.integrity = lib.integrity;
    script.crossOrigin = 'anonymous';
    script.onload = () => resolve(window[lib.global]);
    script.onerror = () => {
      delete pendingLibs[name];        // allow a retry
      script.remove();
      reject(new UserError('A required component could not be downloaded. Check your connection and try again.'));
    };
    document.head.append(script);
  });
  return pendingLibs[name];
}

/* An error whose message is written for the visitor. */
class UserError extends Error {}

function formatBytes(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
}

const graphemes = (() => {
  const segmenter = window.Intl?.Segmenter && new Intl.Segmenter(undefined, { granularity: 'grapheme' });
  return (text) => (segmenter ? Array.from(segmenter.segment(text), (s) => s.segment) : Array.from(text));
})();

let toastUndo = null;
function notify(message, { type = 'success', undo = null } = {}) {
  $('toastText').textContent = message;
  $('toastIcon').className = `bi ${type === 'error' ? 'bi-exclamation-circle-fill' : type === 'info' ? 'bi-info-circle-fill' : 'bi-check-circle-fill'}`;
  toastUndo = undo;
  $('toastAction').hidden = !undo;
  if (window.bootstrap) bootstrap.Toast.getOrCreateInstance($('toast'), { delay: undo ? 8000 : 4000 }).show();
}

async function writeClipboard(text) {
  if (navigator.clipboard && window.isSecureContext) {
    try { await navigator.clipboard.writeText(text); return; } catch { /* fall through */ }
  }
  const helper = document.createElement('textarea');
  helper.value = text;
  helper.style.cssText = 'position:fixed;top:0;opacity:0';
  document.body.append(helper);
  helper.select();
  const copied = document.execCommand('copy');
  helper.remove();
  if (!copied) throw new UserError('Your browser blocked copying. Select the text and copy it manually.');
}

/* =====================================================================
   4. Image validation and preparation
   ===================================================================== */
const EXTENSIONS = ['jpg', 'jpeg', 'png', 'webp', 'bmp'];
const MIME_TYPES = ['image/jpeg', 'image/jpg', 'image/pjpeg', 'image/png', 'image/webp', 'image/bmp', 'image/x-ms-bmp', 'image/x-bmp'];

/* The first bytes must belong to a supported image, whatever the file claims to be. */
async function hasImageSignature(file) {
  const b = new Uint8Array(await file.slice(0, 12).arrayBuffer());
  const ascii = String.fromCharCode(...b);
  return (b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff)            // JPEG
    || ascii.startsWith('\x89PNG\r\n\x1a\n')                          // PNG
    || (ascii.startsWith('RIFF') && ascii.slice(8, 12) === 'WEBP')    // WEBP
    || ascii.startsWith('BM');                                        // BMP
}

async function validateFile(file) {
  const extension = file.name.includes('.') ? file.name.split('.').pop().toLowerCase() : '';
  if (!EXTENSIONS.includes(extension) || !MIME_TYPES.includes(file.type.toLowerCase())) {
    throw new UserError('That file type is not supported. Use a JPG, JPEG, PNG, WEBP or BMP image.');
  }
  if (file.size === 0) throw new UserError('That file is empty. Choose another image.');
  if (file.size > CONFIG.maxFileBytes) {
    throw new UserError(`That image is ${formatBytes(file.size)}. The limit is 10 MB, so resize it or save it as a JPG first.`);
  }
  if (!(await hasImageSignature(file))) {
    throw new UserError('That file has an image name, but its contents are not a supported image.');
  }
}

/* Flattens transparency onto white and brings the image to a size the engine reads well. */
function prepareCanvas(img) {
  const area = img.naturalWidth * img.naturalHeight;
  let scale = 1;
  if (area < 1.5e6) scale = Math.min(2.5, Math.sqrt(4e6 / area));
  else if (area > 12e6) scale = Math.sqrt(12e6 / area);

  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(img.naturalWidth * scale));
  canvas.height = Math.max(1, Math.round(img.naturalHeight * scale));
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new UserError('Your browser ran out of memory for this image. Try a smaller one.');
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
  return canvas;
}

function releaseCanvas(canvas) {
  if (canvas) canvas.width = canvas.height = 0;
}

/* A test image in the chosen language, drawn locally and then read by the real engine. */
const SAMPLES = {
  eng: ['The library opens at nine', 'on weekdays. Please return', 'all books before Friday.'],
  tam: ['நூலகம் காலை ஒன்பது', 'மணிக்கு திறக்கும்.', 'புத்தகங்களை திருப்பி தரவும்.'],
  hin: ['पुस्तकालय सुबह नौ बजे', 'खुलता है। कृपया सभी', 'किताबें समय पर लौटाएं।'],
  fra: ['La bibliothèque ouvre à neuf', 'heures en semaine. Merci de', 'rendre les livres à temps.'],
  deu: ['Die Bücherei öffnet um neun', 'Uhr. Bitte geben Sie alle', 'Bücher pünktlich zurück.'],
  spa: ['La biblioteca abre a las nueve', 'de la mañana. Por favor,', 'devuelva los libros a tiempo.']
};

function createSampleFile(lang) {
  const canvas = document.createElement('canvas');
  canvas.width = 1200;
  canvas.height = 620;
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = '#fbfaf5';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.fillStyle = '#1d1d26';
  ctx.font = '64px Georgia, "Noto Serif Tamil", "Noto Serif Devanagari", "Nirmala UI", serif';
  SAMPLES[lang].forEach((line, i) => ctx.fillText(line, 110, 200 + i * 130, 1000));
  return new Promise((resolve) => canvas.toBlob((blob) => {
    releaseCanvas(canvas);
    resolve(new File([blob], `sample-${lang}.png`, { type: 'image/png' }));
  }, 'image/png'));
}

/* =====================================================================
   5. OCR
   ===================================================================== */
/* Maps the engine's separate stages onto one 0-100 scale: [matches, label, from, to] */
const STAGES = [
  [/loading tesseract core/, 'Loading the OCR engine…', 2, 12],
  [/initializing tesseract/, 'Starting the OCR engine…', 12, 16],
  [/load(ing|ed) language/, 'Loading language data…', 16, 34],
  [/initializ(ing|ed) api/, 'Preparing the language…', 34, 40],
  [/recognizing text/, 'Reading text…', 40, 100]
];

class OcrJob {
  constructor(onProgress) {
    this.onProgress = onProgress;
    this.percent = 0;
    this.stopped = new Promise((_, reject) => { this.abort = reject; });
    this.stopped.catch(() => {});
  }

  cancel() { this.cancelled = true; this.abort(new Error('cancelled')); }

  log({ status = '', progress = 0 }) {
    this.lastBeat = Date.now();
    const stage = STAGES.find(([pattern]) => pattern.test(status));
    if (!stage) return;
    const [, label, from, to] = stage;
    if (from === 40) this.reading = true;
    this.percent = Math.max(this.percent, Math.round(from + (to - from) * progress));
    this.onProgress(this.percent, label);
  }

  async run(canvas, languages) {
    this.lastBeat = Date.now();
    const watchdog = setInterval(() => {
      if (!this.reading && Date.now() - this.lastBeat > CONFIG.loadTimeoutMs) {
        this.abort(new UserError('The OCR engine or language data is taking too long to download. Check your connection and try again.'));
      }
    }, 2000);

    let workerPromise;
    try {
      const work = (async () => {
        const Tesseract = await loadLib('tesseract');
        if (this.cancelled) return '';
        workerPromise = Tesseract.createWorker(languages, Tesseract.OEM.LSTM_ONLY, {
          logger: (message) => this.log(message),
          // createWorker() never settles if language data fails to load; this callback is the only signal.
          errorHandler: (error) => this.abort(error instanceof Error ? error : new Error(String(error)))
        });
        const worker = await workerPromise;
        if (this.cancelled) return '';
        await worker.setParameters({ tessedit_pageseg_mode: Tesseract.PSM.AUTO });
        if (this.cancelled) return '';
        const { data } = await worker.recognize(canvas);
        return data.text;
      })();
      work.catch(() => {});
      return await Promise.race([work, this.stopped]);
    } catch (error) {
      if (this.cancelled || error instanceof UserError) throw error;
      console.error(error);
      throw new UserError(this.reading
        ? 'The engine could not read this image. Try a smaller or clearer version.'
        : 'The OCR engine or language data could not be loaded. Check your connection and try again.');
    } finally {
      clearInterval(watchdog);
      // Ending the worker frees its memory, including its copy of the image.
      workerPromise?.then((worker) => worker.terminate()).catch(() => {});
    }
  }
}

/* =====================================================================
   6. Exports
   ===================================================================== */
function saveBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

/* Characters the standard PDF fonts can show (Windows-1252) */
const PDF_FONT_SAFE = /^[\n\x20-\x7e\xa0-\xff€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”•–—˜™š›œžŸ]*$/;

async function buildPdf(text) {
  const { jsPDF } = await loadLib('jspdf');
  const doc = new jsPDF({ unit: 'pt', format: 'a4', compress: true });
  const clean = text.replace(/\t/g, '    ');
  if (PDF_FONT_SAFE.test(clean)) writePdfText(doc, clean);
  else writePdfImages(doc, clean);
  return doc.output('blob');
}

const PDF_MARGIN = 56;
const PDF_LEADING = 17;

function writePdfText(doc, text) {
  const width = doc.internal.pageSize.getWidth() - PDF_MARGIN * 2;
  const bottom = doc.internal.pageSize.getHeight() - PDF_MARGIN;
  doc.setFont('helvetica', 'normal').setFontSize(11.5);
  let y = PDF_MARGIN + 10;
  for (const line of doc.splitTextToSize(text, width)) {
    if (y > bottom) { doc.addPage(); y = PDF_MARGIN + 10; }
    if (line) doc.text(line, PDF_MARGIN, y);
    y += PDF_LEADING;
  }
}

/* jsPDF cannot join Tamil or Devanagari letters correctly, so the browser draws
   those pages and they go into the PDF as images. */
function writePdfImages(doc, text) {
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const scale = 2.5;
  const leading = 20;
  const canvas = document.createElement('canvas');
  canvas.width = Math.round(pageWidth * scale);
  canvas.height = Math.round(pageHeight * scale);
  const ctx = canvas.getContext('2d');
  ctx.scale(scale, scale);
  ctx.font = '12px "Noto Sans Tamil", "Noto Sans Devanagari", "Nirmala UI", "Tamil Sangam MN", "Kohinoor Devanagari", Arial, sans-serif';

  const lines = wrapForCanvas(ctx, text, pageWidth - PDF_MARGIN * 2);
  const perPage = Math.floor((pageHeight - PDF_MARGIN * 2) / leading);
  for (let start = 0; start < lines.length; start += perPage) {
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, pageWidth, pageHeight);
    ctx.fillStyle = '#111';
    lines.slice(start, start + perPage).forEach((line, i) => ctx.fillText(line, PDF_MARGIN, PDF_MARGIN + 12 + i * leading));
    if (start) doc.addPage();
    doc.addImage(canvas.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, pageWidth, pageHeight);
  }
  releaseCanvas(canvas);
}

function wrapForCanvas(ctx, text, maxWidth) {
  const fits = (s) => ctx.measureText(s).width <= maxWidth;
  const out = [];
  for (const paragraph of text.split('\n')) {
    let line = '';
    for (const token of paragraph.split(/(\s+)/)) {
      if (fits(line + token)) { line += token; continue; }
      if (line.trim()) { out.push(line.trimEnd()); line = ''; }
      if (!token.trim()) continue;
      for (const letter of fits(token) ? [token] : graphemes(token)) {
        if (line && !fits(line + letter)) { out.push(line); line = ''; }
        line += letter;
      }
    }
    out.push(line.trimEnd());
  }
  return out;
}

async function buildDocx(text) {
  const { Document, Packer, Paragraph, TextRun } = await loadLib('docx');
  const complexFont = /[ऀ-ॿ஀-௿]/.test(text) ? 'Nirmala UI' : 'Calibri';
  const font = { ascii: 'Calibri', hAnsi: 'Calibri', cs: complexFont };
  const safe = text.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]/g, '');   // not allowed in XML
  return Packer.toBlob(new Document({
    creator: 'Textify OCR',
    title: 'Extracted text',
    sections: [{
      children: safe.split('\n').map((line) => new Paragraph({
        spacing: { after: 80 },
        children: [new TextRun({ text: line, font, size: 23 })]
      }))
    }]
  }));
}

/* =====================================================================
   7. Page behaviour
   ===================================================================== */
const PRESETS = {
  image:      { title: 'Image to Text', accept: EXTENSIONS },
  jpg:        { title: 'JPG to Text', accept: ['jpg', 'jpeg'] },
  png:        { title: 'PNG to Text', accept: ['png'] },
  screenshot: { title: 'Screenshot to Text', accept: EXTENSIONS, note: 'Copy a screenshot, then paste it here with Ctrl+V or ⌘V. You can also add a saved one.' },
  tamil:      { title: 'Tamil Image to Text', accept: EXTENSIONS, lang: 'tam' },
  hindi:      { title: 'Hindi Image to Text', accept: EXTENSIONS, lang: 'hin' }
};

document.addEventListener('DOMContentLoaded', () => {
  initTheme();
  initNavigation();
  initContact();
  initConverter();
  initAds();
  $('year').textContent = new Date().getFullYear();
  $('toastAction').addEventListener('click', () => {
    toastUndo?.();
    window.bootstrap?.Toast.getInstance($('toast'))?.hide();
  });
});

function initTheme() {
  const button = $('themeToggle');
  const render = () => {
    const dark = root.dataset.bsTheme === 'dark';
    button.setAttribute('aria-label', dark ? 'Switch to light mode' : 'Switch to dark mode');
    button.firstElementChild.className = `bi ${dark ? 'bi-sun' : 'bi-moon-stars'}`;
    document.querySelector('meta[name="theme-color"]').content = dark ? '#0e1021' : '#ffffff';
  };
  button.addEventListener('click', () => {
    root.dataset.bsTheme = root.dataset.bsTheme === 'dark' ? 'light' : 'dark';
    try { localStorage.setItem('textify-theme', root.dataset.bsTheme); } catch { /* private mode */ }
    render();
  });
  render();
}

function initNavigation() {
  const menu = $('mainNav');
  menu.addEventListener('click', (event) => {
    if (event.target.closest('a') && menu.classList.contains('show')) bootstrap.Collapse.getOrCreateInstance(menu).hide();
  });

  // #privacy, #terms and #disclaimer open dialogs, so they can be linked to directly.
  const clearHash = () => history.replaceState(null, '', location.pathname + location.search);
  const followHash = () => {
    const hash = location.hash.slice(1);
    const dialog = [...document.querySelectorAll('.modal[data-hash]')].find((el) => el.dataset.hash === hash);
    if (dialog && window.bootstrap) {
      bootstrap.Modal.getOrCreateInstance(dialog).show();
      dialog.addEventListener('hidden.bs.modal', clearHash, { once: true });
    }
    $('pdf-to-text').classList.toggle('is-highlighted', hash === 'pdf-to-text');
  };
  addEventListener('hashchange', followHash);
  followHash();
}

function initContact() {
  document.querySelectorAll('[data-contact-link]').forEach((a) => { a.href = `mailto:${CONFIG.contactEmail}`; });
  document.querySelectorAll('[data-contact-text]').forEach((el) => { el.textContent = CONFIG.contactEmail; });
  $('copyEmailBtn').addEventListener('click', async () => {
    try {
      await writeClipboard(CONFIG.contactEmail);
      notify('Email address copied');
    } catch (error) { notify(error.message, { type: 'error' }); }
  });
}

function initConverter() {
  const input = $('fileInput');
  const output = $('output');
  const language = $('langSelect');
  const previewImg = $('previewImg');
  const sourcePane = document.querySelector('.pane-source');
  const exportButtons = ['copyBtn', 'txtBtn', 'pdfBtn', 'docxBtn', 'clearBtn'].map($);

  let current = null;       // { file, url }
  let job = null;           // running OcrJob
  let loadToken = 0;        // lets the newest file win if two are added quickly
  let resultName = 'extracted-text';

  /* ----- messages ----- */
  const showError = (message) => {
    $('errorText').textContent = message;
    $('errorBox').hidden = false;
  };
  const clearError = () => { $('errorBox').hidden = true; };
  const messageFor = (error) => {
    if (error instanceof UserError) return error.message;
    console.error(error);
    return 'Something went wrong. Please try again.';
  };

  /* ----- choosing an image ----- */
  async function setFile(file) {
    if (!file || job) return;
    clearError();
    const token = ++loadToken;
    let url;
    try {
      await validateFile(file);
      url = URL.createObjectURL(file);
      const probe = new Image();
      probe.src = url;
      try { await probe.decode(); } catch {
        throw new UserError('That image is damaged or cannot be opened. Try saving it again in another format.');
      }
      if (token !== loadToken) { URL.revokeObjectURL(url); return; }

      if (current) URL.revokeObjectURL(current.url);
      current = { file, url };
      previewImg.src = url;
      $('fileName').textContent = file.name;
      $('fileName').title = file.name;
      $('fileInfo').textContent = `${formatBytes(file.size)}, ${probe.naturalWidth} × ${probe.naturalHeight} pixels`;
      $('dropzone').hidden = true;
      $('previewPanel').hidden = false;
      $('extractBtn').disabled = false;
      $('extractBtn').focus({ preventScroll: true });
      loadLib('tesseract').catch(() => {});      // get a head start; errors surface on Extract
    } catch (error) {
      if (url) URL.revokeObjectURL(url);
      if (token === loadToken) showError(messageFor(error));
    }
  }

  function removeFile() {
    loadToken++;
    if (current) URL.revokeObjectURL(current.url);
    current = null;
    previewImg.removeAttribute('src');
    $('previewPanel').hidden = true;
    $('dropzone').hidden = false;
    $('extractBtn').disabled = true;
    clearError();
    $('browseBtn').focus({ preventScroll: true });
  }

  const browse = () => input.click();
  input.addEventListener('change', () => {
    setFile(input.files[0]);
    input.value = '';                            // so the same file can be chosen again
  });
  $('browseBtn').addEventListener('click', browse);
  $('replaceBtn').addEventListener('click', browse);
  $('removeBtn').addEventListener('click', removeFile);
  $('dropzone').addEventListener('click', (event) => { if (!event.target.closest('button')) browse(); });
  $('sampleBtn').addEventListener('click', async () => setFile(await createSampleFile(language.value)));

  /* Drag and drop. Dropping a file anywhere else must not make the browser leave the page. */
  const carriesFiles = (event) => [...(event.dataTransfer?.types ?? [])].includes('Files');
  addEventListener('dragover', (event) => {
    if (!carriesFiles(event)) return;
    event.preventDefault();
    const inside = sourcePane.contains(event.target) && !job;
    event.dataTransfer.dropEffect = inside ? 'copy' : 'none';
    sourcePane.classList.toggle('is-dragging', inside);
  });
  addEventListener('dragleave', (event) => { if (!event.relatedTarget) sourcePane.classList.remove('is-dragging'); });
  addEventListener('drop', (event) => {
    if (!carriesFiles(event)) return;
    event.preventDefault();
    sourcePane.classList.remove('is-dragging');
    if (!sourcePane.contains(event.target)) return;
    const files = event.dataTransfer.files;
    if (files.length > 1) notify('One image at a time, so the first one was used', { type: 'info' });
    setFile(files[0]);
  });

  addEventListener('paste', (event) => {
    const file = [...(event.clipboardData?.files ?? [])].find((f) => f.type.startsWith('image/'));
    if (!file) return;                           // ordinary text paste
    event.preventDefault();
    setFile(file);
    $('tool').scrollIntoView();
  });

  /* ----- language and presets ----- */
  const updateLanguage = () => { $('mixedRow').hidden = !['tam', 'hin'].includes(language.value); };
  language.addEventListener('change', updateLanguage);
  updateLanguage();                              // browsers may restore an earlier choice

  const defaultNote = $('toolSubtitle').textContent;
  document.querySelectorAll('[data-preset]').forEach((link) => link.addEventListener('click', () => {
    const preset = PRESETS[link.dataset.preset];
    $('toolTitle').textContent = preset.title;
    $('toolSubtitle').textContent = preset.note ?? defaultNote;
    input.accept = preset.accept.map((ext) => `.${ext}`).join(',');
    if (preset.lang && !job) { language.value = preset.lang; updateLanguage(); }
  }));

  /* ----- extraction ----- */
  function setBusy(busy) {
    ['replaceBtn', 'removeBtn', 'langSelect', 'mixedEnglish'].forEach((id) => { $(id).disabled = busy; });
    $('extractBtn').disabled = busy || !current;
    $('extractSpinner').hidden = !busy;
    $('extractLabel').textContent = busy ? 'Extracting…' : 'Extract Text';
    $('progressPanel').hidden = !busy;
    sourcePane.setAttribute('aria-busy', busy);
  }

  function showProgress(percent, label) {
    if ($('statusText').textContent !== label) $('statusText').textContent = label;
    $('progressPct').textContent = `${percent}%`;
    $('progressBar').setAttribute('aria-valuenow', percent);
    $('progressBar').firstElementChild.style.width = `${percent}%`;
  }

  async function extract() {
    if (!current || job) return;
    clearError();
    const lang = language.value;
    const withEnglish = !$('mixedRow').hidden && $('mixedEnglish').checked;
    const name = current.file.name.replace(/\.[^.]+$/, '') || 'image';
    let canvas;
    job = new OcrJob(showProgress);
    setBusy(true);
    showProgress(0, 'Preparing your image…');
    try {
      canvas = prepareCanvas(previewImg);
      const raw = await job.run(canvas, withEnglish ? [lang, 'eng'] : [lang]);
      // The Tamil model adds invisible joiners after the pulli, which would break searching the text.
      const text = raw.replace(/\f/g, '').replace(/\u0bcd\u200c(?!\u0bb7)/g, '\u0bcd').trim();
      if (!text) throw new UserError('No text was found. Check that the right language is selected, or try a sharper, closer image.');
      output.value = text;
      output.lang = { eng: 'en', tam: 'ta', hin: 'hi', fra: 'fr', deu: 'de', spa: 'es' }[lang];
      output.scrollTop = 0;
      resultName = `${name}-text`;
      updateCounts();
      notify('Text extracted. Check it against your image.');
      if (matchMedia('(max-width: 991.98px)').matches) document.querySelector('.pane-result').scrollIntoView();
    } catch (error) {
      if (job.cancelled) notify('Extraction cancelled', { type: 'info' });
      else showError(messageFor(error));
    } finally {
      releaseCanvas(canvas);
      job = null;
      setBusy(false);
    }
  }
  $('extractBtn').addEventListener('click', extract);
  $('cancelBtn').addEventListener('click', () => job?.cancel());

  /* ----- result ----- */
  function updateCounts() {
    const text = output.value;
    const words = text.trim() ? text.trim().split(/\s+/).length : 0;
    $('wordCount').textContent = words.toLocaleString('en');
    $('charCount').textContent = graphemes(text).length.toLocaleString('en');
    $('lineCount').textContent = (text ? text.split('\n').length : 0).toLocaleString('en');
    exportButtons.forEach((button) => { button.disabled = !text.trim(); });
  }
  let countTimer;
  output.addEventListener('input', () => {
    clearTimeout(countTimer);
    countTimer = setTimeout(updateCounts, 80);
  });
  output.value = '';                             // do not let the browser restore earlier text
  updateCounts();

  $('copyBtn').addEventListener('click', async () => {
    try {
      await writeClipboard(output.value);
      notify('Text copied');
    } catch (error) { notify(messageFor(error), { type: 'error' }); }
  });

  function onDownload(id, extension, build) {
    $(id).addEventListener('click', async () => {
      const button = $(id);
      button.disabled = true;
      try {
        saveBlob(await build(output.value), `${resultName}.${extension}`);
        notify(`${extension.toUpperCase()} download started`);
      } catch (error) {
        notify(messageFor(error), { type: 'error' });
      } finally {
        button.disabled = !output.value.trim();
      }
    });
  }
  onDownload('txtBtn', 'txt', (text) => new Blob([text], { type: 'text/plain;charset=utf-8' }));
  onDownload('pdfBtn', 'pdf', buildPdf);
  onDownload('docxBtn', 'docx', buildDocx);

  $('clearBtn').addEventListener('click', () => {
    const previous = output.value;
    output.value = '';
    updateCounts();
    output.focus({ preventScroll: true });
    notify('Text cleared', { undo: () => { output.value = previous; updateCounts(); } });
  });
  // Forget cleared text once it can no longer be restored.
  $('toast').addEventListener('hidden.bs.toast', () => { toastUndo = null; });
}

function initAds() {
  if (!activeAdSlots.length) return;
  const loader = document.createElement('script');
  loader.async = true;
  loader.crossOrigin = 'anonymous';
  loader.src = `https://pagead2.googlesyndication.com/pagead/js/adsbygoogle.js?client=${CONFIG.ads.client}`;
  document.head.append(loader);

  for (const name of activeAdSlots) {
    const slot = document.querySelector(`[data-ad-slot="${name}"]`);
    const label = document.createElement('span');
    label.className = 'ad-label';
    label.textContent = 'Advertisement';
    const unit = document.createElement('ins');
    unit.className = 'adsbygoogle';
    unit.dataset.adClient = CONFIG.ads.client;
    unit.dataset.adSlot = CONFIG.ads.slots[name];
    if (name !== 'header') {
      unit.dataset.adFormat = 'auto';
      unit.dataset.fullWidthResponsive = 'true';
    }
    slot.append(label, unit);
    (window.adsbygoogle = window.adsbygoogle || []).push({});
  }
}
