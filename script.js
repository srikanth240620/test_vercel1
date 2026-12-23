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
  readTimeoutMs: 90000     // give up if an image has produced nothing after this long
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
const setIcon = (svg, name) => svg.firstElementChild.setAttribute('href', `#i-${name}`);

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
  setIcon($('toastIcon'), { error: 'exclamation-circle-fill', info: 'info-circle-fill', success: 'check-circle-fill' }[type]);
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
  else if (area > 5e6) scale = Math.sqrt(5e6 / area);     // more detail than this only costs time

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

/* A test image, drawn locally and then read by the real engine. */
function createSampleFile() {
  const canvas = document.createElement('canvas');
  canvas.width = 1200;
  canvas.height = 760;
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = '#fbfaf5';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.fillStyle = '#1d1d26';
  ctx.font = '62px Georgia, serif';
  ['The library opens at nine', 'on weekdays. Please return', 'all books before Friday.', 'Late fee: 25.50 per week']
    .forEach((line, i) => ctx.fillText(line, 110, 190 + i * 130, 1000));
  return new Promise((resolve) => canvas.toBlob((blob) => {
    releaseCanvas(canvas);
    resolve(new File([blob], 'sample.png', { type: 'image/png' }));
  }, 'image/png'));
}

/* =====================================================================
   5. OCR with automatic language detection

   Every image is read as English first, on an engine that is already running.
   High confidence means the text uses the Latin alphabet, and usually we are done.
   Low confidence means another script: a separate script detector names it, and the
   matching language data reads the image again.
   ===================================================================== */
// Tesseract's own "fast" data: smaller downloads and quicker reading than the default set.
const LANG_DATA = 'https://cdn.jsdelivr.net/gh/tesseract-ocr/tessdata_fast@4.1.0';

// code: [name shown to visitors, HTML language code]
const LANGUAGES = {
  eng: ['English', 'en'], tam: ['Tamil', 'ta'], hin: ['Hindi', 'hi'], tel: ['Telugu', 'te'],
  kan: ['Kannada', 'kn'], mal: ['Malayalam', 'ml'], ben: ['Bengali', 'bn'], mar: ['Marathi', 'mr'],
  guj: ['Gujarati', 'gu'], pan: ['Punjabi', 'pa'], ori: ['Odia', 'or'], urd: ['Urdu', 'ur'],
  nep: ['Nepali', 'ne'], sin: ['Sinhala', 'si'], ara: ['Arabic', 'ar'], fas: ['Persian', 'fa'],
  heb: ['Hebrew', 'he'], chi_sim: ['Chinese (Simplified)', 'zh-Hans'], chi_tra: ['Chinese (Traditional)', 'zh-Hant'],
  jpn: ['Japanese', 'ja'], kor: ['Korean', 'ko'], tha: ['Thai', 'th'], vie: ['Vietnamese', 'vi'],
  ind: ['Indonesian', 'id'], msa: ['Malay', 'ms'], fil: ['Filipino', 'fil'], mya: ['Burmese', 'my'],
  khm: ['Khmer', 'km'], lao: ['Lao', 'lo'], fra: ['French', 'fr'], deu: ['German', 'de'],
  spa: ['Spanish', 'es'], por: ['Portuguese', 'pt'], ita: ['Italian', 'it'], nld: ['Dutch', 'nl'],
  pol: ['Polish', 'pl'], tur: ['Turkish', 'tr'], swe: ['Swedish', 'sv'], dan: ['Danish', 'da'],
  nor: ['Norwegian', 'no'], fin: ['Finnish', 'fi'], ces: ['Czech', 'cs'], hun: ['Hungarian', 'hu'],
  ron: ['Romanian', 'ro'], ell: ['Greek', 'el'], rus: ['Russian', 'ru'], ukr: ['Ukrainian', 'uk'],
  kat: ['Georgian', 'ka'], hye: ['Armenian', 'hy'], amh: ['Amharic', 'am']
};

// Script detector name -> [language to load, letters that prove it was right]
const SCRIPTS = {
  Tamil: ['tam', /\p{Script=Tamil}/gu], Devanagari: ['hin', /\p{Script=Devanagari}/gu],
  Telugu: ['tel', /\p{Script=Telugu}/gu], Kannada: ['kan', /\p{Script=Kannada}/gu],
  Malayalam: ['mal', /\p{Script=Malayalam}/gu], Bengali: ['ben', /\p{Script=Bengali}/gu],
  Gujarati: ['guj', /\p{Script=Gujarati}/gu], Gurmukhi: ['pan', /\p{Script=Gurmukhi}/gu],
  Oriya: ['ori', /\p{Script=Oriya}/gu], Sinhala: ['sin', /\p{Script=Sinhala}/gu],
  Arabic: ['ara', /\p{Script=Arabic}/gu], Hebrew: ['heb', /\p{Script=Hebrew}/gu],
  Cyrillic: ['rus', /\p{Script=Cyrillic}/gu], Greek: ['ell', /\p{Script=Greek}/gu],
  Thai: ['tha', /\p{Script=Thai}/gu], Han: ['chi_sim', /\p{Script=Han}/gu],
  Japanese: ['jpn', /[\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Han}]/gu],
  Hangul: ['kor', /\p{Script=Hangul}/gu], Korean: ['kor', /\p{Script=Hangul}/gu],
  Myanmar: ['mya', /\p{Script=Myanmar}/gu], Khmer: ['khm', /\p{Script=Khmer}/gu],
  Lao: ['lao', /\p{Script=Lao}/gu], Georgian: ['kat', /\p{Script=Georgian}/gu],
  Armenian: ['hye', /\p{Script=Armenian}/gu], Ethiopic: ['amh', /\p{Script=Ethiopic}/gu]
};
// The detector often misses these on short text, so they are tried together when it has no answer.
const FALLBACK_GROUPS = [
  ['Bengali', 'Gujarati', 'Gurmukhi', 'Hangul', 'Arabic'],
  ['Tamil', 'Telugu', 'Kannada', 'Malayalam']
];

// Common short words (without accents) that tell Latin-alphabet languages apart.
const COMMON_WORDS = Object.entries({
  eng: 'the and of to is in for with that on are this be from your by at or as it you not we was have all',
  fra: 'le la les des et est une un du pour que dans qui sur pas vous nous avec sont au aux ce cette par plus merci',
  deu: 'der die das und ist nicht ein eine mit fur von zu den dem sie wir auf im sich auch werden bei oder bitte',
  spa: 'el la los las de que y en un una por con para es del se su al como esta gracias mas pero',
  por: 'o os as de que e em um uma por com para nao do da dos das no na se ao sao voce mais',
  ita: 'il lo gli di che e in un una per con non del della dei sono al si come alla questo piu grazie',
  nld: 'de het een en van is dat niet op te zijn voor met die aan er bij ook naar uw wij',
  ind: 'yang dan di ini itu dengan untuk dari tidak pada adalah ke dalam akan kami anda atau juga',
  tur: 've bir bu icin ile da de cok olarak daha ne gibi var olan ya sonra kadar',
  pol: 'i w na z do sie nie to jest ze o jak po za od dla przez oraz lub',
  swe: 'och att det i en som ar pa av for med den till inte om ett har de kan',
  vie: 'va cua la co khong cho nguoi trong duoc mot cac voi nay da nhung den tai khi'
}).map(([code, words]) => [code, new Set(words.split(' '))]);

function guessLatinLanguage(text) {
  const words = text.toLowerCase().normalize('NFD').replace(/\p{M}/gu, '').match(/\p{L}+/gu) ?? [];
  if (words.length < 5) return 'eng';
  const scored = COMMON_WORDS
    .map(([code, set]) => [code, words.filter((w) => set.has(w)).length])
    .sort((a, b) => b[1] - a[1]);
  const english = scored.find(([code]) => code === 'eng')[1];
  const [code, hits] = scored[0];
  return hits >= 2 && hits > english * 1.3 && hits / words.length > 0.12 ? code : 'eng';
}

function withTimeout(promise) {
  let timer;
  const limit = new Promise((_, reject) => {
    timer = setTimeout(() => reject(new UserError('The reading data is taking too long to download. Check your connection and try again.')), CONFIG.readTimeoutMs);
  });
  return Promise.race([promise, limit]).finally(() => clearTimeout(timer));
}

const Ocr = {
  workers: {},             // english, detector, other: started once and kept warm

  /* createWorker() never settles if a download fails; its error callback is the only signal. */
  start(name, languages, mode, options = {}) {
    this.workers[name] ??= new Promise((resolve, reject) => {
      loadLib('tesseract').then((Tesseract) => Tesseract.createWorker(languages, mode, {
        langPath: LANG_DATA, gzip: false, errorHandler: reject, ...options
      })).then(async (worker) => {
        await worker.setParameters({ tessedit_pageseg_mode: '3' });
        resolve(worker);
      }).catch(reject);
    }).catch((error) => {
      delete this.workers[name];       // allow a retry
      throw error;
    });
    return this.workers[name];
  },
  english() { return this.start('english', 'eng', 1); },
  detector() { return this.start('detector', 'osd', 0, { legacyCore: true, legacyLang: true }); },

  /* One extra engine is reused for every other language. Calls queue so they cannot mix. */
  queue: Promise.resolve(),
  otherLanguages: '',
  read(languages, image) {
    const key = languages.join('+');
    const task = this.queue.then(async () => {
      if (key === 'eng') return this.recognize(await this.english(), image);
      const fresh = !this.workers.other;
      const worker = await this.start('other', languages, 1);
      if (!fresh && key !== this.otherLanguages) {
        this.otherLanguages = '';
        await worker.reinitialize(languages, 1);
      }
      // Automatic layout (3) breaks Korean lines apart, so Korean is read as one block (6).
      await worker.setParameters({ tessedit_pageseg_mode: key === 'kor' ? '6' : '3' });
      this.otherLanguages = key;
      return this.recognize(worker, image);
    });
    this.queue = task.catch(() => {});
    return task;
  },

  async recognize(worker, image) {
    const { data } = await worker.recognize(image, {}, { text: true, blocks: true });
    // Some models add invisible joiners after the Tamil pulli, which would break searching the text.
    const text = data.text.replace(/\f/g, '').replace(/\u0bcd\u200c(?!\u0bb7)/g, '\u0bcd').trim();
    const words = (data.blocks ?? []).flatMap((b) => b.paragraphs.flatMap((p) => p.lines.flatMap((l) => l.words)));
    const letters = (list) => list.reduce((sum, word) => sum + word.text.length, 0);
    return {
      text,
      confidence: text ? data.confidence : 0,
      sure: words.filter((word) => word.confidence >= 75),
      doubtful: letters(words.filter((word) => word.confidence < 50)) / Math.max(1, letters(words))
    };
  },

  async detect(image) {
    try { return (await (await this.detector()).detect(image)).data; } catch { return null; }   // too little text
  }
};

/* Hides words that were read confidently, so the script detector only sees the rest of a mixed page. */
function maskWords(canvas, words) {
  const out = document.createElement('canvas');
  out.width = canvas.width;
  out.height = canvas.height;
  const ctx = out.getContext('2d');
  ctx.drawImage(canvas, 0, 0);
  ctx.fillStyle = '#fff';
  for (const { bbox: b } of words) ctx.fillRect(b.x0 - 3, b.y0 - 3, b.x1 - b.x0 + 6, b.y1 - b.y0 + 6);
  return out;
}

const toBlob = (canvas) => new Promise((resolve) => canvas.toBlob(resolve, 'image/png'));

function rotated(canvas, degrees) {
  const out = document.createElement('canvas');
  const sideways = degrees % 180 !== 0;
  out.width = sideways ? canvas.height : canvas.width;
  out.height = sideways ? canvas.width : canvas.height;
  const ctx = out.getContext('2d');
  ctx.translate(out.width / 2, out.height / 2);
  ctx.rotate(degrees * Math.PI / 180);
  ctx.drawImage(canvas, -canvas.width / 2, -canvas.height / 2);
  return out;
}

/* Returns { text, language }. `chosen` skips detection, `hint` is tried first,
   `onDraft` receives a usable early result while a better one is prepared. */
async function readImage(img, { chosen, hint, onDraft, isStale }) {
  let canvas = prepareCanvas(img);
  try {
    let image = await toBlob(canvas);
    if (chosen) {
      return { ...(await Ocr.read(dataFor(chosen), image)), language: chosen };
    }

    const tryScript = async (name) => {
      const [language, letters] = SCRIPTS[name];
      const result = await Ocr.read(dataFor(language), image);
      const share = (result.text.match(letters)?.length ?? 0) / Math.max(1, result.text.match(/[\p{L}\p{M}]/gu)?.length ?? 0);
      return { ...result, language, share, good: result.confidence >= 75 && share > 0.15 };
    };

    if (hint) {
      const result = await tryScript(hint);
      if (result.good) return result;
    }

    const detecting = Ocr.detect(image);
    let english = await Ocr.read(['eng'], image);
    if (isStale()) return english;

    const isDoubtful = (r) => r.confidence < 70 || r.doubtful > 0.15;
    if (isDoubtful(english)) {
      let found = await detecting;
      if (isStale()) return english;

      // Turn sideways or upside-down photos the right way up and read them again.
      if (found?.orientation_degrees && found.orientation_confidence > 3) {
        const upright = rotated(canvas, found.orientation_degrees);
        releaseCanvas(canvas);
        canvas = upright;
        image = await toBlob(canvas);
        english = await Ocr.read(['eng'], image);
      }

      // English mixed with another script: look again at only the words English could not explain.
      const isMixed = english.sure.length > 2;
      if (isMixed && isDoubtful(english) && (!SCRIPTS[found?.script])) {
        const masked = maskWords(canvas, english.sure);
        found = await Ocr.detect(await toBlob(masked));
        releaseCanvas(masked);
        if (isStale()) return english;
      }

      if (isDoubtful(english) && found?.script !== 'Latin') {
        const attempts = [];
        const detected = SCRIPTS[found?.script] ? found.script : null;
        // With no detected script, fairly confident English is just a difficult English image.
        if (!detected && (english.confidence >= 60 || !english.text)) return { ...english, language: 'eng' };

        for (const name of new Set([detected, 'Devanagari'].filter(Boolean))) {
          const result = await tryScript(name);
          if (result.good || isStale()) return result;
          attempts.push(result);
        }
        for (const group of FALLBACK_GROUPS) {
          const mixed = await Ocr.read(group.map((name) => SCRIPTS[name][0]), image);
          if (isStale()) return mixed;
          const [winner] = group
            .map((name) => [name, mixed.text.match(SCRIPTS[name][1])?.length ?? 0])
            .sort((x, y) => y[1] - x[1]);
          if (winner[1] < 4) continue;
          const result = await tryScript(winner[0]);
          if (result.good || isStale()) return result;
          attempts.push(result);
        }

        const best = attempts.filter((a) => a.share > 0.15).sort((a, b) => b.confidence - a.confidence)[0];
        if (best && best.confidence > english.confidence + 5) return best;
      }
    }

    const language = guessLatinLanguage(english.text);
    if (language !== 'eng') {
      onDraft({ ...english, language });          // readable now; accents are corrected a moment later
      const better = await Ocr.read([language], image);
      if (better.confidence >= english.confidence - 8) return { ...better, language };
    }
    return { ...english, language: 'eng' };
  } finally {
    releaseCanvas(canvas);
  }
}

// These already know the Latin alphabet. Every other language is read together with English.
const READS_LATIN = new Set('eng vie ind msa fil fra deu spa por ita nld pol tur swe dan nor fin ces hun ron chi_sim chi_tra jpn kor'.split(' '));
const dataFor = (language) => (READS_LATIN.has(language) ? [language] : [language, 'eng']);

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

const RIGHT_TO_LEFT = /[\u0590-\u08ff]/;

/* jsPDF cannot shape Tamil, Hindi, Arabic and similar scripts, so the browser draws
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

  const rtl = RIGHT_TO_LEFT.test(text);
  ctx.direction = rtl ? 'rtl' : 'ltr';
  ctx.textAlign = 'start';
  const x = rtl ? pageWidth - PDF_MARGIN : PDF_MARGIN;

  const lines = wrapForCanvas(ctx, text, pageWidth - PDF_MARGIN * 2);
  const perPage = Math.floor((pageHeight - PDF_MARGIN * 2) / leading);
  for (let start = 0; start < lines.length; start += perPage) {
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, pageWidth, pageHeight);
    ctx.fillStyle = '#111';
    lines.slice(start, start + perPage).forEach((line, i) => ctx.fillText(line, x, PDF_MARGIN + 12 + i * leading));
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
        bidirectional: RIGHT_TO_LEFT.test(line),
        children: [new TextRun({ text: line, font, size: 23, rightToLeft: RIGHT_TO_LEFT.test(line) })]
      }))
    }]
  }));
}

/* =====================================================================
   7. Page behaviour
   ===================================================================== */
const PRESETS = {
  image:      { title: 'Drop your image here', accept: EXTENSIONS },
  jpg:        { title: 'Drop your JPG here', accept: ['jpg', 'jpeg'] },
  png:        { title: 'Drop your PNG here', accept: ['png'] },
  screenshot: { title: 'Paste your screenshot with Ctrl+V or ⌘V', accept: EXTENSIONS },
  tamil:      { title: 'Drop your Tamil image here', accept: EXTENSIONS, hint: 'Tamil' },
  hindi:      { title: 'Drop your Hindi image here', accept: EXTENSIONS, hint: 'Devanagari' }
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
    setIcon(button.firstElementChild, dark ? 'sun' : 'moon-stars');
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
  const tool = $('tool');
  const exportButtons = ['copyBtn', 'txtBtn', 'pdfBtn', 'docxBtn', 'clearBtn'].map($);

  let current = null;       // { file, url }
  let hint = null;          // script suggested by the tool card that was clicked
  let turn = 0;             // increases with every image or language change; older work is ignored
  let resultName = 'extracted-text';

  /* ----- start the engine before it is needed ----- */
  const saveData = navigator.connection?.saveData;
  const warmEnglish = () => Ocr.english().catch(() => {});
  const warmAll = () => { warmEnglish(); Ocr.detector().catch(() => {}); };
  if (!saveData) {
    const whenIdle = window.requestIdleCallback ?? ((fn) => setTimeout(fn, 300));
    if (document.readyState === 'complete') whenIdle(warmEnglish);
    else addEventListener('load', () => whenIdle(warmEnglish));
  }
  // Moving to the upload box, or opening the file picker, gives time to load the script detector too.
  ['pointerenter', 'focusin', 'touchstart'].forEach((type) => tool.addEventListener(type, warmAll, { once: true, passive: true }));

  /* ----- messages ----- */
  const showError = (message) => {
    $('errorText').textContent = message;
    $('errorBox').hidden = false;
  };
  const clearError = () => { $('errorBox').hidden = true; };
  const messageFor = (error) => {
    if (error instanceof UserError) return error.message;
    console.error(error);
    return 'The reading engine could not be loaded. Check your connection and try again.';
  };

  /* ----- language list: automatic unless the visitor overrides it ----- */
  const auto = new Option('Detect automatically', '');
  language.append(auto, ...Object.entries(LANGUAGES)
    .map(([code, [name]]) => new Option(name, code))
    .sort((a, b) => a.text.localeCompare(b.text)));
  language.value = '';
  language.addEventListener('change', () => {
    auto.text = 'Detect automatically';
    extract();
  });

  /* ----- choosing an image ----- */
  async function setFile(file) {
    if (!file) return;
    warmAll();
    clearError();
    const mine = ++turn;
    let url;
    try {
      await validateFile(file);
      url = URL.createObjectURL(file);
      const probe = new Image();
      probe.src = url;
      try { await probe.decode(); } catch {
        throw new UserError('That image is damaged or cannot be opened. Try saving it again in another format.');
      }
      if (mine !== turn) { URL.revokeObjectURL(url); return; }

      if (current) URL.revokeObjectURL(current.url);
      current = { file, url };
      previewImg.src = url;
      $('fileName').textContent = $('fileName').title = file.name;
      $('fileInfo').textContent = `${formatBytes(file.size)}, ${probe.naturalWidth} × ${probe.naturalHeight} pixels`;
      $('dropzone').hidden = true;
      $('workspace').hidden = false;
      language.value = '';
      auto.text = 'Detect automatically';
      await extract(probe);
    } catch (error) {
      if (url && current?.url !== url) URL.revokeObjectURL(url);
      if (mine === turn) showError(messageFor(error));
    }
  }

  function removeFile() {
    turn++;
    if (current) URL.revokeObjectURL(current.url);
    current = null;
    previewImg.removeAttribute('src');
    output.value = '';
    updateCounts();
    $('workspace').hidden = true;
    $('dropzone').hidden = false;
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
  $('sampleBtn').addEventListener('click', async () => setFile(await createSampleFile()));

  /* Drag and drop. Dropping a file anywhere else must not make the browser leave the page. */
  const carriesFiles = (event) => [...(event.dataTransfer?.types ?? [])].includes('Files');
  addEventListener('dragover', (event) => {
    if (!carriesFiles(event)) return;
    event.preventDefault();
    const inside = tool.contains(event.target);
    event.dataTransfer.dropEffect = inside ? 'copy' : 'none';
    tool.classList.toggle('is-dragging', inside);
  });
  addEventListener('dragleave', (event) => { if (!event.relatedTarget) tool.classList.remove('is-dragging'); });
  addEventListener('drop', (event) => {
    if (!carriesFiles(event)) return;
    event.preventDefault();
    tool.classList.remove('is-dragging');
    if (!tool.contains(event.target)) return;
    const files = event.dataTransfer.files;
    if (files.length > 1) notify('One image at a time, so the first one was used', { type: 'info' });
    setFile(files[0]);
  });

  addEventListener('paste', (event) => {
    const file = [...(event.clipboardData?.files ?? [])].find((f) => f.type.startsWith('image/'));
    if (!file) return;                           // ordinary text paste
    event.preventDefault();
    setFile(file);
    tool.scrollIntoView();
  });

  document.querySelectorAll('[data-preset]').forEach((link) => link.addEventListener('click', () => {
    const preset = PRESETS[link.dataset.preset];
    if (current) removeFile();
    $('dropTitle').textContent = preset.title;
    input.accept = preset.accept.map((ext) => `.${ext}`).join(',');
    hint = preset.hint ?? null;
  }));

  /* ----- extraction: runs by itself for each image and each language change ----- */
  async function extract(img = previewImg) {
    if (!current) return;
    const mine = ++turn;
    const isStale = () => mine !== turn;
    const chosen = language.value;
    let edited = false;
    const markEdited = () => { edited = true; };
    clearError();
    output.value = '';
    updateCounts();
    output.placeholder = 'Reading your image…';
    $('statusText').textContent = '';
    const slow = setTimeout(() => { if (!isStale()) output.placeholder = 'Reading your image… Downloading reading data. This happens only the first time.'; }, 3500);

    const show = (result) => {
      output.value = result.text;
      output.lang = LANGUAGES[result.language][1];
      output.scrollTop = 0;
      if (!chosen) auto.text = `Automatic: ${LANGUAGES[result.language][0]}`;
      resultName = `${current.file.name.replace(/\.[^.]+$/, '') || 'image'}-text`;
      updateCounts();
    };
    output.addEventListener('input', markEdited);
    try {
      const result = await withTimeout(readImage(img, {
        chosen, hint, isStale, onDraft: (draft) => { if (!isStale()) show(draft); }
      }));
      if (isStale()) return;
      if (!result.text) throw new UserError('No text was found in this image. Try a sharper or closer picture.');
      if (!edited) show(result);
      $('statusText').textContent = result.confidence < 65 ? 'Hard to read. Please check the text.' : 'Text ready';
    } catch (error) {
      if (!isStale()) showError(messageFor(error));
    } finally {
      clearTimeout(slow);
      output.removeEventListener('input', markEdited);
      if (!isStale()) output.placeholder = 'No text yet';
    }
  }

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
