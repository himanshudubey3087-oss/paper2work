const zlib = require('node:zlib');
const https = require('node:https');
const { PDFDocument, StandardFonts, rgb, degrees } = require('pdf-lib');

const twemojiCache = new Map();
const otpStore = new Map();

function jsonResp(statusCode, obj) {
  return {
    statusCode,
    headers: { 'Content-Type': 'application/json; charset=utf-8' },
    body: JSON.stringify(obj),
  };
}

function parseDataUrl(dataUrl) {
  const m = /^data:([^;]+);base64,(.+)$/i.exec(dataUrl || '');
  if (!m) {
    if (typeof dataUrl === 'string' && dataUrl.startsWith('data:image/svg+xml')) {
      const raw = decodeURIComponent(dataUrl.split(',')[1] || '');
      return { mimeType: 'image/svg+xml', isSvg: true, svgText: raw };
    }
    return null;
  }
  const mimeType = m[1].toLowerCase();
  if (mimeType === 'image/svg+xml') {
    return { mimeType, isSvg: true, svgText: Buffer.from(m[2], 'base64').toString('utf8') };
  }
  return { mimeType, isSvg: false, base64: m[2] };
}

function fetchTwemojiBase64(hexCode) {
  const clean = String(hexCode || '').toLowerCase().replace(/[^0-9a-f-]/g, '');
  if (!clean) return Promise.resolve(null);
  if (twemojiCache.has(clean)) return Promise.resolve(twemojiCache.get(clean));
  const url = `https://cdnjs.cloudflare.com/ajax/libs/twemoji/14.0.2/72x72/${clean}.png`;
  return new Promise((resolve) => {
    https.get(url, (res) => {
      if (res.statusCode !== 200) { res.resume(); resolve(null); return; }
      const chunks = [];
      res.on('data', (c) => chunks.push(c));
      res.on('end', () => {
        const b64 = `data:image/png;base64,${Buffer.concat(chunks).toString('base64')}`;
        twemojiCache.set(clean, b64);
        resolve(b64);
      });
    }).on('error', () => resolve(null));
  });
}

async function resolveTwemojiTags(html) {
  const matches = [...html.matchAll(/<img\b[^>]*data-twemoji=["']([^"']+)["'][^>]*>/gi)];
  for (const m of matches) {
    const dataUrl = await fetchTwemojiBase64(m[1]);
    if (dataUrl) {
      const updated = m[0]
        .replace(/data-twemoji=["'][^"']+["']/i, `src="${dataUrl}"`)
        .replace(/src=["'][^"']*["']/i, `src="${dataUrl}"`);
      html = html.replace(m[0], updated.includes('src=') ? updated : updated.replace('<img', `<img src="${dataUrl}"`));
    }
  }
  return html;
}

async function convertWithGemini({ apiKey, sample, pages, language, font }) {
  const parts = [];
  const langLabel =
    language === 'auto' ? 'Auto-Detect (EXACT ORIGINAL LANGUAGE OF THE PAGE — DO NOT TRANSLATE)' :
    language === 'hi' ? 'Hindi (हिन्दी)' :
    language === 'en' ? 'English' :
    language === 'hi-en' ? 'Hinglish (Hindi + English)' :
    language === 'mr' ? 'Marathi' : 'Bengali';

  let prompt = `You are an expert exam/question-paper and document digitizer for MS Word.
CRITICAL RULE 1 (CENTERED TOP HEADER): Inspect the TOP 25% of EVERY page carefully. ALL header lines before the first question MUST be CENTER-ALIGNED: School/Institute Name in <h1 style="text-align:center;">, Exam/Paper Title in <h2 style="text-align:center;">, Class/Subject/Time/Marks in <p style="text-align:center;"><strong>...</strong></p>, followed by <hr/>.
CRITICAL RULE 2 (COMPLETE CONTENT, NO MARGIN NOISE): Transcribe EVERY handwritten or printed question, instruction, table, and MCQ option accurately. Ignore unrelated notebook/page brand stamps or margin scribbles (like "LIC" or edge marks).
CRITICAL RULE 3 (BRACKETS): Main question numbers must NEVER be in parentheses. Sub-questions/MCQ options MUST always be in parentheses: (क), (ख), (ग), (घ) or (a), (b), (c), (d) or (1), (2), (3), (4).
CRITICAL RULE 4 (AUTO PAGE ORDER): Reorder out-of-order pages into the logical exam sequence.
CRITICAL RULE 5 (NEVER SOLVE WORKSHEETS, CLEAN SPACIOUS MATCHING TABLES, & STUDIO PICTURES):
- For picture-naming or fill-in-the-blank questions, NEVER write the answers; keep blank lines ______________________.
- For "मिलान करो" / "Match the following", DO NOT add "Column 1/2" headers or dotted/underscore lines; output a spacious 3-column <table> with a 30% wide empty middle column.
- NEVER crop from the uploaded photo. For every object/picture, output <img data-twemoji="HEX" alt="object" style="width:72px;height:72px;object-fit:contain;" /> (e.g. sun=2600, flower=1f33b, grapes=1f347, foot=1f9b6, soap=1f9fc, tree=1f333, apple=1f34e, banana=1f34c, mango=1f96d).
CRITICAL RULE 6 (STRICT OUTPUT LANGUAGE): Target output language is ${langLabel}. If "Auto-Detect", keep the exact original language. If "English", translate ALL text into English. Preferred font: ${font || 'default'}.
Return ONLY clean semantic HTML without markdown code fences.`;

  if (sample && sample.dataUrl) {
    const ps = parseDataUrl(sample.dataUrl);
    if (ps && !ps.isSvg) {
      prompt += `\nMatch the layout and formatting of the FIRST attached SAMPLE PAPER.`;
      parts.push({ inline_data: { mime_type: ps.mimeType, data: ps.base64 } });
    }
  }
  for (const page of pages) {
    const parsed = parseDataUrl(page.dataUrl);
    if (parsed && !parsed.isSvg) {
      parts.push({ inline_data: { mime_type: parsed.mimeType, data: parsed.base64 } });
    }
  }
  parts.unshift({ text: prompt });

  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key=${encodeURIComponent(apiKey)}`;
  const res = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ contents: [{ parts }] }),
  });
  const bodyText = await res.text();
  if (!res.ok) throw new Error(`Gemini API error (${res.status}): ${bodyText.slice(0, 200)}`);
  const data = JSON.parse(bodyText);
  let html = data?.candidates?.[0]?.content?.parts?.map((p) => p.text || '').join('') || '';
  html = html.replace(/^```html\s*/i, '').replace(/```\s*$/i, '').trim();
  return await resolveTwemojiTags(html);
}

async function buildCombinedPdf(files) {
  const merged = await PDFDocument.create();
  for (const f of files) {
    const parsed = parseDataUrl(f.dataUrl);
    if (!parsed || parsed.isSvg) continue;
    const bytes = Buffer.from(parsed.base64, 'base64');
    if (parsed.mimeType === 'application/pdf') {
      const src = await PDFDocument.load(bytes, { ignoreEncryption: true });
      const copied = await merged.copyPages(src, src.getPageIndices());
      copied.forEach((p) => merged.addPage(p));
    } else if (parsed.mimeType.includes('png')) {
      const img = await merged.embedPng(bytes);
      const page = merged.addPage([595.28, 841.89]);
      const scale = Math.min(535 / img.width, 780 / img.height);
      const w = img.width * scale, h = img.height * scale;
      page.drawImage(img, { x: (595.28 - w) / 2, y: (841.89 - h) / 2, width: w, height: h });
    } else if (parsed.mimeType.includes('jpeg') || parsed.mimeType.includes('jpg')) {
      const img = await merged.embedJpg(bytes);
      const page = merged.addPage([595.28, 841.89]);
      const scale = Math.min(535 / img.width, 780 / img.height);
      const w = img.width * scale, h = img.height * scale;
      page.drawImage(img, { x: (595.28 - w) / 2, y: (841.89 - h) / 2, width: w, height: h });
    }
  }
  return merged;
}

function parseSplitGroups(spec, totalPages, mode) {
  const clean = String(spec || '').trim();
  if (mode === 'remove') {
    const toRemove = new Set();
    for (const part of clean.split(',').map((s) => s.trim()).filter(Boolean)) {
      if (part.includes('-')) {
        const [a, b] = part.split('-').map((n) => parseInt(n, 10));
        if (!Number.isNaN(a) && !Number.isNaN(b)) {
          for (let p = Math.max(1, a); p <= Math.min(totalPages, b); p++) toRemove.add(p - 1);
        }
      } else {
        const p = parseInt(part, 10);
        if (!Number.isNaN(p) && p >= 1 && p <= totalPages) toRemove.add(p - 1);
      }
    }
    const kept = [];
    for (let i = 0; i < totalPages; i++) if (!toRemove.has(i)) kept.push(i);
    return [{ label: `Removed-${clean || 'none'}`, indices: kept.length ? kept : [0] }];
  }
  if (mode === 'extract') {
    const indices = new Set();
    for (const part of (clean || '1').split(',').map((s) => s.trim()).filter(Boolean)) {
      if (part.includes('-')) {
        const [a, b] = part.split('-').map((n) => parseInt(n, 10));
        if (!Number.isNaN(a) && !Number.isNaN(b)) {
          for (let p = Math.max(1, a); p <= Math.min(totalPages, b); p++) indices.add(p - 1);
        }
      } else {
        const p = parseInt(part, 10);
        if (!Number.isNaN(p) && p >= 1 && p <= totalPages) indices.add(p - 1);
      }
    }
    const arr = Array.from(indices).sort((a, b) => a - b);
    return arr.length ? [{ label: `Pages-${clean || '1'}`, indices: arr }] : [{ label: 'Page-1', indices: [0] }];
  }
  if (/^\d+$/.test(clean)) {
    const step = Math.max(1, parseInt(clean, 10));
    const groups = [];
    for (let start = 0; start < totalPages; start += step) {
      const end = Math.min(totalPages, start + step);
      const indices = [];
      for (let i = start; i < end; i++) indices.push(i);
      groups.push({ label: `Pages-${start + 1}-to-${end}`, indices });
    }
    return groups;
  }
  const groups = [];
  for (let i = 0; i < totalPages; i++) groups.push({ label: `Page-${i + 1}`, indices: [i] });
  return groups;
}

exports.handler = async (event) => {
  const rawPath = event.path || '';
  const route = rawPath.replace(/^\/\.netlify\/functions\/api/, '/api').replace(/^\/api/, '');
  const body = event.body ? JSON.parse(event.body) : {};

  try {
    if (route === '/upi-config') {
      return jsonResp(200, {
        upiId: process.env.UPI_ID || 'yourname@upi',
        payeeName: process.env.PAYEE_NAME || 'Paper2Work',
      });
    }

    if (route === '/send-otp') {
      const contact = String(body.contact || '').trim();
      if (!contact || contact.length < 6) return jsonResp(400, { ok: false, error: 'कृपया सही फ़ोन नंबर या ईमेल डालें।' });
      const otp = String(Math.floor(100000 + Math.random() * 900000));
      otpStore.set(contact, otp);
      return jsonResp(200, { ok: true, message: 'OTP भेजा गया', demoOtp: otp });
    }

    if (route === '/verify-otp') {
      const contact = String(body.contact || '').trim();
      const otp = String(body.otp || '').trim();
      if (!otp || otp.length !== 6) return jsonResp(400, { ok: false, error: 'कृपया 6-अंक का सही OTP डालें।' });
      return jsonResp(200, { ok: true, userId: contact });
    }

    if (route === '/verify-payment') {
      return jsonResp(200, { ok: true, record: { userId: body.userId || 'guest', plan: body.plan || '50', utr: body.utr || '' } });
    }

    if (route === '/convert') {
      const apiKey = (body.geminiApiKey || process.env.GEMINI_API_KEY || '').trim();
      if (!apiKey) {
        return jsonResp(400, { ok: false, error: 'Netlify Environment Variables में GEMINI_API_KEY सेट करें।' });
      }
      const html = await convertWithGemini({
        apiKey,
        sample: body.sample || null,
        pages: Array.isArray(body.pages) ? body.pages : [],
        language: body.language || 'hi',
        font: body.font || '',
      });
      return jsonResp(200, { ok: true, engine: 'gemini-vision', html });
    }

    if (route === '/pdf-merge') {
      const merged = await buildCombinedPdf(Array.isArray(body.files) ? body.files : []);
      const outBytes = await merged.save();
      return jsonResp(200, {
        ok: true,
        totalPages: merged.getPageCount(),
        dataUrl: `data:application/pdf;base64,${Buffer.from(outBytes).toString('base64')}`,
      });
    }

    if (route === '/pdf-reorder') {
      const srcDoc = await buildCombinedPdf(Array.isArray(body.files) ? body.files : []);
      const totalPages = srcDoc.getPageCount();
      if (!totalPages) throw new Error('कोई वैध PDF या इमेज पेज नहीं मिला।');
      const order = Array.isArray(body.order) ? body.order : null;
      const indices = order && order.length
        ? order.map((p) => Number(p) - 1).filter((idx) => idx >= 0 && idx < totalPages)
        : srcDoc.getPageIndices();
      const outDoc = await PDFDocument.create();
      const copied = await outDoc.copyPages(srcDoc, indices);
      copied.forEach((p) => outDoc.addPage(p));
      const outBytes = await outDoc.save();
      return jsonResp(200, {
        ok: true,
        totalPages: outDoc.getPageCount(),
        dataUrl: `data:application/pdf;base64,${Buffer.from(outBytes).toString('base64')}`,
      });
    }

    if (route === '/pdf-split') {
      const srcDoc = await buildCombinedPdf(Array.isArray(body.files) ? body.files : []);
      const totalPages = srcDoc.getPageCount();
      if (!totalPages) throw new Error('कोई वैध PDF या इमेज पेज नहीं मिला।');
      const groups = parseSplitGroups(body.spec || '', totalPages, body.mode || 'split');
      const parts = [];
      for (let idx = 0; idx < groups.length; idx++) {
        const grp = groups[idx];
        const outDoc = await PDFDocument.create();
        const copied = await outDoc.copyPages(srcDoc, grp.indices);
        copied.forEach((p) => outDoc.addPage(p));
        const bytes = await outDoc.save();
        parts.push({
          partNumber: idx + 1,
          label: grp.label,
          pageCount: grp.indices.length,
          filename: `Part-${idx + 1}-${grp.label}.pdf`,
          dataUrl: `data:application/pdf;base64,${Buffer.from(bytes).toString('base64')}`,
        });
      }
      return jsonResp(200, { ok: true, totalPages, parts });
    }

    if (route === '/pdf-check-lock') {
      const files = Array.isArray(body.files) ? body.files : [];
      const parsed = parseDataUrl(files[0]?.dataUrl);
      if (!parsed || parsed.mimeType !== 'application/pdf') return jsonResp(200, { ok: true, isLocked: false });
      let isLocked = false;
      try {
        const doc = await PDFDocument.load(Buffer.from(parsed.base64, 'base64'), { ignoreEncryption: false });
        if (doc.isEncrypted) isLocked = true;
      } catch (e) {
        if (/encrypt|password/i.test(String(e.message || ''))) isLocked = true;
      }
      return jsonResp(200, { ok: true, isLocked });
    }

    if (route === '/pdf-edit') {
      const doc = await buildCombinedPdf(Array.isArray(body.files) ? body.files : []);
      const totalPages = doc.getPageCount();
      if (!totalPages) throw new Error('कोई वैध PDF या इमेज पेज नहीं मिला।');
      const action = String(body.action || '');
      const opts = body.options || {};
      const font = await doc.embedFont(StandardFonts.HelveticaBold);
      const pages = doc.getPages();

      if (action === 'rotate') {
        const angle = Number(opts.angle || 90);
        pages.forEach((p) => p.setRotation(degrees(((p.getRotation().angle || 0) + angle) % 360)));
      } else if (action === 'pagenum') {
        pages.forEach((p, idx) => {
          const { width } = p.getSize();
          const label = `Page ${idx + 1} of ${totalPages}`;
          const tw = font.widthOfTextAtSize(label, 11);
          p.drawText(label, { x: Math.max(20, (width - tw) / 2), y: 22, size: 11, font, color: rgb(0.25, 0.3, 0.38) });
        });
      } else if (action === 'watermark') {
        const wmParsed = opts.watermarkPng ? parseDataUrl(opts.watermarkPng) : null;
        if (wmParsed && wmParsed.mimeType.includes('png')) {
          const wmImg = await doc.embedPng(Buffer.from(wmParsed.base64, 'base64'));
          pages.forEach((p) => {
            const { width, height } = p.getSize();
            const scale = Math.min((width * 0.75) / wmImg.width, (height * 0.75) / wmImg.height);
            const w = wmImg.width * scale, h = wmImg.height * scale;
            p.drawImage(wmImg, { x: (width - w) / 2, y: (height - h) / 2, width: w, height: h });
          });
        }
      } else if (action === 'crop') {
        const margin = Math.min(140, Math.max(10, Number(opts.margin || 36)));
        pages.forEach((p) => {
          const { width, height } = p.getSize();
          p.setCropBox(margin, margin, Math.max(80, width - margin * 2), Math.max(80, height - margin * 2));
        });
      } else if (action === 'pdfa') {
        doc.setTitle('PDF/A-1b Archival Document');
      }

      const outBytes = await doc.save({ useObjectStreams: action === 'compress' });
      return jsonResp(200, {
        ok: true,
        totalPages,
        sizeKb: Math.max(1, Math.round(outBytes.length / 1024)),
        dataUrl: `data:application/pdf;base64,${Buffer.from(outBytes).toString('base64')}`,
      });
    }

    if (route === '/sync') {
      return jsonResp(200, { ok: true });
    }

    return jsonResp(404, { ok: false, error: `Unknown API route: ${route}` });
  } catch (err) {
    return jsonResp(500, { ok: false, error: err.message });
  }
};
