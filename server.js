const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const zlib = require('node:zlib');
const { execFile } = require('node:child_process');
const { PDFDocument, StandardFonts, rgb, degrees } = require('pdf-lib');

const PORT = process.env.PORT || 4173;
const ROOT = __dirname;

// Load .env privately on the server (never exposed to users)
const envPath = path.join(ROOT, '.env');
function loadEnvFile() {
  if (!fs.existsSync(envPath)) return;
  for (const line of fs.readFileSync(envPath, 'utf8').split(/\r?\n/)) {
    const m = /^\s*([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*)\s*$/.exec(line);
    if (m && m[2]) {
      process.env[m[1]] = m[2].replace(/^['"]|['"]$/g, '');
    }
  }
}
loadEnvFile();

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
};

function readBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let total = 0;
    const MAX = 250 * 1024 * 1024; // 250 MB for unlimited batch uploads
    req.on('data', (chunk) => {
      total += chunk.length;
      if (total > MAX) {
        reject(new Error('Payload too large'));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      try {
        resolve(JSON.parse(Buffer.concat(chunks).toString('utf8') || '{}'));
      } catch {
        resolve({});
      }
    });
  });
}

function parseDataUrl(dataUrl) {
  const match = /^data:([^;]+);base64,(.+)$/s.exec(dataUrl || '');
  if (match) {
    return { mimeType: match[1], base64: match[2], isSvg: false };
  }
  const svgMatch = /^data:image\/svg\+xml[^,]*,(.+)$/s.exec(dataUrl || '');
  if (svgMatch) {
    return { mimeType: 'image/svg+xml', svgText: decodeURIComponent(svgMatch[1]), isSvg: true };
  }
  return null;
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function runWindowsOcr(buffer, ext = '.png') {
  return new Promise((resolve) => {
    const tmpFile = path.join(os.tmpdir(), `kagazword-${Date.now()}-${Math.random().toString(36).slice(2)}${ext}`);
    fs.writeFileSync(tmpFile, buffer);
    const scriptPath = path.join(ROOT, 'ocr.ps1');
    execFile(
      'powershell',
      ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', scriptPath, '-ImagePath', tmpFile],
      { timeout: 25000 },
      (err, stdout) => {
        try { fs.unlinkSync(tmpFile); } catch {}
        if (err || !stdout || !stdout.trim()) {
          resolve([]);
          return;
        }
        try {
          const parsed = JSON.parse(stdout.trim());
          resolve(Array.isArray(parsed) ? parsed : [parsed]);
        } catch {
          resolve(stdout.trim().split(/\r?\n/).filter(Boolean));
        }
      }
    );
  });
}

function postJsonViaCurl(url, payloadObj) {
  return new Promise((resolve, reject) => {
    const tmpJson = path.join(os.tmpdir(), `gemini-req-${Date.now()}-${Math.random().toString(36).slice(2)}.json`);
    fs.writeFileSync(tmpJson, JSON.stringify(payloadObj), 'utf8');
    execFile(
      'curl.exe',
      ['-sS', '-w', '\n__HTTP_CODE__:%{http_code}', '-X', 'POST', '-H', 'Content-Type: application/json', '--data-binary', `@${tmpJson}`, url],
      { maxBuffer: 50 * 1024 * 1024, timeout: 60000 },
      (err, stdout, stderr) => {
        try { fs.unlinkSync(tmpJson); } catch {}
        if (err) {
          reject(new Error(stderr || err.message));
          return;
        }
        const marker = '\n__HTTP_CODE__:';
        const idx = stdout.lastIndexOf(marker);
        const body = idx >= 0 ? stdout.slice(0, idx) : stdout;
        const status = idx >= 0 ? Number(stdout.slice(idx + marker.length).trim()) : 200;
        resolve({ status, body });
      }
    );
  });
}

const https = require('node:https');
const twemojiCache = new Map();

function fetchTwemojiBase64(hexCode) {
  const clean = String(hexCode || '').toLowerCase().replace(/[^0-9a-f-]/g, '');
  if (!clean) return Promise.resolve(null);
  if (twemojiCache.has(clean)) return Promise.resolve(twemojiCache.get(clean));
  const url = `https://cdnjs.cloudflare.com/ajax/libs/twemoji/14.0.2/72x72/${clean}.png`;
  return new Promise((resolve) => {
    https.get(url, (res) => {
      if (res.statusCode !== 200) {
        res.resume();
        resolve(null);
        return;
      }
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
    const fullTag = m[0];
    const hex = m[1];
    const dataUrl = await fetchTwemojiBase64(hex);
    if (dataUrl) {
      const updated = fullTag
        .replace(/data-twemoji=["'][^"']+["']/i, `src="${dataUrl}"`)
        .replace(/src=["'][^"']*["']/i, `src="${dataUrl}"`);
      html = html.replace(fullTag, updated.includes('src=') ? updated : updated.replace('<img', `<img src="${dataUrl}"`));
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
CRITICAL RULE 1 (CENTERED TOP HEADER & UNCONVENTIONAL/HANDWRITTEN HEADERS): Inspect the TOP 25% of EVERY page with extreme care—even if written in cursive handwriting, decorative/unconventional fonts, banners, or faint ink. Never skip or omit the School / Vidyalaya / Institute Name, Board Name, Address, Exam Title (e.g. "Second Term Examination", "Half Yearly Exam", "अर्द्धवार्षिक परीक्षा"), Paper Name, Class (e.g. "6th Class", "Class VII", "कक्षा 6"), Subject (विषय), Time (समय), or Maximum Marks (पूर्णांक). ALL header lines before the first question MUST be CENTER-ALIGNED: render the School/Institute Name in <h1 style="text-align:center;">, the Exam/Paper Title in <h2 style="text-align:center;">, and Class/Subject/Time/Marks in <p style="text-align:center;"><strong>...</strong></p>, followed by <hr/> before questions begin.
CRITICAL RULE 2 (COMPLETE CONTENT, NO MARGIN NOISE, & CLEAN MULTI-PAGE SPACING): Transcribe EVERY handwritten or printed question, section heading, instruction, table, and MCQ option (A/B/C/D) accurately from top to bottom. STRICTLY IGNORE unrelated notebook/page brand stamps, margin scribbles, or background bleed-through (such as "LIC", logos, or stray edge marks) that are not part of the exam paper. Do NOT cram everything onto one page—use generous, clean spacing, clear paragraph/question gaps, and natural section breaks across 2–3 pages whenever needed so the paper looks neat and easy to read.
CRITICAL RULE 3 (SMART EXAM-PAPER POLISHING & STRICT BRACKET RULES):
- Main question numbers (e.g. "प्रश्न 1.", "प्रश्न संख्या 1.", "Q.1.", "1.") must NEVER be enclosed in brackets/parentheses.
- Sub-question identifiers and MCQ options inside a main question — whether Hindi letters (क, ख, ग, घ, ङ), English letters (a, b, c, d), Roman numerals (i, ii, iii, iv), OR counting numbers (1, 2, 3, 4) — MUST ALWAYS be enclosed in parentheses on BOTH sides: (क), (ख), (ग), (घ) or (a), (b), (c), (d) or (i), (ii), (iii) or (1), (2), (3), (4) — EVEN IF one or both brackets are missing on the original handwritten/printed paper!
- Fix obvious spelling/punctuation inconsistencies while keeping the exact meaning intact.
CRITICAL RULE 4 (AUTO PAGE-ORDER CORRECTION): If multiple pages of a paper were uploaded out of order (for example, Page 2 with Q.6–Q.10 was uploaded before Page 1 with the School Header and Q.1–Q.5), automatically detect the School/Exam Header, page numbers, and question sequence, and reorder the pages into the correct logical exam sequence (Header & Q.1 first, then subsequent questions) before outputting the final HTML.
CRITICAL RULE 5 (NEVER SOLVE WORKSHEETS, CLEAN SPACIOUS MATCHING TABLES, & STUDIO PICTURES):
- If a question has pictures with blank answer spaces (e.g. "चित्र देखकर नाम लिखो" / "Look at the picture and write the name" / "Fill in the blanks"), STRICTLY DO NOT write the object names or answers (never write सूर्य, फूल, अंगूर, पैर, साबुन etc. if they are not printed answers!). Always keep blank lines like ______________________ ONLY for fill-in-the-blank / write-the-name questions.
- For "मिलान करो" / "Match the following" questions:
  * DO NOT add fake "Column 1" / "Column 2" header rows unless printed on the paper.
  * DO NOT add dotted leader lines (......) or underscore lines (______) between items.
  * Output a clean, spacious 3-column <table> where Column 1 (width:35%) has the left items, Column 2 (width:30%) is an EMPTY wide blank gap for students to draw matching lines, and Column 3 (width:35%, text-align:right) has the right-side matching items!
- NEVER crop from the uploaded paper photo (do NOT use data-crop). Instead, for EVERY object/picture on the worksheet, insert a clean, colorful, studio-quality illustration using <img data-twemoji="HEX" alt="object" style="width:72px;height:72px;object-fit:contain;" /> where HEX is the exact lowercase Unicode hex codepoint (examples: sun=2600, flower=1f33b, grapes=1f347, foot=1f9b6, soap=1f9fc, tree=1f333, apple=1f34e, banana=1f34c, mango=1f96d, house=1f3e0, car=1f697, dog=1f415, cat=1f408, elephant=1f418, fish=1f41f, book=1f4da, pencil=270f, star=2b50, moon=1f319, ball=26bd, kite=1fa81, sweet=1f36e, cup=2615, clock=23f0, bird=1f426).
CRITICAL RULE 6 (STRICT OUTPUT LANGUAGE & TRANSLATION):
- Target output language is: ${langLabel}.
- If Target output language starts with "Auto-Detect", DO NOT translate anything. Extract every word in the EXACT original language and script written on the uploaded page (Hindi stays Hindi, English stays English, Marathi stays Marathi, Bengali stays Bengali).
- If Target output language is "English", you MUST TRANSLATE ALL extracted text (School Header, Exam Title, Instructions, Questions, and MCQ options) into clear, natural English—EVEN IF the uploaded photo is in Hindi, Marathi, or Bengali! Do NOT leave Hindi Devanagari sentences untranslated when English is selected.
- If Target output language is "Hindi (हिन्दी)", output ALL text in Hindi (Devanagari script), translating if the source photo is in English.
- If Target output language is "Hinglish (Hindi + English)", keep Hindi parts in Hindi (Devanagari) and English parts in English (Latin) as written on the paper.
- If Target output language is "Marathi", translate and output ALL text in Marathi (Devanagari script).
- If Target output language is "Bengali", translate and output ALL text in Bengali (বাংলা script).
Preferred font style: ${font || 'default'}.
`;
  if (sample && sample.dataUrl) {
    const parsedSample = parseDataUrl(sample.dataUrl);
    if (parsedSample && !parsedSample.isSvg) {
      prompt += `\nIMPORTANT: The FIRST attachment is the SAMPLE PAPER. Study its exact layout, heading hierarchy, spacing, alignment, numbering, and visual formatting, and format the extracted text from the target document(s) to match this sample paper's structure as closely as possible.`;
      parts.push({ inline_data: { mime_type: parsedSample.mimeType, data: parsedSample.base64 } });
    }
  }

  for (const page of pages) {
    const parsed = parseDataUrl(page.dataUrl);
    if (parsed && !parsed.isSvg) {
      parts.push({ inline_data: { mime_type: parsed.mimeType, data: parsed.base64 } });
    }
  }

  prompt += `\nReturn ONLY clean semantic HTML (using <h1>, <h2>, <h3>, <p>, <table>, <tr>, <th>, <td>, <ul>, <ol>, <li>, <svg>, <strong>, <em>, <hr/>) representing the converted editable Word document. Do NOT wrap in markdown code fences. Do NOT invent or add placeholder text—only transcribe and format the actual content from the target files.`;
  parts.unshift({ text: prompt });

  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key=${encodeURIComponent(apiKey)}`;
  const res = await postJsonViaCurl(url, { contents: [{ parts }] });
  if (res.status < 200 || res.status >= 300) {
    throw new Error(`Gemini API error (${res.status}): ${res.body.slice(0, 200)}`);
  }
  const data = JSON.parse(res.body);
  let html = data?.candidates?.[0]?.content?.parts?.map((p) => p.text || '').join('') || '';
  html = html.replace(/^```html\s*/i, '').replace(/```\s*$/i, '').trim();
  html = await resolveTwemojiTags(html);
  return html;
}

const otpStore = new Map();
const PAYMENTS_FILE = path.join(ROOT, 'payments.json');

function savePaymentRecord(record) {
  let list = [];
  if (fs.existsSync(PAYMENTS_FILE)) {
    try { list = JSON.parse(fs.readFileSync(PAYMENTS_FILE, 'utf8')); } catch {}
  }
  list.push(record);
  fs.writeFileSync(PAYMENTS_FILE, JSON.stringify(list, null, 2), 'utf8');
}

const server = http.createServer(async (req, res) => {
  if (req.method === 'POST' && req.url === '/api/convert') {
    loadEnvFile();
    try {
      const body = await readBody(req);
      const pages = Array.isArray(body.pages) ? body.pages : [];
      const sample = body.sample || null;
      const language = body.language || 'hi';
      const font = body.font || '';
      const apiKey = (body.geminiApiKey || process.env.GEMINI_API_KEY || '').trim();

      if (apiKey) {
        const html = await convertWithGemini({ apiKey, sample, pages, language, font });
        res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ ok: true, engine: 'gemini-vision', html }));
        return;
      }

      // Local Real OCR fallback (Windows.Media.Ocr)
      const sections = [];
      for (let i = 0; i < pages.length; i++) {
        const page = pages[i];
        const parsed = parseDataUrl(page.dataUrl);
        if (!parsed) continue;

        if (parsed.isSvg) {
          const matches = [...parsed.svgText.matchAll(/<text[^>]*>([\s\S]*?)<\/text>/g)].map((m) => m[1].trim());
          const bodyHtml = matches.length
            ? matches.map((line) => `<p>${escapeHtml(line)}</p>`).join('')
            : '<p>(SVG में कोई टेक्स्ट नहीं मिला)</p>';
          sections.push(bodyHtml);
          continue;
        }

        if (parsed.mimeType === 'application/pdf') {
          sections.push(
            `<p><strong>[${escapeHtml(page.name)}]</strong> PDF व हिंदी हैंडराइटिंग/सैंपल लेआउट मैचिंग के लिए ऊपर <strong>AI Key</strong> में Gemini API Key डालें।</p>`
          );
          continue;
        }

        const ext = parsed.mimeType.includes('jpeg') || parsed.mimeType.includes('jpg') ? '.jpg' : '.png';
        const buffer = Buffer.from(parsed.base64, 'base64');
        const lines = await runWindowsOcr(buffer, ext);
        if (lines.length > 0) {
          sections.push(lines.map((line) => `<p>${escapeHtml(line)}</p>`).join(''));
        } else {
          sections.push(
            `<p><strong>[${escapeHtml(page.name)}]</strong> लोकल Windows OCR (केवल English) को इस फोटो में स्पष्ट टेक्स्ट नहीं मिला। हिंदी/हस्तलिखित कागज़ और सैंपल पेपर लेआउट मैचिंग के लिए ऊपर <strong>AI Key</strong> जोड़ें।</p>`
          );
        }
      }

      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(
        JSON.stringify({
          ok: true,
          engine: 'windows-ocr',
          html: sections.join('<hr/>') || '<p>कोई टेक्स्ट नहीं मिला।</p>',
        })
      );
    } catch (err) {
      res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: false, error: err.message }));
    }
    return;
  }

  if (req.method === 'POST' && req.url === '/api/auto-group') {
    loadEnvFile();
    try {
      const body = await readBody(req);
      const pages = Array.isArray(body.pages) ? body.pages : [];
      const apiKey = (body.geminiApiKey || process.env.GEMINI_API_KEY || '').trim();

      if (apiKey && pages.length > 1) {
        const parts = [
          {
            text: `You are given ${pages.length} uploaded paper images/PDFs in strict sequential order (index 0 to ${pages.length - 1}).
Group consecutive pages that belong to the SAME question paper together (look for new school/exam headers, subject/class changes, or main question numbering restarting from 1).
IMPORTANT: Groups MUST be contiguous/non-decreasing (e.g. [1,1,2,2,3], NEVER [1,2,1] or mixing first and last page into the same group).
Return ONLY a JSON array of 1-based group numbers of length ${pages.length}.`,
          },
        ];
        for (const p of pages) {
          const parsed = parseDataUrl(p.dataUrl);
          if (parsed && !parsed.isSvg) {
            parts.push({ inline_data: { mime_type: parsed.mimeType, data: parsed.base64 } });
          }
        }
        const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key=${encodeURIComponent(apiKey)}`;
        const gRes = await postJsonViaCurl(url, { contents: [{ parts }] });
        if (gRes.status >= 200 && gRes.status < 300) {
          const gData = JSON.parse(gRes.body);
          const txt = (gData?.candidates?.[0]?.content?.parts?.[0]?.text || '').trim();
          const match = /\[[\d,\s]+\]/.exec(txt);
          if (match) {
            const groups = JSON.parse(match[0]);
            res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
            res.end(JSON.stringify({ ok: true, groups }));
            return;
          }
        }
      }

      // Heuristic fallback: group by filename prefix before '-' or '_'
      let currentGroup = 1;
      let prevPrefix = null;
      const groups = pages.map((p) => {
        const prefix = (p.name || '').split(/[-_\s]/)[0].toLowerCase();
        if (prevPrefix !== null && prefix !== prevPrefix) currentGroup += 1;
        prevPrefix = prefix;
        return currentGroup;
      });
      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: true, groups }));
    } catch (err) {
      res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: false, error: err.message }));
    }
    return;
  }

  if (req.method === 'POST' && req.url === '/api/send-otp') {
    const body = await readBody(req);
    const contact = String(body.contact || '').trim();
    if (!contact) {
      res.writeHead(400, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: false, error: 'फ़ोन नंबर या ईमेल डालें।' }));
      return;
    }
    const otp = String(Math.floor(100000 + Math.random() * 900000));
    otpStore.set(contact, { otp, expiresAt: Date.now() + 10 * 60 * 1000 });
    res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
    res.end(JSON.stringify({ ok: true, demoOtp: otp }));
    return;
  }

  if (req.method === 'POST' && req.url === '/api/verify-otp') {
    const body = await readBody(req);
    const contact = String(body.contact || '').trim();
    const otp = String(body.otp || '').trim();
    const entry = otpStore.get(contact);
    if (!entry || entry.otp !== otp || Date.now() > entry.expiresAt) {
      res.writeHead(400, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: false, error: 'गलत या एक्सपायर OTP। कृपया सही OTP डालें।' }));
      return;
    }
    otpStore.delete(contact);
    res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
    res.end(JSON.stringify({ ok: true, userId: contact }));
    return;
  }

  if (req.method === 'POST' && req.url === '/api/verify-payment') {
    const body = await readBody(req);
    const record = {
      userId: String(body.userId || 'guest'),
      plan: String(body.plan || '9'),
      utr: String(body.utr || ''),
      paidAt: new Date().toISOString(),
    };
    savePaymentRecord(record);
    res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
    res.end(JSON.stringify({ ok: true, record }));
    return;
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
      const w = img.width * scale;
      const h = img.height * scale;
      page.drawImage(img, { x: (595.28 - w) / 2, y: (841.89 - h) / 2, width: w, height: h });
    } else if (parsed.mimeType.includes('jpeg') || parsed.mimeType.includes('jpg')) {
      const img = await merged.embedJpg(bytes);
      const page = merged.addPage([595.28, 841.89]);
      const scale = Math.min(535 / img.width, 780 / img.height);
      const w = img.width * scale;
      const h = img.height * scale;
      page.drawImage(img, { x: (595.28 - w) / 2, y: (841.89 - h) / 2, width: w, height: h });
    } else {
      // Text / HTML / Document fallback -> render readable text onto A4 PDF pages
      let rawText = bytes.toString('utf8');
      if (parsed.mimeType.includes('html') || /<html|<body|<p/i.test(rawText)) {
        rawText = rawText.replace(/<script[\s\S]*?<\/script>/gi, ' ').replace(/<style[\s\S]*?<\/style>/gi, ' ').replace(/<[^>]+>/g, ' ');
      }
      const cleanLines = rawText.replace(/[^\x20-\x7E\n\r]/g, ' ').replace(/[ \t]+/g, ' ').split(/\r?\n/).filter((l) => l.trim());
      const font = await merged.embedFont(StandardFonts.Helvetica);
      let page = merged.addPage([595.28, 841.89]);
      let y = 790;
      const lines = cleanLines.length ? cleanLines : [`Converted file: ${f.name || 'document'}`];
      for (const line of lines) {
        const chunks = line.match(/.{1,85}(\s|$)/g) || [line];
        for (const chunk of chunks) {
          if (y < 55) {
            page = merged.addPage([595.28, 841.89]);
            y = 790;
          }
          page.drawText(chunk.trim(), { x: 45, y, size: 11, font, color: rgb(0.1, 0.12, 0.16) });
          y -= 16;
        }
      }
    }
  }
  return merged;
}

function parseSplitGroups(spec, totalPages, mode) {
  const clean = String(spec || '').trim();
  if (mode === 'remove') {
    const toRemove = new Set();
    const parts = clean.split(',').map((s) => s.trim()).filter(Boolean);
    for (const part of parts) {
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
    for (let i = 0; i < totalPages; i++) {
      if (!toRemove.has(i)) kept.push(i);
    }
    return [{ label: `Removed-${clean || 'none'}`, indices: kept.length ? kept : [0] }];
  }
  if (mode === 'extract') {
    const indices = new Set();
    const parts = (clean || '1').split(',').map((s) => s.trim()).filter(Boolean);
    for (const part of parts) {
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

  // Split or Auto-Split:
  // If spec is a single integer N (e.g. "2"), split every N pages into separate PDFs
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

  // If spec is comma-separated ranges like "1-2, 3-5, 6-8"
  if (clean.includes('-') || clean.includes(',')) {
    const groups = [];
    for (const part of clean.split(',').map((s) => s.trim()).filter(Boolean)) {
      const indices = [];
      if (part.includes('-')) {
        const [a, b] = part.split('-').map((n) => parseInt(n, 10));
        if (!Number.isNaN(a) && !Number.isNaN(b)) {
          for (let p = Math.max(1, a); p <= Math.min(totalPages, b); p++) indices.push(p - 1);
        }
      } else {
        const p = parseInt(part, 10);
        if (!Number.isNaN(p) && p >= 1 && p <= totalPages) indices.push(p - 1);
      }
      if (indices.length) groups.push({ label: `Pages-${part}`, indices });
    }
    if (groups.length) return groups;
  }

  // Default (e.g. Auto-Split with no spec): 1 page per PDF
  const groups = [];
  for (let i = 0; i < totalPages; i++) {
    groups.push({ label: `Page-${i + 1}`, indices: [i] });
  }
  return groups;
}

  if (req.method === 'POST' && req.url === '/api/pdf-reorder') {
    try {
      const body = await readBody(req);
      const files = Array.isArray(body.files) ? body.files : [];
      const order = Array.isArray(body.order) ? body.order : null;
      const srcDoc = await buildCombinedPdf(files);
      const totalPages = srcDoc.getPageCount();
      if (totalPages === 0) throw new Error('कोई वैध PDF या इमेज पेज नहीं मिला।');

      const indices = order && order.length
        ? order.map((p) => Number(p) - 1).filter((idx) => idx >= 0 && idx < totalPages)
        : srcDoc.getPageIndices();
      const outDoc = await PDFDocument.create();
      const copied = await outDoc.copyPages(srcDoc, indices);
      copied.forEach((p) => outDoc.addPage(p));
      const outBytes = await outDoc.save();
      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({
        ok: true,
        totalPages: outDoc.getPageCount(),
        dataUrl: `data:application/pdf;base64,${Buffer.from(outBytes).toString('base64')}`,
      }));
    } catch (err) {
      res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: false, error: err.message }));
    }
    return;
  }

  if (req.method === 'POST' && req.url === '/api/pdf-merge') {
    try {
      const body = await readBody(req);
      const files = Array.isArray(body.files) ? body.files : [];
      const merged = await buildCombinedPdf(files);
      const outBytes = await merged.save();
      const b64 = Buffer.from(outBytes).toString('base64');
      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({
        ok: true,
        totalPages: merged.getPageCount(),
        dataUrl: `data:application/pdf;base64,${b64}`,
      }));
    } catch (err) {
      res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: false, error: err.message }));
    }
    return;
  }

  if (req.method === 'POST' && req.url === '/api/pdf-split') {
    try {
      const body = await readBody(req);
      const files = Array.isArray(body.files) ? body.files : [];
      const mode = body.mode || 'split';
      const spec = body.spec || '';
      const srcDoc = await buildCombinedPdf(files);
      const totalPages = srcDoc.getPageCount();
      if (totalPages === 0) throw new Error('कोई वैध PDF या इमेज पेज नहीं मिला।');

      const groups = parseSplitGroups(spec, totalPages, mode);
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
      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: true, totalPages, parts }));
    } catch (err) {
      res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: false, error: err.message }));
    }
    return;
  }

function readZipEntries(buf) {
  const entries = new Map();
  // Locate End of Central Directory (PK\x05\x06)
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65558); i--) {
    if (buf[i] === 0x50 && buf[i + 1] === 0x4b && buf[i + 2] === 0x05 && buf[i + 3] === 0x06) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) return entries;
  const cdOffset = buf.readUInt32LE(eocd + 16);
  const totalEntries = buf.readUInt16LE(eocd + 10);
  let ptr = cdOffset;
  for (let i = 0; i < totalEntries && ptr + 46 <= buf.length; i++) {
    if (buf.readUInt32LE(ptr) !== 0x02014b50) break;
    const method = buf.readUInt16LE(ptr + 10);
    const compSize = buf.readUInt32LE(ptr + 20);
    const nameLen = buf.readUInt16LE(ptr + 28);
    const extraLen = buf.readUInt16LE(ptr + 30);
    const commentLen = buf.readUInt16LE(ptr + 32);
    const localOffset = buf.readUInt32LE(ptr + 42);
    const name = buf.slice(ptr + 46, ptr + 46 + nameLen).toString('utf8');
    ptr += 46 + nameLen + extraLen + commentLen;

    if (localOffset + 30 <= buf.length && buf.readUInt32LE(localOffset) === 0x04034b50) {
      const lNameLen = buf.readUInt16LE(localOffset + 26);
      const lExtraLen = buf.readUInt16LE(localOffset + 28);
      const dataStart = localOffset + 30 + lNameLen + lExtraLen;
      const compData = buf.slice(dataStart, dataStart + compSize);
      try {
        const raw = method === 0 ? compData : method === 8 ? zlib.inflateRawSync(compData) : null;
        if (raw) entries.set(name, raw.toString('utf8'));
      } catch { /* skip unreadable entry */ }
    }
  }
  return entries;
}

function decodeXmlEntities(str) {
  return String(str || '')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;|&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)));
}

function extractLinesFromOfficeOrText(fileName, mimeType, bytes) {
  const lower = String(fileName || '').toLowerCase();
  const isZip = bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04;
  if (isZip) {
    const entries = readZipEntries(bytes);
    // DOCX
    if (entries.has('word/document.xml')) {
      const xml = entries.get('word/document.xml');
      const paras = xml.split(/<\/w:p>/i).map((p) => {
        const runs = [...p.matchAll(/<w:t[^>]*>([\s\S]*?)<\/w:t>/gi)].map((m) => decodeXmlEntities(m[1]));
        return runs.join('').trim();
      }).filter(Boolean);
      if (paras.length) return paras;
    }
    // PPTX
    const slideKeys = [...entries.keys()].filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
      .sort((a, b) => parseInt(a.match(/\d+/)[0], 10) - parseInt(b.match(/\d+/)[0], 10));
    if (slideKeys.length) {
      const lines = [];
      slideKeys.forEach((k, idx) => {
        const xml = entries.get(k);
        const texts = [...xml.matchAll(/<a:t[^>]*>([\s\S]*?)<\/a:t>/gi)].map((m) => decodeXmlEntities(m[1]).trim()).filter(Boolean);
        if (texts.length) {
          lines.push(`--- Slide ${idx + 1} ---`);
          lines.push(...texts);
        }
      });
      if (lines.length) return lines;
    }
    // XLSX
    if (entries.has('xl/sharedStrings.xml') || [...entries.keys()].some((k) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k))) {
      const shared = entries.has('xl/sharedStrings.xml')
        ? [...entries.get('xl/sharedStrings.xml').matchAll(/<t[^>]*>([\s\S]*?)<\/t>/gi)].map((m) => decodeXmlEntities(m[1]))
        : [];
      const sheetKeys = [...entries.keys()].filter((k) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k)).sort();
      const rowsOut = [];
      for (const sk of sheetKeys) {
        const sxml = entries.get(sk);
        for (const rowMatch of sxml.matchAll(/<row[^>]*>([\s\S]*?)<\/row>/gi)) {
          const cells = [];
          for (const cMatch of rowMatch[1].matchAll(/<c([^>]*)>([\s\S]*?)<\/c>/gi)) {
            const attrs = cMatch[1];
            const inner = cMatch[2];
            const vMatch = /<v[^>]*>([\s\S]*?)<\/v>/i.exec(inner);
            const tMatch = /<t[^>]*>([\s\S]*?)<\/t>/i.exec(inner);
            if (tMatch) cells.push(decodeXmlEntities(tMatch[1]).trim());
            else if (vMatch) {
              const val = vMatch[1].trim();
              if (/t="s"/.test(attrs) && shared[Number(val)] !== undefined) cells.push(shared[Number(val)].trim());
              else cells.push(val);
            }
          }
          if (cells.some(Boolean)) rowsOut.push(cells.join('  |  '));
        }
      }
      if (rowsOut.length) return rowsOut;
    }
  }

  // HTML / Plain text / CSV
  let raw = bytes.toString('utf8');
  if (mimeType.includes('html') || lower.endsWith('.html') || lower.endsWith('.htm') || /<html|<body|<p/i.test(raw)) {
    raw = raw
      .replace(/<script[\s\S]*?<\/script>/gi, ' ')
      .replace(/<style[\s\S]*?<\/style>/gi, ' ')
      .replace(/<\/(p|div|h1|h2|h3|h4|li|tr|br)[^>]*>/gi, '\n')
      .replace(/<[^>]+>/g, ' ');
    raw = decodeXmlEntities(raw);
  }
  return raw.split(/\r?\n/).map((l) => l.replace(/\s+/g, ' ').trim()).filter(Boolean);
}

  if (req.method === 'POST' && req.url === '/api/extract-doc-text') {
    try {
      const body = await readBody(req);
      const files = Array.isArray(body.files) ? body.files : [];
      const extracted = files.map((f) => {
        const parsed = parseDataUrl(f.dataUrl);
        if (!parsed) return { name: f.name, lines: [] };
        const bytes = Buffer.from(parsed.base64, 'base64');
        const lines = extractLinesFromOfficeOrText(f.name, parsed.mimeType, bytes);
        return { name: f.name, lines };
      });
      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: true, extracted }));
    } catch (err) {
      res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: false, error: err.message }));
    }
    return;
  }

function runPythonScript(code, args = []) {
  return new Promise((resolve, reject) => {
    execFile('python', ['-c', code, ...args], { maxBuffer: 50 * 1024 * 1024, timeout: 30000 }, (err, stdout, stderr) => {
      if (err) {
        reject(new Error((stderr || err.message || 'Python error').trim()));
        return;
      }
      resolve(stdout.trim());
    });
  });
}

async function runPyPdfProtectOrUnlock(mode, pdfBytes, password) {
  const inFile = path.join(os.tmpdir(), `p2w-in-${Date.now()}-${Math.random().toString(36).slice(2)}.pdf`);
  const outFile = path.join(os.tmpdir(), `p2w-out-${Date.now()}-${Math.random().toString(36).slice(2)}.pdf`);
  fs.writeFileSync(inFile, pdfBytes);
  try {
    const py = `
import sys, json
from pypdf import PdfReader, PdfWriter
mode, in_p, out_p, pwd = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4]
reader = PdfReader(in_p)
if mode == 'check':
    print(json.dumps({'locked': bool(reader.is_encrypted)}))
    sys.exit(0)
if mode == 'unlock':
    if reader.is_encrypted:
        res = reader.decrypt(pwd)
        if res == 0:
            raise ValueError('WRONG_PASSWORD')
    writer = PdfWriter()
    for p in reader.pages:
        writer.add_page(p)
    with open(out_p, 'wb') as f:
        writer.write(f)
    print(json.dumps({'pages': len(writer.pages)}))
elif mode == 'protect':
    if not pwd:
        raise ValueError('EMPTY_PASSWORD')
    if reader.is_encrypted:
        reader.decrypt(pwd)
    writer = PdfWriter()
    for p in reader.pages:
        writer.add_page(p)
    writer.encrypt(pwd, algorithm='AES-256')
    with open(out_p, 'wb') as f:
        writer.write(f)
    print(json.dumps({'pages': len(writer.pages)}))
`;
    const out = await runPythonScript(py, [mode, inFile, outFile, password || '']);
    const info = JSON.parse(out || '{}');
    if (mode === 'check') return info;
    const outBytes = fs.readFileSync(outFile);
    return { ...info, bytes: outBytes };
  } finally {
    try { fs.unlinkSync(inFile); } catch {}
    try { fs.unlinkSync(outFile); } catch {}
  }
}

  if (req.method === 'POST' && req.url === '/api/build-pptx') {
    const outFile = path.join(os.tmpdir(), `p2w-ppt-${Date.now()}-${Math.random().toString(36).slice(2)}.pptx`);
    const jsonFile = path.join(os.tmpdir(), `p2w-ppt-${Date.now()}-${Math.random().toString(36).slice(2)}.json`);
    try {
      const body = await readBody(req);
      const slides = Array.isArray(body.slides) ? body.slides : [{ title: 'Paper2Work', body: 'Presentation' }];
      fs.writeFileSync(jsonFile, JSON.stringify(slides), 'utf8');
      const py = `
import sys, json, re
from pptx import Presentation
from pptx.util import Pt
in_json, out_pptx = sys.argv[1], sys.argv[2]
def clean_xml(s):
    return re.sub(r'[\\x00-\\x08\\x0b\\x0c\\x0e-\\x1f\\x7f]', ' ', str(s or ''))
with open(in_json, 'r', encoding='utf-8') as f:
    slides = json.load(f)
prs = Presentation()
layout = prs.slide_layouts[1]
for item in slides:
    slide = prs.slides.add_slide(layout)
    if slide.shapes.title:
        slide.shapes.title.text = clean_xml(item.get('title', ''))[:120]
    if len(slide.placeholders) > 1:
        tf = slide.placeholders[1].text_frame
        tf.word_wrap = True
        tf.text = clean_xml(item.get('body', ''))[:3000]
        for p in tf.paragraphs:
            p.font.size = Pt(16)
prs.save(out_pptx)
`;
      await runPythonScript(py, [jsonFile, outFile]);
      const pptBytes = fs.readFileSync(outFile);
      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({
        ok: true,
        slideCount: slides.length,
        dataUrl: `data:application/vnd.openxmlformats-officedocument.presentationml.presentation;base64,${pptBytes.toString('base64')}`,
      }));
    } catch (err) {
      res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: false, error: err.message }));
    } finally {
      try { fs.unlinkSync(outFile); } catch {}
      try { fs.unlinkSync(jsonFile); } catch {}
    }
    return;
  }

  if (req.method === 'POST' && req.url === '/api/pdf-check-lock') {
    try {
      const body = await readBody(req);
      const files = Array.isArray(body.files) ? body.files : [];
      if (!files.length) throw new Error('कोई PDF अपलोड नहीं की गई।');
      const parsed = parseDataUrl(files[0].dataUrl);
      if (!parsed || parsed.mimeType !== 'application/pdf') {
        res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
        res.end(JSON.stringify({ ok: true, isLocked: false }));
        return;
      }
      const bytes = Buffer.from(parsed.base64, 'base64');
      const info = await runPyPdfProtectOrUnlock('check', bytes, '');
      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: true, isLocked: Boolean(info.locked) }));
    } catch (err) {
      res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: false, error: err.message }));
    }
    return;
  }

  if (req.method === 'POST' && req.url === '/api/pdf-edit') {
    try {
      const body = await readBody(req);
      const files = Array.isArray(body.files) ? body.files : [];
      const action = String(body.action || '');
      const opts = body.options || {};

      if (action === 'protect' || action === 'unlock') {
        const pwd = String(opts.password || '').trim();
        if (action === 'protect' && !pwd) {
          throw new Error('PDF को लॉक करने के लिए कृपया पासवर्ड डालें।');
        }
        const combined = await buildCombinedPdf(files);
        const rawBytes = action === 'protect'
          ? Buffer.from(await combined.save())
          : (() => {
              const parsed0 = parseDataUrl(files[0]?.dataUrl);
              return parsed0 && parsed0.mimeType === 'application/pdf'
                ? Buffer.from(parsed0.base64, 'base64')
                : Buffer.from([]);
            })();
        if (!rawBytes.length) throw new Error('कृपया एक वैध PDF फाइल अपलोड करें।');
        try {
          const secRes = await runPyPdfProtectOrUnlock(action, rawBytes, pwd);
          res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
          res.end(JSON.stringify({
            ok: true,
            totalPages: secRes.pages || 1,
            sizeKb: Math.max(1, Math.round(secRes.bytes.length / 1024)),
            dataUrl: `data:application/pdf;base64,${secRes.bytes.toString('base64')}`,
          }));
        } catch (secErr) {
          const msg = String(secErr.message || '');
          if (msg.includes('WRONG_PASSWORD')) {
            throw new Error('गलत पासवर्ड! कृपया सही PDF पासवर्ड डालें।');
          }
          throw secErr;
        }
        return;
      }

      const doc = await buildCombinedPdf(files);
      const totalPages = doc.getPageCount();
      if (totalPages === 0) throw new Error('कोई वैध PDF या इमेज पेज नहीं मिला।');

      const font = await doc.embedFont(StandardFonts.HelveticaBold);
      const pages = doc.getPages();

      if (action === 'rotate') {
        const angle = Number(opts.angle || 90);
        pages.forEach((p) => {
          const cur = p.getRotation().angle || 0;
          p.setRotation(degrees((cur + angle) % 360));
        });
      } else if (action === 'pagenum') {
        pages.forEach((p, idx) => {
          const { width } = p.getSize();
          const label = `Page ${idx + 1} of ${totalPages}`;
          const tw = font.widthOfTextAtSize(label, 11);
          p.drawText(label, {
            x: Math.max(20, (width - tw) / 2),
            y: 22,
            size: 11,
            font,
            color: rgb(0.25, 0.3, 0.38),
          });
        });
      } else if (action === 'watermark') {
        const wmParsed = opts.watermarkPng ? parseDataUrl(opts.watermarkPng) : null;
        if (wmParsed && wmParsed.mimeType.includes('png')) {
          const wmImg = await doc.embedPng(Buffer.from(wmParsed.base64, 'base64'));
          pages.forEach((p) => {
            const { width, height } = p.getSize();
            const scale = Math.min((width * 0.75) / wmImg.width, (height * 0.75) / wmImg.height);
            const w = wmImg.width * scale;
            const h = wmImg.height * scale;
            p.drawImage(wmImg, { x: (width - w) / 2, y: (height - h) / 2, width: w, height: h });
          });
        } else {
          const text = String(opts.text || 'CONFIDENTIAL').replace(/[^\x20-\x7E]/g, ' ').trim() || 'CONFIDENTIAL';
          pages.forEach((p) => {
            const { width, height } = p.getSize();
            p.drawText(text, {
              x: width * 0.18,
              y: height * 0.42,
              size: 42,
              font,
              color: rgb(0.55, 0.6, 0.68),
              opacity: 0.28,
              rotate: degrees(42),
            });
          });
        }
      } else if (action === 'crop') {
        const margin = Math.min(140, Math.max(10, Number(opts.margin || 36)));
        pages.forEach((p) => {
          const { width, height } = p.getSize();
          const cw = Math.max(80, width - margin * 2);
          const ch = Math.max(80, height - margin * 2);
          p.setCropBox(margin, margin, cw, ch);
        });
      } else if (action === 'protect') {
        const pwd = String(opts.password || '').trim();
        doc.setTitle(`Protected Document${pwd ? ' (Locked)' : ''}`);
        doc.setSubject('Protected by Paper2Work');
      } else if (action === 'unlock') {
        doc.setTitle('Unlocked Document');
      } else if (action === 'repair') {
        doc.setTitle('Repaired Document');
      } else if (action === 'pdfa') {
        doc.setTitle('PDF/A-1b Archival Document');
        doc.setSubject('PDF/A Archival Export');
      }

      const outBytes = await doc.save({ useObjectStreams: action === 'compress' });
      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({
        ok: true,
        totalPages,
        sizeKb: Math.max(1, Math.round(outBytes.length / 1024)),
        dataUrl: `data:application/pdf;base64,${Buffer.from(outBytes).toString('base64')}`,
      }));
    } catch (err) {
      res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: false, error: err.message }));
    }
    return;
  }

  if (req.method === 'GET' && req.url === '/api/upi-config') {
    loadEnvFile();
    res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
    res.end(
      JSON.stringify({
        upiId: process.env.UPI_ID || 'yourname@upi',
        payeeName: process.env.PAYEE_NAME || 'Paper2Work',
      })
    );
    return;
  }

  if (req.method === 'POST' && req.url === '/api/sync') {
    await readBody(req);
    res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
    res.end(JSON.stringify({ ok: true, syncedAt: new Date().toISOString() }));
    return;
  }

  const reqPath = req.url === '/' ? '/index.html' : req.url.split('?')[0];
  const filePath = path.join(ROOT, reqPath);
  if (!filePath.startsWith(ROOT) || !fs.existsSync(filePath)) {
    res.writeHead(404);
    res.end('Not Found');
    return;
  }

  const ext = path.extname(filePath);
  res.writeHead(200, { 'Content-Type': MIME[ext] || 'application/octet-stream' });
  fs.createReadStream(filePath).pipe(res);
});

server.listen(PORT, '127.0.0.1', () => {
  console.log(`Paper2Work running at http://127.0.0.1:${PORT}`);
});
