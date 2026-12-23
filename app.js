import { createDocxBlob } from './docx-builder.js';
import { createPptxBlob } from './pptx-builder.js';
import { createPdfBlobFromImages } from './pdf-builder.js';

const DB_NAME = 'kagazword-db';
const STORE_NAME = 'workspace';

const state = {
  targetImages: [],  // [{ id, name, type, dataUrl, group }]
  currentSlide: 0,
  activeGroup: 1,
  paperDocs: {},     // { [groupNum]: { title, html } }
  language: 'hi',
  fontSize: '14',
  docHtml: '',
  hasConverted: false,
  isSubscribed: false,
  userId: '',
  verifiedUtr: '',
  pendingDownload: null,
  plan: '50',
  devices: [
    { id: 'dev-1', name: 'Windows Desktop (Current)', lastSeen: 'Active now' },
  ],
};

const els = {
  targetInput: document.getElementById('targetInput'),
  targetPickBtn: document.getElementById('targetPickBtn'),
  autoGroupBtn: document.getElementById('autoGroupBtn'),
  targetCountBadge: document.getElementById('targetCountBadge'),
  sliderContainer: document.getElementById('sliderContainer'),
  sliderEmpty: document.getElementById('sliderEmpty'),
  sliderImg: document.getElementById('sliderImg'),
  sliderPdf: document.getElementById('sliderPdf'),
  sliderCounter: document.getElementById('sliderCounter'),
  sliderFileName: document.getElementById('sliderFileName'),
  slideGroupSelect: document.getElementById('slideGroupSelect'),
  splitHereBtn: document.getElementById('splitHereBtn'),
  paperTabsBar: document.getElementById('paperTabsBar'),
  prevSlideBtn: document.getElementById('prevSlideBtn'),
  nextSlideBtn: document.getElementById('nextSlideBtn'),
  deleteSlideBtn: document.getElementById('deleteSlideBtn'),
  thumbStrip: document.getElementById('thumbStrip'),

  langSelect: document.getElementById('langSelect'),
  fontSelect: document.getElementById('fontSelect'),
  convertBtn: document.getElementById('convertBtn'),
  convertHint: document.getElementById('convertHint'),

  docPreview: document.getElementById('docPreview'),
  wordCountBadge: document.getElementById('wordCountBadge'),
  downloadPdfBtn: document.getElementById('downloadPdfBtn'),
  downloadDocxBtn: document.getElementById('downloadDocxBtn'),
  syncBadge: document.getElementById('syncBadge'),
  syncText: document.getElementById('syncText'),

  planBtn: document.getElementById('planBtn'),
  activePlanBadge: document.getElementById('activePlanBadge'),
  uiLangSelect: document.getElementById('uiLangSelect'),
  planModal: document.getElementById('planModal'),
  closeModalBtn: document.getElementById('closeModalBtn'),
  devicesList: document.getElementById('devicesList'),
  addDeviceBtn: document.getElementById('addDeviceBtn'),
  deviceError: document.getElementById('deviceError'),
};

// --- IndexedDB Offline Persistence ---
function openDb() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = () => {
      if (!req.result.objectStoreNames.contains(STORE_NAME)) {
        req.result.createObjectStore(STORE_NAME);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function saveState() {
  setSyncStatus('syncing');
  try {
    const db = await openDb();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).put({ ...state }, 'current');
      tx.oncomplete = resolve;
      tx.onerror = () => reject(tx.error);
    });
    // Sync to backend if online
    if (navigator.onLine) {
      fetch('/api/sync', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          plan: state.plan,
          devices: state.devices.length,
          targetCount: state.targetImages.length,
          language: state.language,
        }),
      }).catch(() => {});
    }
    setSyncStatus('synced');
  } catch {
    setSyncStatus('synced');
  }
}

function clearCookiesAndTempStorage() {
  try {
    sessionStorage.clear();
    const savedUiLang = localStorage.getItem('paper2word_ui_lang');
    localStorage.clear();
    if (savedUiLang) localStorage.setItem('paper2word_ui_lang', savedUiLang);
    document.cookie.split(';').forEach((c) => {
      const name = c.split('=')[0].trim();
      if (name) {
        document.cookie = `${name}=;expires=Thu, 01 Jan 1970 00:00:00 GMT;path=/`;
      }
    });
  } catch {}
}

async function loadState() {
  clearCookiesAndTempStorage();
  try {
    const db = await openDb();
    const saved = await new Promise((resolve) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const req = tx.objectStore(STORE_NAME).get('current');
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    });
    if (saved) {
      // Restore subscription only if verified; require fresh login on refresh if not subscribed
      state.plan = ['30', '50', '499'].includes(saved.plan) ? saved.plan : '50';
      state.isSubscribed = Boolean(saved.verifiedUtr);
      state.verifiedUtr = saved.verifiedUtr || '';
      state.userId = state.isSubscribed ? (saved.userId || '') : '';
      if (Array.isArray(saved.devices) && saved.devices.length) {
        state.devices = saved.devices;
      }
      state.targetImages = [];
      state.hasConverted = false;
      state.docHtml = '';
      state.paperDocs = {};
      state.currentSlide = 0;
      state.activeGroup = 1;
      await saveState();
    }
  } catch {
    // ignore
  }
}

function setSyncStatus(mode) {
  const isOnline = navigator.onLine;
  const isEn = typeof currentUiLang !== 'undefined' && currentUiLang === 'en';
  if (els.syncBadge) {
    els.syncBadge.classList.remove('badge-syncing');
    els.syncBadge.classList.toggle('badge-offline', !isOnline);
  }
  if (els.syncText) {
    els.syncText.textContent = isOnline
      ? (isEn ? 'Online' : 'ऑनलाइन')
      : (isEn ? 'Offline' : 'ऑफ़लाइन');
  }
}

function fileToDataUrl(file) {
  return new Promise((resolve) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.readAsDataURL(file);
  });
}

function getGroupNumbers() {
  const nums = new Set(state.targetImages.map((img) => img.group || 1));
  if (nums.size === 0) nums.add(1);
  return Array.from(nums).sort((a, b) => a - b);
}

function isPdfFile(file) {
  return file.type === 'application/pdf' || file.name.toLowerCase().endsWith('.pdf');
}

// --- Render UI ---
function render() {
  // Target batch & slider
  const count = state.targetImages.length;
  els.targetCountBadge.textContent = `${count} ${count === 1 ? 'File' : 'Files'}`;

  // Convert button strictly disabled when no target files
  els.convertBtn.disabled = count === 0;
  els.convertHint.textContent =
    count === 0
      ? 'कन्वर्ट करने के लिए कम से कम 1 फोटो या PDF डालें।'
      : `${count} फाइलें MS Word में बदलने के लिए तैयार हैं।`;

  if (count === 0) {
    els.sliderContainer.classList.add('hidden');
    els.sliderEmpty.classList.remove('hidden');
  } else {
    if (state.currentSlide >= count) state.currentSlide = count - 1;
    if (state.currentSlide < 0) state.currentSlide = 0;

    const current = state.targetImages[state.currentSlide];
    const isPdf = current.type === 'pdf';
    els.sliderContainer.classList.remove('hidden');
    els.sliderEmpty.classList.add('hidden');
    els.sliderImg.classList.toggle('hidden', isPdf);
    els.sliderPdf.classList.toggle('hidden', !isPdf);
    if (isPdf) {
      els.sliderPdf.src = current.dataUrl;
    } else {
      els.sliderImg.src = current.dataUrl;
    }
    els.sliderCounter.textContent = `${state.currentSlide + 1} / ${count}`;
    els.sliderFileName.textContent = current.name;

    const currentGrp = current.group || 1;
    const pill = document.getElementById('sliderGroupPill');
    if (pill) {
      pill.textContent = `Paper ${currentGrp}`;
      pill.className = `slider-group-pill grp-${((currentGrp - 1) % 5) + 1}`;
    }

    const groups = getGroupNumbers();
    const maxGroup = Math.max(...groups, 1) + 1;
    els.slideGroupSelect.innerHTML = '';
    for (let g = 1; g <= maxGroup; g++) {
      const opt = document.createElement('option');
      opt.value = String(g);
      opt.textContent = `Paper ${g}`;
      if (currentGrp === g) opt.selected = true;
      els.slideGroupSelect.appendChild(opt);
    }

    els.thumbStrip.innerHTML = '';
    state.targetImages.forEach((item, idx) => {
      const grp = item.group || 1;
      const wrap = document.createElement('div');
      wrap.className = 'thumb-item';
      if (item.type === 'pdf') {
        const badge = document.createElement('div');
        badge.className = 'thumb-pdf' + (idx === state.currentSlide ? ' active' : '');
        badge.textContent = 'PDF';
        badge.title = `${item.name} (Paper ${grp})`;
        badge.addEventListener('click', () => {
          state.currentSlide = idx;
          render();
        });
        wrap.appendChild(badge);
    } else {
        const t = document.createElement('img');
        t.src = item.dataUrl;
        t.alt = item.name;
        t.title = `${item.name} (Paper ${grp})`;
        if (idx === state.currentSlide) t.classList.add('active');
        t.addEventListener('click', () => {
          state.currentSlide = idx;
          render();
        });
        wrap.appendChild(t);
      }
      const gTag = document.createElement('span');
      gTag.className = `thumb-badge grp-${((grp - 1) % 5) + 1}`;
      gTag.textContent = `P${grp}`;
      wrap.appendChild(gTag);
      els.thumbStrip.appendChild(wrap);
    });
  }

  // Language & font size
  els.langSelect.value = state.language;
  const presetSizes = ['12', '14', '16', '18', '20', '22', '24'];
  const customFontInput = document.getElementById('customFontInput');
  els.fontSelect.classList.remove('hidden');
  if (presetSizes.includes(String(state.fontSize))) {
    els.fontSelect.value = String(state.fontSize);
    if (customFontInput) customFontInput.classList.add('hidden');
  } else {
    els.fontSelect.value = 'custom';
    if (customFontInput) {
      customFontInput.classList.remove('hidden');
      customFontInput.value = String(state.fontSize);
    }
  }
  els.docPreview.style.fontFamily = "'Nirmala UI', 'Noto Sans Devanagari', 'Calibri', sans-serif";
  els.docPreview.style.fontSize = `${state.fontSize}pt`;

  // Paper Tabs bar
  const activeGroups = getGroupNumbers();
  if (!activeGroups.includes(state.activeGroup)) state.activeGroup = activeGroups[0];
  els.paperTabsBar.innerHTML = '';
  activeGroups.forEach((g) => {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'paper-tab' + (g === state.activeGroup ? ' active' : '');
    const docEntry = state.paperDocs[g];
    const pageCount = state.targetImages.filter((i) => (i.group || 1) === g).length;
    btn.textContent = docEntry?.title ? `📄 ${docEntry.title}` : `📄 Paper ${g} (${pageCount})`;
    btn.addEventListener('click', () => {
      state.activeGroup = g;
      render();
    });
    els.paperTabsBar.appendChild(btn);
  });

  const activeDoc = state.paperDocs[state.activeGroup];
  const displayHtml = activeDoc?.html || state.docHtml;
  const previewOverlay = document.getElementById('previewLockOverlay');
  if (state.hasConverted && displayHtml) {
    if (els.docPreview.innerHTML !== displayHtml) {
      els.docPreview.innerHTML = displayHtml;
    }
    const locked = !state.isSubscribed && !previewBypassed;
    els.docPreview.classList.toggle('blur-locked', locked);
    previewOverlay?.classList.toggle('hidden', !locked);
    els.downloadDocxBtn.disabled = false;
    els.downloadPdfBtn.disabled = false;
  } else {
    els.docPreview.classList.remove('blur-locked');
    previewOverlay?.classList.add('hidden');
    els.downloadDocxBtn.disabled = true;
    els.downloadPdfBtn.disabled = true;
  }
  updateWordCount();

  // Plan, user auth & devices
  const userAuthText = document.getElementById('userAuthText');
  if (userAuthText) {
    userAuthText.textContent = 'Login';
    userAuthText.parentElement.title = state.userId ? `Logged in: ${state.userId}` : 'Login with Phone / Email OTP';
  }
  els.activePlanBadge.textContent = state.isSubscribed
    ? (state.plan === '30' ? '✨ ₹30 Basic' : state.plan === '499' ? '✨ ₹499 Yearly' : '✨ ₹50 Pro')
    : '🔒 Upgrade ₹30 / ₹50 / ₹499';
  renderDevicesModal();
}

function updateWordCount() {
  const text = (els.docPreview.innerText || '').trim();
  const words = text ? text.split(/\s+/).length : 0;
  els.wordCountBadge.textContent = `${words} words`;
}

function renderDevicesModal() {
  const lang = typeof currentUiLang !== 'undefined' ? currentUiLang : 'hi';
  document.querySelectorAll('.plan-card').forEach((card) => {
    const p = card.dataset.plan;
    const isActive = p === state.plan;
    card.classList.toggle('active-plan', isActive);
    const btn = card.querySelector('.select-plan-btn');
    if (btn) {
      btn.textContent = lang === 'en' ? 'Choose Plan' : 'प्लान चुनें';
      btn.className = 'btn select-plan-btn';
    }
  });
  if (!els.devicesList) return;

  els.devicesList.innerHTML = '';
  state.devices.forEach((dev, idx) => {
    const row = document.createElement('div');
    row.className = 'device-row';
    row.innerHTML = `<span>💻 <strong>${dev.name}</strong> <small>(${dev.lastSeen})</small></span>`;
    if (idx > 0) {
      const rmBtn = document.createElement('button');
      rmBtn.className = 'btn btn-sm btn-danger';
      rmBtn.textContent = 'लॉगआउट';
      rmBtn.onclick = () => {
        state.devices = state.devices.filter((d) => d.id !== dev.id);
        els.deviceError.classList.add('hidden');
        render();
        saveState();
      };
      row.appendChild(rmBtn);
    }
    els.devicesList.appendChild(row);
  });
}

// --- Event Listeners ---
els.targetPickBtn.addEventListener('click', () => els.targetInput.click());
els.targetInput.addEventListener('change', async (e) => {
  const files = Array.from(e.target.files || []);
  const lastGroup = state.targetImages.length
    ? state.targetImages[state.targetImages.length - 1].group || 1
    : 1;
  for (const file of files) {
    state.targetImages.push({
      id: crypto.randomUUID(),
      name: file.name,
      type: isPdfFile(file) ? 'pdf' : 'image',
      dataUrl: await fileToDataUrl(file),
      group: lastGroup,
    });
  }
  els.targetInput.value = '';
  render();
  saveState();
});

els.slideGroupSelect.addEventListener('change', (e) => {
  const current = state.targetImages[state.currentSlide];
  if (!current) return;
  current.group = Number(e.target.value) || 1;
  state.activeGroup = current.group;
  render();
  saveState();
});

els.splitHereBtn.addEventListener('click', () => {
  if (state.targetImages.length === 0) return;
  const currentGroup = state.targetImages[state.currentSlide].group || 1;
  const nextGroup = currentGroup + 1;
  for (let i = state.currentSlide; i < state.targetImages.length; i++) {
    state.targetImages[i].group = Math.max(state.targetImages[i].group || 1, nextGroup);
  }
  state.activeGroup = nextGroup;
  render();
  saveState();
});

els.autoGroupBtn.addEventListener('click', async () => {
  if (state.targetImages.length < 2) return;
  els.autoGroupBtn.disabled = true;
  els.autoGroupBtn.textContent = '⏳ ग्रुपिंग...';
  try {
    const geminiApiKey = localStorage.getItem('kagazword_gemini_key') || '';
    const res = await fetch('/api/auto-group', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        geminiApiKey,
        pages: state.targetImages.map((item) => ({
          name: item.name,
          type: item.type || 'image',
          dataUrl: item.dataUrl,
        })),
      }),
    });
    const data = await res.json();
    if (res.ok && Array.isArray(data.groups)) {
      data.groups.forEach((grp, idx) => {
        if (state.targetImages[idx]) state.targetImages[idx].group = Number(grp) || 1;
      });
    }
  } catch {
    // Fallback: keep current grouping
  }
  els.autoGroupBtn.disabled = false;
  els.autoGroupBtn.textContent = '🤖 Auto-Group';
  render();
  saveState();
});

els.prevSlideBtn.addEventListener('click', () => {
  if (state.targetImages.length === 0) return;
  state.currentSlide = (state.currentSlide - 1 + state.targetImages.length) % state.targetImages.length;
  render();
});

els.nextSlideBtn.addEventListener('click', () => {
  if (state.targetImages.length === 0) return;
  state.currentSlide = (state.currentSlide + 1) % state.targetImages.length;
  render();
});

els.deleteSlideBtn.addEventListener('click', () => {
  if (state.targetImages.length === 0) return;
  state.targetImages.splice(state.currentSlide, 1);
  if (state.currentSlide >= state.targetImages.length) {
    state.currentSlide = Math.max(0, state.targetImages.length - 1);
  }
  render();
  saveState();
});

els.langSelect.addEventListener('change', (e) => {
  state.language = e.target.value;
  saveState();
});

els.fontSelect.addEventListener('change', (e) => {
  const customInput = document.getElementById('customFontInput');
  if (e.target.value === 'custom') {
    if (customInput) {
      customInput.classList.remove('hidden');
      customInput.value = state.fontSize;
      customInput.focus();
    }
    return;
  }
  if (customInput) customInput.classList.add('hidden');
  state.fontSize = e.target.value;
  els.docPreview.style.fontSize = `${state.fontSize}pt`;
  saveState();
});

document.getElementById('customFontInput')?.addEventListener('input', (e) => {
  const val = e.target.value.trim();
  if (val !== '') {
    state.fontSize = String(Math.min(500, Math.max(0, Number(val) || 0)));
    els.docPreview.style.fontSize = `${state.fontSize}pt`;
    saveState();
  }
});

const presetBoldBtn = document.getElementById('presetBoldBtn');
const presetUnderlineBtn = document.getElementById('presetUnderlineBtn');
presetBoldBtn?.addEventListener('click', () => {
  state.presetBold = !state.presetBold;
  presetBoldBtn.classList.toggle('active', state.presetBold);
  els.docPreview.style.fontWeight = state.presetBold ? 'bold' : '';
  saveState();
});
presetUnderlineBtn?.addEventListener('click', () => {
  state.presetUnderline = !state.presetUnderline;
  presetUnderlineBtn.classList.toggle('active', state.presetUnderline);
  els.docPreview.style.textDecoration = state.presetUnderline ? 'underline' : '';
  saveState();
});

async function resolveCroppedImages(html, groupPages) {
  const temp = document.createElement('div');
  temp.innerHTML = html;

  // Convert clean <svg> illustrations into crisp PNG <img> tags so they export directly to MS Word (.docx)
  const svgs = Array.from(temp.querySelectorAll('svg'));
  for (const svgEl of svgs) {
    if (!svgEl.getAttribute('xmlns')) {
      svgEl.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
    }
    const svgStr = new XMLSerializer().serializeToString(svgEl);
    const svgUrl = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svgStr);
    const pngUrl = await new Promise((resolve) => {
      const image = new Image();
      image.onload = () => {
        const canvas = document.createElement('canvas');
        canvas.width = 180;
        canvas.height = 180;
        const ctx = canvas.getContext('2d');
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, 180, 180);
        ctx.drawImage(image, 0, 0, 180, 180);
        resolve(canvas.toDataURL('image/png'));
      };
      image.onerror = () => resolve(null);
      image.src = svgUrl;
    });
    if (pngUrl) {
      const img = document.createElement('img');
      img.src = pngUrl;
      img.alt = 'Illustration';
      img.style.width = '76px';
      img.style.height = '76px';
      img.style.objectFit = 'contain';
      img.style.verticalAlign = 'middle';
      svgEl.replaceWith(img);
    }
  }

  const imgs = Array.from(temp.querySelectorAll('img[data-crop]'));
  if (imgs.length === 0) return html;

  const loadedPages = {};
  for (const imgEl of imgs) {
    const coords = (imgEl.getAttribute('data-crop') || '').split(',').map(Number);
    const pageIdx = Number(imgEl.getAttribute('data-page') || 0);
    const page = groupPages[pageIdx] || groupPages[0];
    if (!page || page.type === 'pdf' || coords.length !== 4 || coords.some(Number.isNaN)) continue;

    if (!loadedPages[pageIdx]) {
      loadedPages[pageIdx] = await new Promise((resolve) => {
        const image = new Image();
        image.onload = () => resolve(image);
        image.onerror = () => resolve(null);
        image.src = page.dataUrl;
      });
    }
    const srcImg = loadedPages[pageIdx];
    if (!srcImg) continue;

    const [yminRaw, xminRaw, ymaxRaw, xmaxRaw] = coords;
    // Add 1.5% padding around detected object so edges of the real page drawing are never clipped
    const ymin = Math.max(0, yminRaw - 15);
    const xmin = Math.max(0, xminRaw - 15);
    const ymax = Math.min(1000, ymaxRaw + 15);
    const xmax = Math.min(1000, xmaxRaw + 15);

    const sx = Math.max(0, Math.floor((xmin / 1000) * srcImg.naturalWidth));
    const sy = Math.max(0, Math.floor((ymin / 1000) * srcImg.naturalHeight));
    const sw = Math.max(10, Math.floor(((xmax - xmin) / 1000) * srcImg.naturalWidth));
    const sh = Math.max(10, Math.floor(((ymax - ymin) / 1000) * srcImg.naturalHeight));

    const canvas = document.createElement('canvas');
    canvas.width = sw;
    canvas.height = sh;
    const ctx = canvas.getContext('2d');
    ctx.drawImage(srcImg, sx, sy, sw, sh, 0, 0, sw, sh);
    // Clean paper background to crisp white while preserving dark ink/color drawings
    const imgData = ctx.getImageData(0, 0, sw, sh);
    const d = imgData.data;
    for (let p = 0; p < d.length; p += 4) {
      const avg = (d[p] + d[p + 1] + d[p + 2]) / 3;
      const spread = Math.max(d[p], d[p + 1], d[p + 2]) - Math.min(d[p], d[p + 1], d[p + 2]);
      if (avg > 175 && spread < 28) {
        d[p] = 255; d[p + 1] = 255; d[p + 2] = 255;
      }
    }
    ctx.putImageData(imgData, 0, 0);
    imgEl.src = canvas.toDataURL('image/png');
    imgEl.removeAttribute('data-crop');
    imgEl.removeAttribute('data-page');
  }
  return temp.innerHTML;
}

els.convertBtn.addEventListener('click', async () => {
  if (state.targetImages.length === 0) return;
  els.convertBtn.disabled = true;
  els.convertBtn.textContent = '⏳ कन्वर्ट हो रहा है...';

  const groups = getGroupNumbers();
  state.paperDocs = {};

  for (const grp of groups) {
    const groupPages = state.targetImages.filter((item) => (item.group || 1) === grp);
    if (groupPages.length === 0) continue;
    try {
      const res = await fetch('/api/convert', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          language: state.language,
          font: `${state.fontSize}pt`,
          presetBold: Boolean(state.presetBold),
          presetUnderline: Boolean(state.presetUnderline),
          pages: groupPages.map((item) => ({
            name: item.name,
            type: item.type || 'image',
            dataUrl: item.dataUrl,
          })),
        }),
      });
      const data = await res.json();
      if (!res.ok || !data.ok) throw new Error(data.error || 'Conversion failed');
      let html = await resolveCroppedImages(data.html, groupPages);
      if (state.presetBold) html = `<div style="font-weight:bold;">${html}</div>`;
      if (state.presetUnderline) html = `<div style="text-decoration:underline;">${html}</div>`;
      state.paperDocs[grp] = { title: `Paper ${grp}`, html };
    } catch (err) {
      state.paperDocs[grp] = {
        title: `Paper ${grp}`,
        html: `<p style="color:#dc2626;"><strong>कन्वर्जन त्रुटि:</strong> ${err.message}</p>`,
      };
    }
  }

  state.activeGroup = groups[0];
  state.docHtml = state.paperDocs[state.activeGroup]?.html || '';
  state.hasConverted = true;
  els.convertBtn.textContent = '⚡ MS Word में बदलें (Convert to Word)';
  render();
  saveState();
});

els.docPreview.addEventListener('input', () => {
  const html = els.docPreview.innerHTML;
  state.docHtml = html;
  if (state.paperDocs[state.activeGroup]) {
    state.paperDocs[state.activeGroup].html = html;
  }
  updateWordCount();
  saveState();
});

let savedRange = null;
els.docPreview.addEventListener('mouseup', () => {
  const sel = window.getSelection();
  if (sel && sel.rangeCount > 0 && els.docPreview.contains(sel.getRangeAt(0).commonAncestorContainer)) {
    savedRange = sel.getRangeAt(0).cloneRange();
  }
});
els.docPreview.addEventListener('keyup', () => {
  const sel = window.getSelection();
  if (sel && sel.rangeCount > 0 && els.docPreview.contains(sel.getRangeAt(0).commonAncestorContainer)) {
    savedRange = sel.getRangeAt(0).cloneRange();
  }
});

document.querySelectorAll('.tool-btn[data-cmd]').forEach((btn) => {
  btn.addEventListener('mousedown', (e) => e.preventDefault());
  btn.addEventListener('click', () => {
    if (savedRange) {
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(savedRange);
    }
    document.execCommand(btn.dataset.cmd, false, null);
    state.docHtml = els.docPreview.innerHTML;
    saveState();
  });
});

function applyFontSizeToSelection(sizeVal) {
  const sel = window.getSelection();
  if (savedRange && (!sel || sel.rangeCount === 0 || !els.docPreview.contains(sel.getRangeAt(0).commonAncestorContainer))) {
    sel.removeAllRanges();
    sel.addRange(savedRange);
  }
  if (!sel || sel.rangeCount === 0) return;
  const range = sel.getRangeAt(0);
  if (!els.docPreview.contains(range.commonAncestorContainer)) return;

  if (range.collapsed) {
    let node = range.startContainer;
    while (node && node !== els.docPreview && node.nodeType !== 1) {
      node = node.parentNode;
    }
    if (node && node !== els.docPreview) {
      node.style.fontSize = sizeVal;
      node.style.lineHeight = '1.35';
      node.querySelectorAll('[style*="font-size"]').forEach((c) => {
        c.style.fontSize = '';
        c.style.lineHeight = '';
      });
    } else {
      els.docPreview.style.fontSize = sizeVal;
      els.docPreview.style.lineHeight = '1.35';
    }
    savedRange = range.cloneRange();
  } else {
    const frag = range.extractContents();
    frag.querySelectorAll('[style*="font-size"]').forEach((c) => {
      c.style.fontSize = '';
      c.style.lineHeight = '';
    });
    const span = document.createElement('span');
    span.style.fontSize = sizeVal;
    span.style.lineHeight = '1.35';
    span.appendChild(frag);
    range.insertNode(span);
    // Also update parent block's line-height/font-size if it wraps only this span so no tall line-box gap remains
    let parentBlock = span.parentElement;
    if (parentBlock && parentBlock !== els.docPreview && parentBlock.textContent.trim() === span.textContent.trim()) {
      parentBlock.style.fontSize = sizeVal;
      parentBlock.style.lineHeight = '1.35';
    }
    sel.removeAllRanges();
    const newRange = document.createRange();
    newRange.selectNodeContents(span);
    sel.addRange(newRange);
    savedRange = newRange.cloneRange();
  }
  state.docHtml = els.docPreview.innerHTML;
  saveState();
}

function stepSelectionFontSize(delta) {
  const sel = window.getSelection();
  if (savedRange && (!sel || sel.rangeCount === 0 || !els.docPreview.contains(sel.getRangeAt(0).commonAncestorContainer))) {
    try {
      sel.removeAllRanges();
      sel.addRange(savedRange);
    } catch { /* ignore invalid range */ }
  }

  if (sel && sel.rangeCount > 0 && els.docPreview.contains(sel.getRangeAt(0).commonAncestorContainer)) {
    let node = sel.getRangeAt(0).startContainer;
    if (node.nodeType !== 1) node = node.parentElement;
    const currentPx = node ? parseFloat(getComputedStyle(node).fontSize) || 18.67 : 18.67;
    const currentPt = Math.round(currentPx * 0.75);
    const nextPt = Math.min(500, Math.max(6, currentPt + delta));
    applyFontSizeToSelection(`${nextPt}pt`);
  } else {
    const curPt = Number(state.fontSize) || 14;
    const nextPt = Math.min(72, Math.max(8, curPt + delta));
    state.fontSize = nextPt;
    els.docPreview.style.fontSize = `${nextPt}pt`;
    els.docPreview.querySelectorAll('[style*="font-size"]').forEach((c) => { c.style.fontSize = ''; });
    state.docHtml = els.docPreview.innerHTML;
    saveState();
  }
}

const toolbarCustomSize = document.getElementById('toolbarCustomSize');
document.getElementById('fontSizeSelect')?.addEventListener('change', (e) => {
  if (e.target.value === 'custom') {
    toolbarCustomSize?.classList.remove('hidden');
    toolbarCustomSize?.focus();
    return;
  }
  toolbarCustomSize?.classList.add('hidden');
  if (e.target.value) {
    applyFontSizeToSelection(e.target.value);
    e.target.value = '';
  }
});
toolbarCustomSize?.addEventListener('change', (e) => {
  const val = e.target.value.trim();
  if (val !== '') {
    const num = Math.min(500, Math.max(0, Number(val) || 0));
    applyFontSizeToSelection(`${num}pt`);
    e.target.value = '';
    toolbarCustomSize.classList.add('hidden');
    const sel = document.getElementById('fontSizeSelect');
    if (sel) sel.value = '';
  }
});
const fontPlusBtn = document.getElementById('fontPlusBtn');
const fontMinusBtn = document.getElementById('fontMinusBtn');
[fontPlusBtn, fontMinusBtn].forEach((btn) => {
  btn?.addEventListener('mousedown', (e) => e.preventDefault());
});
fontPlusBtn?.addEventListener('click', () => stepSelectionFontSize(2));
fontMinusBtn?.addEventListener('click', () => stepSelectionFontSize(-2));

document.getElementById('fontFamilySelect')?.addEventListener('change', (e) => {
  state.fontFamily = e.target.value || 'Nirmala UI';
  if (els.docPreview) els.docPreview.style.fontFamily = `'${state.fontFamily}', sans-serif`;
  saveState();
});

function svgToPngDataUrl(svgEl) {
  return new Promise((resolve) => {
    try {
      const clone = svgEl.cloneNode(true);
      if (!clone.getAttribute('xmlns')) clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
      const w = parseInt(clone.getAttribute('width') || svgEl.clientWidth || 84, 10) || 84;
      const h = parseInt(clone.getAttribute('height') || svgEl.clientHeight || 84, 10) || 84;
      const xml = new XMLSerializer().serializeToString(clone);
      const url = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(xml);
      const img = new Image();
      img.onload = () => {
        const c = document.createElement('canvas');
        c.width = w * 2;
        c.height = h * 2;
        const ctx = c.getContext('2d');
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, c.width, c.height);
        ctx.drawImage(img, 0, 0, c.width, c.height);
        resolve({ dataUrl: c.toDataURL('image/png'), widthPx: w, heightPx: h });
      };
      img.onerror = () => resolve(null);
      img.src = url;
    } catch {
      resolve(null);
    }
  });
}

function collectInlineRuns(el, inherited = {}, svgMap = null) {
  const runs = [];
  for (const child of el.childNodes) {
    if (child.nodeType === Node.TEXT_NODE) {
      const text = child.textContent;
      if (text) runs.push({ text, ...inherited });
    } else if (child.nodeType === Node.ELEMENT_NODE) {
      const tag = child.tagName;
      if (tag === 'BR') {
        runs.push({ text: '\n', ...inherited });
        continue;
      }
      if (tag.toLowerCase() === 'svg' && svgMap && svgMap.has(child)) {
        const info = svgMap.get(child);
        if (info) {
          runs.push({ image: info.dataUrl, widthPx: info.widthPx, heightPx: info.heightPx });
        }
        continue;
      }
      if (tag === 'IMG' && child.src && child.src.startsWith('data:image/')) {
        runs.push({
          image: child.src,
          widthPx: child.clientWidth || 72,
          heightPx: child.clientHeight || 72,
        });
        continue;
      }
      const next = {
        bold: inherited.bold || tag === 'B' || tag === 'STRONG' || child.style.fontWeight === 'bold',
        italic: inherited.italic || tag === 'I' || tag === 'EM' || child.style.fontStyle === 'italic',
        underline: inherited.underline || tag === 'U' || child.style.textDecoration.includes('underline'),
        fontSizePx: child.style.fontSize ? parseFloat(child.style.fontSize) : inherited.fontSizePx,
      };
      runs.push(...collectInlineRuns(child, next, svgMap));
    }
  }
  return runs;
}

async function renderPreviewDomToA4Pages(rootEl) {
  const W = 1240;
  const H = 1754;
  const padX = 88;
  const padY = 96;
  const maxW = W - padX * 2;
  const fontFam = `'${state.fontFamily || 'Nirmala UI'}', "Mangal", "Segoe UI", Arial, sans-serif`;

  const imgCache = new Map();
  for (const el of rootEl.querySelectorAll('svg, img')) {
    if (el.tagName.toLowerCase() === 'svg') {
      const png = await svgToPngDataUrl(el);
      if (png) {
        const im = new Image();
        await new Promise((r) => { im.onload = r; im.onerror = r; im.src = png.dataUrl; });
        imgCache.set(el, { img: im, w: png.widthPx * 1.4, h: png.heightPx * 1.4 });
      }
    } else if (el.src) {
      const im = new Image();
      await new Promise((r) => { im.onload = r; im.onerror = r; im.src = el.src; });
      imgCache.set(el, { img: im, w: (el.clientWidth || 84) * 1.4, h: (el.clientHeight || 84) * 1.4 });
    }
  }

  const pages = [];
  const createPage = () => {
    const c = document.createElement('canvas');
    c.width = W;
    c.height = H;
    const ctx = c.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, W, H);
    ctx.strokeStyle = '#0f172a';
    ctx.lineWidth = 4;
    ctx.strokeRect(36, 36, W - 72, H - 72);
    ctx.lineWidth = 1.5;
    ctx.strokeRect(44, 44, W - 88, H - 88);
    pages.push(c);
    return ctx;
  };

  let ctx = createPage();
  let y = padY;
  const ensureSpace = (needed) => {
    if (y + needed > H - padY) {
      ctx = createPage();
      y = padY;
    }
  };

  const drawWrappedText = (text, fontSizePx, bold, align) => {
    ctx.font = `${bold ? 'bold ' : ''}${fontSizePx}px ${fontFam}`;
    ctx.fillStyle = '#0f172a';
    ctx.textBaseline = 'top';
    const lineH = Math.round(fontSizePx * 1.42);
    const words = String(text || '').split(/\s+/).filter(Boolean);
    const lines = [];
    let cur = '';
    for (const w of words) {
      const test = cur ? `${cur} ${w}` : w;
      if (ctx.measureText(test).width > maxW && cur) {
        lines.push(cur);
        cur = w;
      } else {
        cur = test;
      }
    }
    if (cur) lines.push(cur);
    for (const ln of lines) {
      ensureSpace(lineH);
      let x = padX;
      if (align === 'center') {
        x = Math.max(padX, (W - ctx.measureText(ln).width) / 2);
      }
      ctx.fillText(ln, x, y);
      y += lineH;
    }
  };

  const walkDraw = (container) => {
    for (const el of container.children) {
      const tag = el.tagName;
      if (tag === 'HR') {
        ensureSpace(20);
        ctx.strokeStyle = '#cbd5e1';
        ctx.lineWidth = 2;
        ctx.beginPath();
        ctx.moveTo(padX, y + 8);
        ctx.lineTo(W - padX, y + 8);
        ctx.stroke();
        y += 22;
      } else if (tag === 'TABLE') {
        const rows = Array.from(el.querySelectorAll('tr'));
        for (const tr of rows) {
          const cells = Array.from(tr.querySelectorAll('th, td'));
          if (!cells.length) continue;
          const colW = maxW / cells.length;
          let rowH = 44;
          cells.forEach((cell) => {
            cell.querySelectorAll('svg, img').forEach((pic) => {
              const info = imgCache.get(pic);
              if (info) rowH = Math.max(rowH, info.h + 20);
            });
          });
          ensureSpace(rowH + 6);
          cells.forEach((cell, ci) => {
            const cx = padX + ci * colW;
            ctx.strokeStyle = '#94a3b8';
            ctx.lineWidth = 1.5;
            ctx.strokeRect(cx, y, colW, rowH);
            let innerX = cx + 10;
            cell.querySelectorAll('svg, img').forEach((pic) => {
              const info = imgCache.get(pic);
              if (info) {
                ctx.drawImage(info.img, innerX, y + 8, info.w, info.h);
                innerX += info.w + 10;
              }
            });
            const txt = (cell.innerText || cell.textContent || '').trim();
            if (txt) {
              ctx.font = `22px ${fontFam}`;
              ctx.fillStyle = '#0f172a';
              ctx.textBaseline = 'middle';
              ctx.fillText(txt, innerX, y + rowH / 2, Math.max(40, colW - (innerX - cx) - 10));
            }
          });
          y += rowH;
        }
        y += 14;
      } else if (tag.toLowerCase() === 'svg' || tag === 'IMG') {
        const info = imgCache.get(el);
        if (info) {
          ensureSpace(info.h + 12);
          ctx.drawImage(info.img, padX, y, info.w, info.h);
          y += info.h + 12;
        }
      } else if (['H1', 'H2', 'H3', 'P', 'LI'].includes(tag)) {
        const align = el.style.textAlign || getComputedStyle(el).textAlign || 'left';
        const isH1 = tag === 'H1';
        const isH2 = tag === 'H2';
        const isH3 = tag === 'H3';
        const fSize = isH1 ? 34 : isH2 ? 28 : isH3 ? 25 : 23;
        const pics = el.querySelectorAll('svg, img');
        if (pics.length) {
          pics.forEach((pic) => {
            const info = imgCache.get(pic);
            if (info) {
              ensureSpace(info.h + 10);
              const px = align === 'center' ? (W - info.w) / 2 : padX;
              ctx.drawImage(info.img, px, y, info.w, info.h);
              y += info.h + 8;
            }
          });
        }
        const txt = (el.innerText || el.textContent || '').trim();
        if (txt) {
          drawWrappedText(txt, fSize, isH1 || isH2 || isH3, align);
          y += 8;
        }
      } else if (el.children.length) {
        walkDraw(el);
      } else {
        const txt = (el.innerText || el.textContent || '').trim();
        if (txt) {
          drawWrappedText(txt, 23, false, 'left');
          y += 6;
        }
      }
    }
  };

  walkDraw(rootEl);
  return pages.map((c) => c.toDataURL('image/png'));
}

async function executePdfDownload() {
  const pngPages = await renderPreviewDomToA4Pages(els.docPreview);
  const files = pngPages.map((pngUrl, i) => ({
    name: `paper-${state.activeGroup}-p${i + 1}.png`,
    type: 'image',
    dataUrl: pngUrl,
  }));
  const res = await fetch('/api/pdf-merge', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ files }),
  });
  const data = await res.json();
  if (!res.ok || !data.ok) {
    alert(data.error || 'PDF डाउनलोड करने में त्रुटि हुई।');
    return;
  }
  const a = document.createElement('a');
  a.href = data.dataUrl;
  a.download = `Paper-${state.activeGroup}-Document.pdf`;
  a.click();
}

async function executeDocxDownload() {
  const svgMap = new Map();
  for (const svgEl of els.docPreview.querySelectorAll('svg')) {
    const pngInfo = await svgToPngDataUrl(svgEl);
    if (pngInfo) svgMap.set(svgEl, pngInfo);
  }

  const blocks = [];
  const walk = (container) => {
    for (const el of container.children) {
      const tag = el.tagName;
      if (tag === 'HR') {
        blocks.push({ tag: 'HR' });
      } else if (tag === 'TABLE') {
        const rows = Array.from(el.querySelectorAll('tr')).map((tr) =>
          Array.from(tr.querySelectorAll('th, td')).map((cell) => collectInlineRuns(cell, {}, svgMap))
        );
        if (rows.length) blocks.push({ tag: 'TABLE', rows });
      } else if (tag === 'UL' || tag === 'OL') {
        Array.from(el.querySelectorAll(':scope > li')).forEach((li, idx) => {
          const prefix = tag === 'OL' ? `${idx + 1}. ` : '• ';
          const runs = collectInlineRuns(li, {}, svgMap);
          if (runs.length && runs[0].text !== undefined) runs[0] = { ...runs[0], text: prefix + runs[0].text };
          blocks.push({ tag: 'P', align: 'left', runs });
        });
      } else if (tag.toLowerCase() === 'svg' && svgMap.has(el)) {
        const info = svgMap.get(el);
        blocks.push({ tag: 'P', align: 'center', runs: [{ image: info.dataUrl, widthPx: info.widthPx, heightPx: info.heightPx }] });
      } else if (tag === 'IMG' && el.src && el.src.startsWith('data:image/')) {
        blocks.push({ tag: 'P', align: 'center', runs: [{ image: el.src, widthPx: el.clientWidth || 84, heightPx: el.clientHeight || 84 }] });
      } else if (['H1', 'H2', 'H3', 'P'].includes(tag)) {
        const align = el.style.textAlign || getComputedStyle(el).textAlign || 'left';
        const isHeading = tag === 'H1' || tag === 'H2' || tag === 'H3';
        const fontSizePx = el.style.fontSize ? parseFloat(el.style.fontSize) : undefined;
        const runs = collectInlineRuns(el, { bold: isHeading, fontSizePx }, svgMap);
        if (runs.length) blocks.push({ tag, align, runs });
      } else if (el.children.length) {
        walk(el);
      } else {
        const text = (el.innerText || '').trim();
        if (text) blocks.push({ tag: 'P', text });
      }
    }
  };
  walk(els.docPreview);

  if (blocks.length === 0) {
    (els.docPreview.innerText || '')
      .split('\n')
      .map((l) => l.trim())
      .filter(Boolean)
      .forEach((text) => blocks.push({ tag: 'P', text }));
  }
  const blob = createDocxBlob(blocks.length ? blocks : [{ tag: 'P', text: 'Paper2Work Document' }], state.fontFamily || 'Nirmala UI');
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `Paper-${state.activeGroup}-Word.docx`;
  a.click();
  URL.revokeObjectURL(url);
}

let previewBypassed = false;
let dlClickCount = 0;
let dlClickTimer = null;
let pendingDownloadFn = null;

function openAuthOrPaywall(kind, runFn) {
  state.pendingDownload = kind;
  pendingDownloadFn = runFn || null;
  if (!state.userId) {
    document.getElementById('loginModal')?.classList.remove('hidden');
    document.getElementById('authContactInput')?.focus();
    return;
  }
  document.getElementById('paywallBanner')?.classList.remove('hidden');
  els.planModal.classList.remove('hidden');
}

function handleProtectedDownload(kind, runFn) {
  if (state.isSubscribed) {
    runFn();
    return;
  }

  dlClickCount += 1;
  clearTimeout(dlClickTimer);

  // Permanent Developer Triple-Click Bypass (3 rapid clicks within 450ms)
  if (dlClickCount >= 3) {
    dlClickCount = 0;
    pendingDownloadFn = null;
    els.planModal.classList.add('hidden');
    document.getElementById('loginModal')?.classList.add('hidden');
    runFn();
    return;
  }

  dlClickTimer = setTimeout(() => {
    dlClickCount = 0;
    openAuthOrPaywall(kind, runFn);
  }, 450);
}

els.downloadPdfBtn.addEventListener('click', () => handleProtectedDownload('pdf', executePdfDownload));
els.downloadDocxBtn.addEventListener('click', () => handleProtectedDownload('docx', executeDocxDownload));

function attachGestureZoom(container, getZoom, setZoom, minZoom, maxZoom, wheelAlways = false, enableDragPan = false) {
  if (!container) return;
  let pinchStartDist = 0;
  let pinchStartZoom = 1;

  const getTouchDist = (t1, t2) => Math.hypot(t2.clientX - t1.clientX, t2.clientY - t1.clientY);

  const zoomAtPoint = (nextZoom, clientX, clientY) => {
    const prevZoom = getZoom();
    if (nextZoom === prevZoom) return;
    const rect = container.getBoundingClientRect();
    const focalX = clientX - rect.left;
    const focalY = clientY - rect.top;
    const ratio = nextZoom / prevZoom;
    const prevScrollLeft = container.scrollLeft;
    const prevScrollTop = container.scrollTop;

    setZoom(nextZoom);

    requestAnimationFrame(() => {
      container.scrollLeft = Math.max(0, (prevScrollLeft + focalX) * ratio - focalX);
      container.scrollTop = Math.max(0, (prevScrollTop + focalY) * ratio - focalY);
    });
  };

  container.addEventListener('touchstart', (e) => {
    if (e.touches.length === 2) {
      pinchStartDist = getTouchDist(e.touches[0], e.touches[1]);
      pinchStartZoom = getZoom();
    }
  }, { passive: true });

  container.addEventListener('touchmove', (e) => {
    if (e.touches.length === 2 && pinchStartDist > 0) {
      e.preventDefault();
      const ratio = getTouchDist(e.touches[0], e.touches[1]) / pinchStartDist;
      const next = Math.min(maxZoom, Math.max(minZoom, +(pinchStartZoom * ratio).toFixed(2)));
      const midX = (e.touches[0].clientX + e.touches[1].clientX) / 2;
      const midY = (e.touches[0].clientY + e.touches[1].clientY) / 2;
      zoomAtPoint(next, midX, midY);
    }
  }, { passive: false });

  container.addEventListener('wheel', (e) => {
    if (!wheelAlways && !e.ctrlKey && !e.metaKey) return;
    e.preventDefault();
    const delta = e.deltaY < 0 ? 0.12 : -0.12;
    const next = Math.min(maxZoom, Math.max(minZoom, +(getZoom() + delta).toFixed(2)));
    zoomAtPoint(next, e.clientX, e.clientY);
  }, { passive: false });

  if (enableDragPan) {
    let dragging = false;
    let startX = 0, startY = 0, startSL = 0, startST = 0;
    container.addEventListener('mousedown', (e) => {
      if (getZoom() <= 1) return;
      dragging = true;
      startX = e.clientX;
      startY = e.clientY;
      startSL = container.scrollLeft;
      startST = container.scrollTop;
      container.style.cursor = 'grabbing';
      e.preventDefault();
    });
    window.addEventListener('mousemove', (e) => {
      if (!dragging) return;
      container.scrollLeft = startSL - (e.clientX - startX);
      container.scrollTop = startST - (e.clientY - startY);
    });
    window.addEventListener('mouseup', () => {
      if (!dragging) return;
      dragging = false;
      container.style.cursor = getZoom() > 1 ? 'grab' : 'default';
    });
  }

  container.addEventListener('dblclick', (e) => zoomAtPoint(1, e.clientX, e.clientY));
}

let paperZoom = 1;
function applyPaperZoom() {
  els.docPreview.style.zoom = String(paperZoom);
}
attachGestureZoom(
  document.querySelector('.paper-canvas'),
  () => paperZoom,
  (z) => { paperZoom = z; applyPaperZoom(); },
  0.5,
  2.5,
  false,
  false
);

document.getElementById('previewLockOverlay')?.addEventListener('click', () => {
  handleProtectedDownload('preview', () => {
    previewBypassed = true;
    render();
  });
});

const previewModal = document.getElementById('previewModal');
const previewModalTitle = document.getElementById('previewModalTitle');
const modalPreviewImg = document.getElementById('modalPreviewImg');
const modalPreviewPdf = document.getElementById('modalPreviewPdf');
const modalPreviewStage = document.getElementById('modalPreviewStage');

let imgZoom = 1;
function applyImgZoom() {
  if (!modalPreviewImg) return;
  if (imgZoom === 1) {
    modalPreviewImg.style.width = 'auto';
    modalPreviewImg.style.maxWidth = '100%';
    modalPreviewImg.style.maxHeight = '70vh';
    modalPreviewImg.style.margin = '0 auto';
    modalPreviewImg.style.display = 'block';
    delete modalPreviewImg.dataset.baseW;
    if (modalPreviewStage) modalPreviewStage.style.cursor = 'default';
  } else {
    if (!modalPreviewImg.dataset.baseW) {
      modalPreviewImg.dataset.baseW = String(modalPreviewImg.getBoundingClientRect().width || 500);
    }
    const baseW = Number(modalPreviewImg.dataset.baseW) || 500;
    modalPreviewImg.style.maxWidth = 'none';
    modalPreviewImg.style.maxHeight = 'none';
    modalPreviewImg.style.margin = '0 auto';
    modalPreviewImg.style.display = 'block';
    modalPreviewImg.style.width = `${Math.round(baseW * imgZoom)}px`;
    if (modalPreviewStage) modalPreviewStage.style.cursor = 'grab';
  }
}

attachGestureZoom(
  modalPreviewStage,
  () => imgZoom,
  (z) => { imgZoom = z; applyImgZoom(); },
  0.5,
  4.0,
  true,
  true
);

function openCurrentSlidePreview() {
  const current = state.targetImages[state.currentSlide];
  if (!current || !previewModal) return;
  imgZoom = 1;
  applyImgZoom();
  previewModalTitle.textContent = `${current.name} (Paper ${current.group || 1})`;
  const isPdf = current.type === 'pdf';
  modalPreviewImg.classList.toggle('hidden', isPdf);
  modalPreviewPdf.classList.toggle('hidden', !isPdf);
  if (isPdf) {
    modalPreviewPdf.src = current.dataUrl;
  } else {
    modalPreviewImg.src = current.dataUrl;
  }
  previewModal.classList.remove('hidden');
}

document.getElementById('previewSlideBtn')?.addEventListener('click', openCurrentSlidePreview);
els.sliderImg?.addEventListener('click', openCurrentSlidePreview);
document.getElementById('closePreviewModalBtn')?.addEventListener('click', () => {
  previewModal?.classList.add('hidden');
});
previewModal?.addEventListener('click', (e) => {
  if (e.target === previewModal) previewModal.classList.add('hidden');
});

// OTP Login & Sign Up Modal handlers (clearly distinct flows)
const loginModal = document.getElementById('loginModal');
const authNameInput = document.getElementById('authNameInput');
const authContactInput = document.getElementById('authContactInput');
const sendOtpBtn = document.getElementById('sendOtpBtn');
const otpVerifyBox = document.getElementById('otpVerifyBox');
const otpDemoHint = document.getElementById('otpDemoHint');
const otpCodeInput = document.getElementById('otpCodeInput');
const verifyOtpBtn = document.getElementById('verifyOtpBtn');
const authErrorMsg = document.getElementById('authErrorMsg');

function openAuthModal(mode = 'login') {
  const titleEl = loginModal?.querySelector('h2');
  const descEl = loginModal?.querySelector('.hint');
  if (mode === 'signup') {
    if (titleEl) titleEl.textContent = '✨ नया अकाउंट बनाएँ (Sign Up)';
    if (descEl) descEl.textContent = 'नया अकाउंट बनाने के लिए अपना नाम और फ़ोन नंबर या ईमेल डालकर OTP वेरीफाई करें:';
    authNameInput?.classList.remove('hidden');
  } else {
    if (titleEl) titleEl.textContent = '🔐 लॉगिन करें (Login via OTP)';
    if (descEl) descEl.textContent = 'अपने मौजूदा अकाउंट में लॉगिन करने के लिए फ़ोन नंबर या ईमेल पर OTP मंगाएँ:';
    authNameInput?.classList.add('hidden');
  }
  otpVerifyBox?.classList.add('hidden');
  authErrorMsg?.classList.add('hidden');
  loginModal?.classList.remove('hidden');
  (mode === 'signup' ? authNameInput : authContactInput)?.focus();
}

document.getElementById('userAuthBtn')?.addEventListener('click', () => openAuthModal('login'));
document.getElementById('signUpBtn')?.addEventListener('click', () => openAuthModal('signup'));

function rotateDataUrl90(dataUrl) {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      const c = document.createElement('canvas');
      c.width = img.naturalHeight;
      c.height = img.naturalWidth;
      const ctx = c.getContext('2d');
      ctx.translate(c.width / 2, c.height / 2);
      ctx.rotate(Math.PI / 2);
      ctx.drawImage(img, -img.naturalWidth / 2, -img.naturalHeight / 2);
      resolve(c.toDataURL('image/png'));
    };
    img.onerror = () => resolve(dataUrl);
    img.src = dataUrl;
  });
}

function compressDataUrl(dataUrl, quality = 0.65) {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      const c = document.createElement('canvas');
      c.width = img.naturalWidth;
      c.height = img.naturalHeight;
      c.getContext('2d').drawImage(img, 0, 0);
      resolve(c.toDataURL('image/jpeg', quality));
    };
    img.onerror = () => resolve(dataUrl);
    img.src = dataUrl;
  });
}

const TOOL_META = {
  merge: { title: '📄 Merge PDF', desc: 'कई PDF या फोटो फाइलों को क्रम से जोड़कर एक सिंगल डॉक्यूमेंट बनाएँ।', btn: '⚡ Merge Files Now' },
  split: { title: '✂ Split PDF', desc: 'अपनी PDF या फोटो बैच को अलग-अलग पेपर्स/पेजों में बाँटें।', btn: '⚡ Split Pages Now' },
  remove: { title: '🗑 Remove Pages', desc: 'अनचाहे पेज हटाकर बाकी डॉक्यूमेंट तैयार करें।', btn: '⚡ Remove Selected Pages' },
  extract: { title: '📑 Extract Pages', desc: 'जरूरी पेजों को अलग फाइल के रूप में निकालें।', btn: '⚡ Extract Pages' },
  autogroup: { title: '🤖 Auto-Split Papers', desc: 'फ़ाइल के सभी पेजों को अपने-आप अलग-अलग PDF में बाँटें।', btn: '⚡ Auto-Split Now' },
  organize: { title: '🗂 Organize PDF', desc: 'पेजों का नया क्रम तय करें (जैसे 3,1,2,4) और एक व्यवस्थित PDF बनाएँ।', btn: '⚡ Save Organized PDF' },
  upload: { title: '📷 Scan / Convert Tool', desc: 'अपनी Photo या PDF अपलोड करके तुरंत प्रोसेस करें।', btn: '⚡ Process File' },
  compress: { title: '🗜 Compress PDF', desc: 'क्वालिटी बनाए रखते हुए फाइल का साइज कम करें।', btn: '⚡ Compress Now' },
  repair: { title: '🛠 Repair PDF', desc: 'खराब या अधूरी फाइल को रिपेयर करके साफ आउटपुट बनाएँ।', btn: '⚡ Repair Now' },
  ocr: { title: '🔍 OCR / PDF to Word', desc: 'फोटो या PDF से टेक्स्ट पहचानकर एडिटेबल MS Word बनाएँ।', btn: '⚡ Run OCR & Generate' },
  pdfexport: { title: '📄 Convert to PDF', desc: 'अपलोड की गई फाइलों को प्रिंट-रेडी PDF में बदलें।', btn: '⚡ Convert to PDF' },
  tojpg: { title: '🖼 PDF to JPG', desc: 'पेजों को हाई-क्वालिटी JPG इमेज में बदलें।', btn: '⚡ Convert to JPG' },
  docxexport: { title: '📘 Convert from PDF', desc: 'PDF फाइलों को एडिटेबल डॉक्यूमेंट फॉर्मेट में बदलें।', btn: '⚡ Convert Now' },
  pdf2ppt: { title: '📙 PDF to POWERPOINT', desc: 'PDF के पेजों को स्लाइड्स (.ppt) में बदलें।', btn: '⚡ Convert to PowerPoint' },
  pdf2excel: { title: '📗 PDF to EXCEL', desc: 'PDF से टेक्स्ट और टेबल निकालकर Excel (.csv) बनाएँ।', btn: '⚡ Convert to Excel' },
  pdf2pdfa: { title: '📄 PDF to PDF/A', desc: 'लंबे समय तक सुरक्षित रखने के लिए PDF/A फॉर्मेट में बदलें।', btn: '⚡ Convert to PDF/A' },
  rotate: { title: '↻ Rotate PDF', desc: 'टेढ़े या उल्टे पेजों को 90° / 180° घुमाकर सीधा करें।', btn: '⚡ Rotate Pages' },
  pagenum: { title: '🔢 Add Page Numbers', desc: 'हर पेज के नीचे पेज नंबर जोड़ें।', btn: '⚡ Add Page Numbers' },
  watermark: { title: '💧 Add Watermark', desc: 'डॉक्यूमेंट पर अपना नाम या स्कूल का वॉटरमार्क लगाएँ।', btn: '⚡ Apply Watermark' },
  crop: { title: '✂ Crop PDF', desc: 'पेज के किनारे काटकर साफ-सुथरा बॉर्डर सेट करें।', btn: '⚡ Crop Pages' },
  unlock: { title: '🔓 Unlock PDF', desc: 'पासवर्ड हटाकर फाइल को अनलॉक करें।', btn: '⚡ Unlock Now' },
  protect: { title: '🔒 Protect PDF', desc: 'फाइल को पासवर्ड से सुरक्षित करें।', btn: '⚡ Protect with Password' },
};

const toolWorkspace = document.getElementById('toolWorkspace');
const mainWorkspace = document.getElementById('mainWorkspace');
const toolHeroTitle = document.getElementById('toolHeroTitle');
const toolHeroDesc = document.getElementById('toolHeroDesc');
const toolFileInput = document.getElementById('toolFileInput');
const toolPickBtn = document.getElementById('toolPickBtn');
const toolFileCount = document.getElementById('toolFileCount');
const toolFilesList = document.getElementById('toolFilesList');
const toolOptionsBox = document.getElementById('toolOptionsBox');
const toolRunBtn = document.getElementById('toolRunBtn');
const toolResultCard = document.getElementById('toolResultCard');
const toolResultContent = document.getElementById('toolResultContent');
const toolResultOverlay = document.getElementById('toolResultOverlay');
const toolDownloadBtn = document.getElementById('toolDownloadBtn');

let currentToolId = 'merge';
let toolFiles = [];
let toolResultUrl = null;
let toolResultFilename = 'output.html';
let toolReviewUnlocked = false;

function formatBytesLabel(bytes) {
  if (!bytes || bytes <= 0) return '';
  if (bytes >= 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  return `${Math.max(1, Math.round(bytes / 1024))} KB`;
}

function estimateDataUrlBytes(dataUrl) {
  const b64 = (dataUrl || '').split(',')[1] || '';
  return Math.round((b64.length * 3) / 4);
}

function renderToolWorkspace() {
  toolFileCount.textContent = `${toolFiles.length} ${toolFiles.length === 1 ? 'File' : 'Files'}`;
  toolRunBtn.disabled = toolFiles.length === 0;
  toolFilesList.innerHTML = '';
  toolFiles.forEach((f, idx) => {
    const sizeBytes = f.sizeBytes || estimateDataUrlBytes(f.dataUrl);
    const sizeStr = sizeBytes ? ` <small style="color:#64748b; font-weight:700;">(${formatBytesLabel(sizeBytes)})</small>` : '';
    const row = document.createElement('div');
    row.className = 'tool-file-row';
    row.innerHTML = `<span>${f.type === 'pdf' ? '📄' : '🖼'} ${f.name}${sizeStr}</span>`;
    const del = document.createElement('button');
    del.type = 'button';
    del.className = 'btn btn-sm btn-danger';
    del.textContent = '✕';
    del.onclick = () => {
      toolFiles.splice(idx, 1);
      renderToolWorkspace();
    };
    row.appendChild(del);
    toolFilesList.appendChild(row);
  });

  if (currentToolId === 'unlock') {
    const statusEl = document.getElementById('unlockLockStatus');
    const pwdWrap = document.getElementById('unlockPasswordWrap');
    if (toolFiles.length === 0) {
      if (statusEl) statusEl.textContent = 'PDF अपलोड करें — सिस्टम जांच करेगा कि फाइल लॉक है या नहीं।';
      pwdWrap?.classList.add('hidden');
    } else {
      if (statusEl) statusEl.textContent = '🔍 जांच हो रही है कि PDF लॉक है या नहीं...';
      fetch('/api/pdf-check-lock', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ files: [toolFiles[0]] }),
      })
        .then((r) => r.json())
        .then((d) => {
          if (!d.ok) return;
          if (d.isLocked) {
            if (statusEl) statusEl.innerHTML = '<strong style="color:#b45309;">🔒 यह PDF पासवर्ड से लॉक है। अनलॉक करने के लिए पासवर्ड डालें:</strong>';
            pwdWrap?.classList.remove('hidden');
          } else {
            if (statusEl) statusEl.innerHTML = '<strong style="color:#059669;">✓ File is Already Unlocked (इस PDF पर कोई पासवर्ड लॉक नहीं लगा है)</strong>';
            pwdWrap?.classList.add('hidden');
          }
        })
        .catch(() => {});
    }
  }
}

function openToolInterface(toolId, labelText) {
  currentToolId = toolId;
  if (window.location.hash !== `#tool=${encodeURIComponent(toolId)}`) {
    history.replaceState(null, '', `#tool=${encodeURIComponent(toolId)}`);
  }
  const meta = TOOL_META[toolId] || TOOL_META.upload;
  toolHeroTitle.textContent = labelText || meta.title;
  toolHeroDesc.textContent = meta.desc;
  toolRunBtn.textContent = meta.btn;
  toolFiles = [];
  toolResultUrl = null;
  toolReviewUnlocked = false;
  toolResultCard.classList.add('hidden');
  toolResultContent.classList.remove('blur-locked');
  toolResultOverlay.classList.add('hidden');

  // Tool-specific options
  toolOptionsBox.innerHTML = '';
  if (toolId === 'compress') {
    toolOptionsBox.innerHTML = `
      <div style="display:flex; gap:10px; flex-wrap:wrap; align-items:center;">
        <label>टारगेट साइज़ (Target Size):
          <input id="compressTargetSize" type="number" min="5" max="50000" placeholder="जैसे: 30" style="width:95px;padding:6px;border:1px solid var(--border);border-radius:6px;" />
        </label>
        <select id="compressTargetUnit" style="padding:6px;border:1px solid var(--border);border-radius:6px;">
          <option value="KB" selected>KB</option>
          <option value="MB">MB</option>
        </select>
        <label>लेवल:
          <select id="toolOptSelect" style="padding:6px;border:1px solid var(--border);border-radius:6px;">
            <option value="0.5">High Compression</option>
            <option value="0.7" selected>Balanced</option>
          </select>
        </label>
      </div>`;
  } else if (toolId === 'rotate') {
    toolOptionsBox.innerHTML = `<label>रोटेशन एंगल: <select id="toolOptSelect"><option value="90" selected>90° Clockwise</option><option value="180">180°</option><option value="270">270° (90° Left)</option></select></label>`;
  } else if (toolId === 'crop') {
    toolOptionsBox.innerHTML = `<label>बॉर्डर क्रॉप (Margin pt में): <input id="toolOptInput" type="number" min="10" max="140" value="36" style="width:90px;padding:6px;border:1px solid var(--border);border-radius:6px;" /></label>`;
  } else if (toolId === 'watermark') {
    toolOptionsBox.innerHTML = `<label>वॉटरमार्क टेक्स्ट: <input id="toolOptInput" type="text" value="CONFIDENTIAL" style="padding:6px;border:1px solid var(--border);border-radius:6px;" /></label>`;
  } else if (toolId === 'protect') {
    toolOptionsBox.innerHTML = `<label>पासवर्ड: <input id="toolOptInput" type="password" placeholder="पासवर्ड डालें" style="padding:6px;border:1px solid var(--border);border-radius:6px;" /></label>`;
  } else if (toolId === 'unlock') {
    toolOptionsBox.innerHTML = `
      <div id="unlockLockStatus" class="hint" style="margin-bottom:6px;">PDF अपलोड करें — सिस्टम जांच करेगा कि फाइल लॉक है या नहीं।</div>
      <div id="unlockPasswordWrap" class="hidden">
        <label>Enter Password: <input id="toolOptInput" type="password" placeholder="Enter Password" style="padding:6px;border:1px solid var(--border);border-radius:6px;" /></label>
      </div>`;
  } else if (toolId === 'split') {
    toolOptionsBox.innerHTML = `<label>हर कितने पेज पर बाँटें या रेंज डालें (जैसे 2 या 1-3,4-8): <input id="toolOptInput" type="text" value="2" style="padding:6px;border:1px solid var(--border);border-radius:6px;" /></label>`;
  } else if (toolId === 'remove') {
    toolOptionsBox.innerHTML = `<label>कौन-सा पेज हटाना है (जैसे 2 या 2-4): <input id="toolOptInput" type="text" value="2" style="padding:6px;border:1px solid var(--border);border-radius:6px;" /></label>`;
  } else if (toolId === 'extract') {
    toolOptionsBox.innerHTML = `<label>कौन-सा पेज निकालें (जैसे 2 या 1-3): <input id="toolOptInput" type="text" value="1" style="padding:6px;border:1px solid var(--border);border-radius:6px;" /></label>`;
  } else if (toolId === 'autogroup') {
    toolOptionsBox.innerHTML = `<label>ऑटो-स्प्लिट (खाली छोड़ें = 1-1 पेज, या संख्या लिखें): <input id="toolOptInput" type="text" placeholder="1" style="padding:6px;border:1px solid var(--border);border-radius:6px;" /></label>`;
  } else if (toolId === 'organize') {
    toolOptionsBox.innerHTML = `<label>नया पेज क्रम लिखें (जैसे 3,1,2,4 — खाली छोड़ने पर मूल क्रम रहेगा): <input id="toolOptInput" type="text" placeholder="जैसे: 2,1,3,4" style="padding:6px;border:1px solid var(--border);border-radius:6px;" /></label>`;
  }

  mainWorkspace.classList.add('hidden');
  toolWorkspace.classList.remove('hidden');
  renderToolWorkspace();
}

function goBackToMainWithSlide() {
  if (toolWorkspace.classList.contains('hidden')) return;
  if (window.location.hash) {
    history.replaceState(null, '', window.location.pathname);
  }
  toolWorkspace.classList.add('slide-exit-right');
  setTimeout(() => {
    toolWorkspace.classList.add('hidden');
    toolWorkspace.classList.remove('slide-exit-right');
    mainWorkspace.classList.remove('hidden');
    mainWorkspace.classList.add('slide-enter');
    setTimeout(() => mainWorkspace.classList.remove('slide-enter'), 240);
  }, 200);
}

// Swipe right to go back from Tool Workspace
let touchStartX = 0;
toolWorkspace?.addEventListener('touchstart', (e) => {
  touchStartX = e.changedTouches?.[0]?.screenX || 0;
}, { passive: true });
toolWorkspace?.addEventListener('touchend', (e) => {
  const diff = (e.changedTouches?.[0]?.screenX || 0) - touchStartX;
  if (diff > 90) {
    goBackToMainWithSlide();
  }
}, { passive: true });

document.getElementById('backToMainBtn')?.addEventListener('click', goBackToMainWithSlide);
document.querySelector('.brand')?.addEventListener('click', goBackToMainWithSlide);

toolPickBtn?.addEventListener('click', () => toolFileInput.click());
toolFileInput?.addEventListener('change', async (e) => {
  const picked = Array.from(e.target.files || []);
  if (!picked.length) return;
  toolFiles = [];
  for (const file of picked) {
    toolFiles.push({
      name: file.name,
      type: isPdfFile(file) ? 'pdf' : 'image',
      dataUrl: await fileToDataUrl(file),
    });
  }
  toolFileInput.value = '';
  renderToolWorkspace();
});

const toolProgressWrap = document.getElementById('toolProgressWrap');
const toolProgressBar = document.getElementById('toolProgressBar');
const toolProgressText = document.getElementById('toolProgressText');

function runProgressAnimation() {
  return new Promise((resolve) => {
    if (!toolProgressWrap || !toolProgressBar || !toolProgressText) {
      resolve();
      return;
    }
    toolProgressWrap.classList.remove('hidden');
    let pct = 0;
    const timer = setInterval(() => {
      pct = Math.min(100, pct + 14);
      toolProgressBar.style.width = `${pct}%`;
      toolProgressText.textContent = `${pct}%`;
      if (pct >= 100) {
        clearInterval(timer);
        setTimeout(() => {
          toolProgressWrap.classList.add('hidden');
          resolve();
        }, 180);
      }
    }, 65);
  });
}

function compressImageToTargetBytes(dataUrl, targetBytes) {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      let scale = 1;
      let bestUrl = dataUrl;
      let bestBytes = estimateDataUrlBytes(dataUrl);
      const canvas = document.createElement('canvas');
      const ctx = canvas.getContext('2d');

      for (let round = 0; round < 6; round++) {
        canvas.width = Math.max(40, Math.round(img.width * scale));
        canvas.height = Math.max(40, Math.round(img.height * scale));
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);

        let low = 0.08;
        let high = 0.94;
        for (let iter = 0; iter < 7; iter++) {
          const mid = (low + high) / 2;
          const candidate = canvas.toDataURL('image/jpeg', mid);
          const sz = estimateDataUrlBytes(candidate);
          bestUrl = candidate;
          bestBytes = sz;
          if (sz > targetBytes) {
            high = mid;
          } else {
            low = mid;
          }
        }
        if (bestBytes <= targetBytes * 1.08) break;
        scale *= 0.78;
      }
      resolve({ dataUrl: bestUrl, sizeBytes: bestBytes });
    };
    img.onerror = () => resolve({ dataUrl, sizeBytes: estimateDataUrlBytes(dataUrl) });
    img.src = dataUrl;
  });
}

async function ensurePdfJsLoaded() {
  if (window.pdfjsLib) return window.pdfjsLib;
  await new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js';
    s.onload = resolve;
    s.onerror = () => reject(new Error('PDF.js लोड नहीं हो सका। इंटरनेट कनेक्शन जांचें।'));
    document.head.appendChild(s);
  });
  window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  return window.pdfjsLib;
}

async function convertFilesToJpgList(files) {
  const outputs = [];
  for (const f of files) {
    if (f.type === 'pdf') {
      const pdfjs = await ensurePdfJsLoaded();
      const raw = atob(f.dataUrl.split(',')[1] || '');
      const u8 = new Uint8Array(raw.length);
      for (let i = 0; i < raw.length; i++) u8[i] = raw.charCodeAt(i);
      const pdf = await pdfjs.getDocument({ data: u8 }).promise;
      for (let p = 1; p <= pdf.numPages; p++) {
        const page = await pdf.getPage(p);
        const vp = page.getViewport({ scale: 2.0 });
        const canvas = document.createElement('canvas');
        canvas.width = vp.width;
        canvas.height = vp.height;
        await page.render({ canvasContext: canvas.getContext('2d'), viewport: vp }).promise;
        outputs.push({
          filename: `${f.name.replace(/\.pdf$/i, '')}-page-${p}.jpg`,
          dataUrl: canvas.toDataURL('image/jpeg', 0.92),
        });
      }
    } else {
      const jpgUrl = await compressDataUrl(f.dataUrl, 0.92);
      outputs.push({
        filename: `${f.name.replace(/\.[^.]+$/, '')}.jpg`,
        dataUrl: jpgUrl,
      });
    }
  }
  return outputs;
}

async function renderLinesToA4PngPages(lines) {
  const W = 1240;
  const H = 1754;
  const marginX = 84;
  const marginY = 96;
  const maxWidth = W - marginX * 2;
  const lineHeight = 38;
  const fontSpec = '24px "Nirmala UI", "Mangal", "Segoe UI", Arial, sans-serif';

  const measureCanvas = document.createElement('canvas');
  const mCtx = measureCanvas.getContext('2d');
  mCtx.font = fontSpec;

  const wrapped = [];
  for (const rawLine of (lines.length ? lines : ['(Empty Document)'])) {
    const words = String(rawLine).split(/\s+/);
    let cur = '';
    for (const w of words) {
      const test = cur ? `${cur} ${w}` : w;
      if (mCtx.measureText(test).width > maxWidth && cur) {
        wrapped.push(cur);
        cur = w;
      } else {
        cur = test;
      }
    }
    if (cur) wrapped.push(cur);
    wrapped.push(''); // paragraph spacing
  }

  const pageImages = [];
  const linesPerPage = Math.floor((H - marginY * 2) / lineHeight);
  for (let start = 0; start < wrapped.length; start += linesPerPage) {
    const slice = wrapped.slice(start, start + linesPerPage);
    const canvas = document.createElement('canvas');
    canvas.width = W;
    canvas.height = H;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, W, H);
    ctx.fillStyle = '#111827';
    ctx.font = fontSpec;
    ctx.textBaseline = 'top';
    slice.forEach((txt, idx) => {
      if (txt) ctx.fillText(txt, marginX, marginY + idx * lineHeight);
    });
    pageImages.push(canvas.toDataURL('image/png'));
  }
  return pageImages;
}

async function extractPdfTextLinesFallback(files) {
  const pagesOut = [];
  for (const f of files) {
    if (f.type === 'pdf') {
      try {
        const pdfjs = await ensurePdfJsLoaded();
        const raw = atob(f.dataUrl.split(',')[1] || '');
        const u8 = new Uint8Array(raw.length);
        for (let i = 0; i < raw.length; i++) u8[i] = raw.charCodeAt(i);
        const pdf = await pdfjs.getDocument({ data: u8 }).promise;
        for (let p = 1; p <= pdf.numPages; p++) {
          const page = await pdf.getPage(p);
          const tc = await page.getTextContent();
          const txt = tc.items.map((it) => it.str).join(' ').replace(/\s+/g, ' ').trim();
          pagesOut.push({ pageNum: pagesOut.length + 1, lines: txt ? [txt] : [`(Page ${p})`] });
        }
      } catch {
        pagesOut.push({ pageNum: pagesOut.length + 1, lines: [`File: ${f.name}`] });
      }
    } else {
      pagesOut.push({ pageNum: pagesOut.length + 1, lines: [`Image: ${f.name}`] });
    }
  }
  return pagesOut;
}

async function extractDocumentBlocksForTool(files) {
  try {
    const res = await fetch('/api/convert', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ language: 'auto', font: `${state.fontSize}pt`, pages: files }),
    });
    const data = await res.json();
    if (res.ok && data.ok && data.html) {
      const htmlClean = await resolveCroppedImages(data.html, files);
      const tempDiv = document.createElement('div');
      tempDiv.innerHTML = htmlClean;
      const blocks = Array.from(tempDiv.querySelectorAll('h1,h2,h3,p,li,tr')).map((el) => ({
        tag: el.tagName,
        text: (el.innerText || el.textContent || '').trim(),
      })).filter((b) => b.text);
      if (blocks.length) return { html: htmlClean, blocks };
    }
  } catch { /* fallback to pdf.js */ }

  const fbPages = await extractPdfTextLinesFallback(files);
  const blocks = fbPages.flatMap((p) => [
    { tag: 'H2', text: `Page ${p.pageNum}` },
    ...p.lines.map((l) => ({ tag: 'P', text: l })),
  ]);
  const html = blocks.map((b) => `<p>${b.text}</p>`).join('');
  return { html, blocks };
}

toolRunBtn?.addEventListener('click', async () => {
  if (toolFiles.length === 0) return;
  toolRunBtn.disabled = true;
  toolRunBtn.textContent = '⏳ प्रोसेस हो रहा है...';
  toolResultCard.classList.add('hidden');
  toolReviewUnlocked = false;
  await runProgressAnimation();

  try {
    let htmlOut = '';
    if (currentToolId === 'ocr' || currentToolId === 'docxexport') {
      const { html, blocks } = await extractDocumentBlocksForTool(toolFiles);
      const blob = createDocxBlob(blocks.length ? blocks : [{ tag: 'P', text: 'Paper2Work Document' }], state.fontFamily || 'Nirmala UI');
      toolResultUrl = URL.createObjectURL(blob);
      toolResultFilename = `Converted-Word.docx`;
      htmlOut = `<h4 style="text-align:center;">✓ MS Word (.docx) फाइल तैयार है (${blocks.length} सेक्शन)</h4><div style="max-height:200px;overflow:auto;font-size:12px;background:#fff;padding:10px;border-radius:8px;border:1px solid #e2e8f0;margin-top:8px;">${html}</div>`;
    } else if (currentToolId === 'pdf2ppt') {
      const { blocks } = await extractDocumentBlocksForTool(toolFiles);
      const slides = [];
      for (let i = 0; i < blocks.length; i += 4) {
        const chunk = blocks.slice(i, i + 4);
        slides.push({
          title: chunk[0]?.text?.slice(0, 80) || `Slide ${slides.length + 1}`,
          body: chunk.map((b) => b.text).join('\n\n'),
        });
      }
      const res = await fetch('/api/build-pptx', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ slides }),
      });
      const data = await res.json();
      if (!res.ok || !data.ok) throw new Error(data.error || 'PPTX generation failed');
      toolResultUrl = data.dataUrl;
      toolResultFilename = `Presentation-${data.slideCount}-Slides.pptx`;
      htmlOut = `<h4 style="text-align:center;">✓ असली Microsoft PowerPoint (.pptx — ${data.slideCount} स्लाइड्स) तैयार है (${toolResultFilename})</h4>`;
    } else if (currentToolId === 'pdf2excel') {
      const { blocks } = await extractDocumentBlocksForTool(toolFiles);
      const csvRows = blocks.map((b, idx) => {
        const cols = b.text.split(/\s{2,}|\t|\|/).map((c) => `"${c.trim().replace(/"/g, '""')}"`);
        return [`"${idx + 1}"`, ...cols].join(',');
      });
      const csvContent = '\uFEFF"Sr. No.","Column 1","Column 2","Column 3"\n' + csvRows.join('\n');
      const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
      toolResultUrl = URL.createObjectURL(blob);
      toolResultFilename = `Excel-Export-${blocks.length}-Rows.csv`;
      htmlOut = `<h4 style="text-align:center;">✓ Excel शीट (${blocks.length} पंक्तियाँ) तैयार है (${toolResultFilename})</h4>`;
    } else if (currentToolId === 'tojpg') {
      const jpgs = await convertFilesToJpgList(toolFiles);
      window.__splitParts = jpgs.map((j, idx) => ({ partNumber: idx + 1, filename: j.filename, dataUrl: j.dataUrl }));
      const listHtml = jpgs
        .map((j, i) => `<div class="tool-file-row" style="margin-bottom:8px; gap:8px;"><input type="text" class="split-part-name" data-idx="${i}" value="${j.filename}" style="flex:1; min-width:160px; padding:6px 10px; border:1px solid var(--border); border-radius:6px; font-size:13px;" /><button type="button" class="btn btn-success btn-download-now split-part-dl" data-idx="${i}">⬇ Download Now (JPG ${i + 1})</button></div>`)
        .join('');
      htmlOut = `<h4>✓ कुल ${jpgs.length} JPG इमेज तैयार हैं:</h4>${listHtml}`;
      toolResultUrl = jpgs[0]?.dataUrl || '';
      toolResultFilename = jpgs[0]?.filename || 'page-1.jpg';
    } else if (currentToolId === 'compress') {
      const targetVal = Number(document.getElementById('compressTargetSize')?.value || 0);
      const targetUnit = document.getElementById('compressTargetUnit')?.value || 'KB';
      const targetBytes = targetVal > 0 ? Math.round(targetVal * (targetUnit === 'MB' ? 1024 * 1024 : 1024)) : 0;
      const allImages = toolFiles.every((f) => f.type !== 'pdf');

      if (allImages) {
        const first = toolFiles[0];
        const origBytes = estimateDataUrlBytes(first.dataUrl);
        let outUrl = first.dataUrl;
        let outBytes = origBytes;
        if (targetBytes > 0) {
          const resComp = await compressImageToTargetBytes(first.dataUrl, targetBytes);
          outUrl = resComp.dataUrl;
          outBytes = resComp.sizeBytes;
        } else {
          const q = Number(document.getElementById('toolOptSelect')?.value || 0.7);
          outUrl = await compressDataUrl(first.dataUrl, q);
          outBytes = estimateDataUrlBytes(outUrl);
        }
        toolResultUrl = outUrl;
        toolResultFilename = `Compressed-${first.name.replace(/\.[^.]+$/, '')}.jpg`;
        htmlOut = `<h4 style="text-align:center;">✓ इमेज कम्प्रेस हो गई: ${formatBytesLabel(origBytes)} → <strong>${formatBytesLabel(outBytes)}</strong> (${toolResultFilename})</h4>`;
      } else {
        const res = await fetch('/api/pdf-edit', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ files: toolFiles, action: 'compress', options: { targetBytes } }),
        });
        const data = await res.json();
        if (!res.ok || !data.ok) throw new Error(data.error || 'Compress failed');
        toolResultUrl = data.dataUrl;
        toolResultFilename = `Compressed-${data.totalPages}-Pages.pdf`;
        htmlOut = `<h4 style="text-align:center;">✓ ${data.totalPages} पेजों की PDF कम्प्रेस तैयार है (${toolResultFilename} • ${data.sizeKb} KB)</h4>`;
      }
    } else if (['rotate', 'pagenum', 'watermark', 'crop', 'repair', 'unlock', 'protect', 'pdf2pdfa'].includes(currentToolId)) {
      const apiAction = currentToolId === 'pdf2pdfa' ? 'pdfa' : currentToolId;
      const wmText = (document.getElementById('toolOptInput')?.value || 'CONFIDENTIAL').trim() || 'CONFIDENTIAL';
      let watermarkPng = '';
      if (apiAction === 'watermark') {
        const c = document.createElement('canvas');
        c.width = 800;
        c.height = 1100;
        const ctx = c.getContext('2d');
        ctx.font = 'bold 34px "Nirmala UI", "Segoe UI", Arial, sans-serif';
        ctx.fillStyle = 'rgba(100, 116, 139, 0.28)';
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        const spots = [
          [220, 160], [580, 160],
          [400, 360],
          [200, 560], [600, 560],
          [400, 760],
          [220, 950], [580, 950],
        ];
        spots.forEach(([x, y]) => {
          ctx.save();
          ctx.translate(x, y);
          ctx.rotate(-Math.PI / 5);
          ctx.fillText(wmText, 0, 0, 300);
          ctx.restore();
        });
        watermarkPng = c.toDataURL('image/png');
      }
      const options = {
        angle: Number(document.getElementById('toolOptSelect')?.value || 90),
        text: wmText,
        watermarkPng,
        margin: Number(document.getElementById('toolOptInput')?.value || 36),
        password: document.getElementById('toolOptInput')?.value || '',
      };
      const res = await fetch('/api/pdf-edit', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ files: toolFiles, action: apiAction, options }),
      });
      const data = await res.json();
      if (!res.ok || !data.ok) throw new Error(data.error || 'PDF processing failed');
      toolResultUrl = data.dataUrl;
      toolResultFilename = currentToolId === 'pdf2pdfa' ? `PDFA-${data.totalPages}-Pages.pdf` : `${currentToolId}-${data.totalPages}-Pages.pdf`;
      htmlOut = `<h4 style="text-align:center;">✓ ${data.totalPages} पेजों की PDF तैयार है (${toolResultFilename} • ${data.sizeKb} KB)</h4>`;
    } else if (currentToolId === 'merge' || currentToolId === 'pdfexport' || currentToolId === 'upload') {
      const preparedFiles = [];
      for (const f of toolFiles) {
        const isImgOrPdf = f.type === 'pdf' || /^data:image\//i.test(f.dataUrl);
        if (isImgOrPdf) {
          preparedFiles.push(f);
        } else {
          const extRes = await fetch('/api/extract-doc-text', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ files: [f] }),
          });
          const extData = await extRes.json();
          const lines = extData?.extracted?.[0]?.lines || [`File: ${f.name}`];
          const pngPages = await renderLinesToA4PngPages(lines);
          pngPages.forEach((pngUrl, pIdx) => {
            preparedFiles.push({ name: `${f.name}-p${pIdx + 1}.png`, type: 'image', dataUrl: pngUrl });
          });
        }
      }
      const res = await fetch('/api/pdf-merge', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ files: preparedFiles }),
      });
      const data = await res.json();
      if (!res.ok || !data.ok) throw new Error(data.error || 'Merge failed');
      toolResultUrl = data.dataUrl;
      toolResultFilename = currentToolId === 'merge' ? `Merged-${data.totalPages}-Pages.pdf` : `Converted-${data.totalPages}-Pages.pdf`;
      htmlOut = `<h4 style="text-align:center;">✓ ${data.totalPages} पेजों की एक रियल PDF तैयार है (${toolResultFilename})</h4>`;
    } else if (currentToolId === 'organize') {
      const rawOrder = (document.getElementById('toolOptInput')?.value || '').trim();
      const order = rawOrder
        ? rawOrder.split(',').map((n) => parseInt(n.trim(), 10)).filter((n) => !Number.isNaN(n) && n >= 1)
        : null;
      const res = await fetch('/api/pdf-reorder', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ files: toolFiles, order }),
      });
      const data = await res.json();
      if (!res.ok || !data.ok) throw new Error(data.error || 'Organize failed');
      toolResultUrl = data.dataUrl;
      toolResultFilename = `Organized-${data.totalPages}-Pages.pdf`;
      htmlOut = `<h4 style="text-align:center;">✓ ${data.totalPages} पेजों की व्यवस्थित (Organized) PDF तैयार है (${toolResultFilename})</h4>`;
    } else if (currentToolId === 'remove') {
      const spec = document.getElementById('toolOptInput')?.value || '';
      const res = await fetch('/api/pdf-split', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ files: toolFiles, mode: 'remove', spec }),
      });
      const data = await res.json();
      if (!res.ok || !data.ok) throw new Error(data.error || 'Remove failed');
      const part = data.parts[0];
      toolResultUrl = part?.dataUrl || '';
      toolResultFilename = `Removed-Page-${spec || 'selected'}.pdf`;
      htmlOut = `<h4 style="text-align:center;">✓ पेज "${spec}" हटा दिए गए — बाकी ${part?.pageCount || 0} पेजों की PDF तैयार है (${toolResultFilename})</h4>`;
    } else if (currentToolId === 'extract') {
      const spec = document.getElementById('toolOptInput')?.value || '1';
      const res = await fetch('/api/pdf-split', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ files: toolFiles, mode: 'extract', spec }),
      });
      const data = await res.json();
      if (!res.ok || !data.ok) throw new Error(data.error || 'Extract failed');
      const part = data.parts[0];
      toolResultUrl = part?.dataUrl || '';
      toolResultFilename = `Extracted-Pages-${spec || '1'}.pdf`;
      htmlOut = `<h4 style="text-align:center;">✓ पेज "${spec}" अलग (Extract) कर लिए गए — कुल ${part?.pageCount || 0} पेज की PDF तैयार है (${toolResultFilename})</h4>`;
    } else if (currentToolId === 'split' || currentToolId === 'autogroup') {
      const spec = document.getElementById('toolOptInput')?.value || '';
      const res = await fetch('/api/pdf-split', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ files: toolFiles, mode: currentToolId, spec }),
      });
      const data = await res.json();
      if (!res.ok || !data.ok) throw new Error(data.error || 'Split failed');
      window.__splitParts = data.parts;
      const partsHtml = data.parts
        .map((p, i) => `<div class="tool-file-row" style="margin-bottom:8px; gap:8px;"><input type="text" class="split-part-name" data-idx="${i}" value="${p.filename}" style="flex:1; min-width:160px; padding:6px 10px; border:1px solid var(--border); border-radius:6px; font-size:13px;" /><button type="button" class="btn btn-success btn-download-now split-part-dl" data-idx="${i}">⬇ Download Now (Part ${p.partNumber})</button></div>`)
        .join('');
      htmlOut = `<h4>✂ कुल ${data.totalPages} पेजों से ${data.parts.length} अलग-अलग PDF हिस्से तैयार हैं:</h4>${partsHtml}`;
      toolResultUrl = data.parts[0]?.dataUrl || '';
      toolResultFilename = data.parts[0]?.filename || 'Part-1.pdf';
    }

    toolResultContent.innerHTML = htmlOut;
    const renameInput = document.getElementById('toolRenameInput');
    const extBadge = document.getElementById('toolExtBadge');
    const extMatch = toolResultFilename.match(/\.[^.]+$/);
    const extStr = extMatch ? extMatch[0] : '.pdf';
    if (renameInput) renameInput.value = toolResultFilename.replace(/\.[^.]+$/, '');
    if (extBadge) extBadge.textContent = extStr;
    toolResultContent.querySelectorAll('.split-part-dl').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.dataset.idx);
        const part = (window.__splitParts || [])[idx];
        if (!part) return;
        const customInput = toolResultContent.querySelector(`.split-part-name[data-idx="${idx}"]`);
        const rawName = (customInput?.value || part.filename).trim();
        const extMatch = part.filename.match(/\.[^.]+$/);
        const finalName = extMatch && !rawName.includes('.') ? `${rawName}${extMatch[0]}` : rawName;
        handleProtectedDownload(`split-part-${idx}`, () => {
          const a = document.createElement('a');
          a.href = part.dataUrl;
          a.download = finalName || part.filename;
          a.click();
        });
      });
    });
    toolResultContent.classList.remove('blur-locked');
    toolResultOverlay.classList.add('hidden');
    const singleWrap = document.getElementById('toolSingleDownloadWrap');
    const resultStage = document.querySelector('.tool-result-stage');
    const multiCount = toolResultContent.querySelectorAll('.split-part-dl').length;
    if (resultStage) {
      resultStage.classList.toggle('is-multi', multiCount > 0);
    }
    if (singleWrap) {
      singleWrap.classList.toggle('hidden', multiCount > 0);
    }
    toolResultCard.classList.remove('hidden');
  } catch (err) {
    toolResultContent.innerHTML = `<p style="color:#dc2626;font-weight:700;">❌ त्रुटि: ${err.message}</p>`;
    toolResultCard.classList.remove('hidden');
  } finally {
    const meta = TOOL_META[currentToolId] || TOOL_META.upload;
    toolRunBtn.disabled = false;
    toolRunBtn.textContent = meta.btn;
  }
});

function triggerToolDownload() {
  if (!toolResultUrl) return;
  const renameInput = document.getElementById('toolRenameInput');
  const extMatch = toolResultFilename.match(/\.[^.]+$/);
  const extStr = extMatch ? extMatch[0] : '.pdf';
  const baseName = (renameInput?.value || toolResultFilename.replace(/\.[^.]+$/, '')).trim().replace(/\.[^.]+$/, '');
  const finalName = `${baseName || 'output'}${extStr}`;
  const a = document.createElement('a');
  a.href = toolResultUrl;
  a.download = finalName;
  a.click();
}

toolResultOverlay?.addEventListener('click', () => {
  handleProtectedDownload('tool-review', () => {
    toolReviewUnlocked = true;
    toolResultContent.classList.remove('blur-locked');
    toolResultOverlay.classList.add('hidden');
  });
});

toolDownloadBtn?.addEventListener('click', () => {
  handleProtectedDownload('tool-download', triggerToolDownload);
});

// Drag-and-drop support across both Main Workspace & Tool Workspace
['dragover', 'drop'].forEach((evt) => {
  window.addEventListener(evt, (e) => e.preventDefault());
});

document.querySelector('.tool-upload-card')?.addEventListener('drop', async (e) => {
  e.preventDefault();
  const dropped = Array.from(e.dataTransfer?.files || []);
  if (!dropped.length) return;
  toolFiles = [];
  for (const file of dropped) {
    toolFiles.push({
      name: file.name,
      type: isPdfFile(file) ? 'pdf' : 'image',
      dataUrl: await fileToDataUrl(file),
    });
  }
  renderToolWorkspace();
});

document.querySelector('.left-panel')?.addEventListener('drop', async (e) => {
  e.preventDefault();
  const files = Array.from(e.dataTransfer?.files || []);
  if (!files.length) return;
  const lastGroup = state.targetImages.length ? state.targetImages[state.targetImages.length - 1].group || 1 : 1;
  for (const file of files) {
    state.targetImages.push({
      id: crypto.randomUUID(),
      name: file.name,
      type: isPdfFile(file) ? 'pdf' : 'image',
      dataUrl: await fileToDataUrl(file),
      group: lastGroup,
    });
  }
  render();
  saveState();
});

document.querySelectorAll('.nav-dropdown').forEach((dd) => {
  dd.addEventListener('mouseleave', () => dd.classList.remove('force-closed'));
});

document.querySelectorAll('[data-tool]').forEach((btn) => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.nav-dropdown').forEach((dd) => dd.classList.add('force-closed'));
    btn.blur();
    const tool = btn.dataset.tool;
    openToolInterface(tool, btn.textContent.trim());
  });
});
document.getElementById('closeLoginModalBtn')?.addEventListener('click', () => {
  state.pendingDownload = null;
  loginModal?.classList.add('hidden');
});

sendOtpBtn?.addEventListener('click', async () => {
  const contact = (authContactInput?.value || '').trim();
  if (!contact || (contact.length < 6)) {
    authErrorMsg.textContent = 'कृपया सही फ़ोन नंबर या ईमेल आईडी डालें।';
    authErrorMsg.classList.remove('hidden');
    return;
  }
  authErrorMsg.classList.add('hidden');
  sendOtpBtn.disabled = true;
  sendOtpBtn.textContent = '⏳ OTP भेजा जा रहा है...';
  try {
    const res = await fetch('/api/send-otp', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ contact }),
    });
    const data = await res.json();
    if (!res.ok || !data.ok) throw new Error(data.error || 'OTP भेजने में त्रुटि');
    otpVerifyBox?.classList.remove('hidden');
    otpDemoHint.textContent = `✓ OTP भेजा गया (टेस्ट कोड: ${data.demoOtp})`;
    otpCodeInput?.focus();
  } catch (err) {
    authErrorMsg.textContent = err.message;
    authErrorMsg.classList.remove('hidden');
  }
  sendOtpBtn.disabled = false;
  sendOtpBtn.textContent = '📩 OTP भेजें (Send OTP)';
});

verifyOtpBtn?.addEventListener('click', async () => {
  const contact = (authContactInput?.value || '').trim();
  const otp = (otpCodeInput?.value || '').trim();
  try {
    const res = await fetch('/api/verify-otp', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ contact, otp }),
    });
    const data = await res.json();
    if (!res.ok || !data.ok) throw new Error(data.error || 'गलत OTP');
    state.userId = data.userId;
    authErrorMsg.classList.add('hidden');
    loginModal?.classList.add('hidden');
    render();
    saveState();
    // After OTP verified, automatically open ₹9 / ₹19 Premium modal if user came from Preview/Download
    if (state.pendingDownload && !state.isSubscribed) {
      document.getElementById('paywallBanner')?.classList.remove('hidden');
      els.planModal.classList.remove('hidden');
    }
  } catch (err) {
    authErrorMsg.textContent = err.message;
    authErrorMsg.classList.remove('hidden');
  }
});

// Modal controls
els.planBtn.addEventListener('click', () => els.planModal.classList.remove('hidden'));
els.closeModalBtn.addEventListener('click', () => {
  state.pendingDownload = null;
  document.getElementById('paywallBanner')?.classList.add('hidden');
  qrPaymentSection?.classList.add('hidden');
  els.planModal.classList.add('hidden');
});

let selectedCheckoutPlan = '30';
const qrPaymentSection = document.getElementById('qrPaymentSection');
const qrPlanTitle = document.getElementById('qrPlanTitle');
const generateQrBtn = document.getElementById('generateQrBtn');
const qrDisplayBox = document.getElementById('qrDisplayBox');
const qrCodeImg = document.getElementById('qrCodeImg');
const qrUpiText = document.getElementById('qrUpiText');
const utrInput = document.getElementById('utrInput');
const verifyPayBtn = document.getElementById('verifyPayBtn');
const qrVerifyMsg = document.getElementById('qrVerifyMsg');

async function generateAndShowQr() {
  let upiId = 'yourname@upi';
  let payeeName = 'Paper2Work';
  try {
    const res = await fetch('/api/upi-config');
    if (res.ok) {
      const cfg = await res.json();
      upiId = cfg.upiId || upiId;
      payeeName = cfg.payeeName || payeeName;
    }
  } catch {}
  const upiUri = `upi://pay?pa=${encodeURIComponent(upiId)}&pn=${encodeURIComponent(payeeName)}&am=${selectedCheckoutPlan}&cu=INR&tn=${encodeURIComponent(`Plan-${selectedCheckoutPlan}`)}`;
  qrCodeImg.src = `https://api.qrserver.com/v1/create-qr-code/?size=200x200&data=${encodeURIComponent(upiUri)}`;
  qrUpiText.textContent = `UPI ID: ${upiId} · राशि: ₹${selectedCheckoutPlan} (GPay / PhonePe / Paytm से स्कैन करें)`;
  qrDisplayBox?.classList.remove('hidden');
}

document.querySelectorAll('.select-plan-btn').forEach((btn) => {
  btn.addEventListener('click', async () => {
    selectedCheckoutPlan = btn.dataset.plan || '30';
    document.querySelectorAll('.plan-card').forEach((c) => {
      c.classList.toggle('active-plan', c.dataset.plan === selectedCheckoutPlan);
    });
    qrPlanTitle.textContent = `₹${selectedCheckoutPlan} प्लान — UPI QR से पेमेंट करें`;
    qrPaymentSection?.classList.remove('hidden');
    qrVerifyMsg?.classList.add('hidden');
    await generateAndShowQr();
    qrPaymentSection?.scrollIntoView({ behavior: 'smooth', block: 'center' });
  });
});

generateQrBtn?.addEventListener('click', async () => {
  await generateAndShowQr();
  qrDisplayBox?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
});

verifyPayBtn?.addEventListener('click', async () => {
  const utr = (utrInput?.value || '').trim();
  if (!/^\d{12}$/.test(utr)) {
    qrVerifyMsg.textContent = 'कृपया पेमेंट के बाद 12 अंकों का सही UPI UTR / Ref नंबर डालें (बिना पेमेंट डाउनलोड नहीं होगा)।';
    qrVerifyMsg.style.color = '#dc2626';
    qrVerifyMsg.classList.remove('hidden');
    return;
  }
  try {
    await fetch('/api/verify-payment', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        userId: state.userId || 'guest',
        plan: selectedCheckoutPlan,
        utr,
      }),
    });
  } catch {}
  state.plan = selectedCheckoutPlan;
  state.isSubscribed = true;
  state.verifiedUtr = utr;
  document.getElementById('paywallBanner')?.classList.add('hidden');
  qrPaymentSection?.classList.add('hidden');
  // Globally unlock Tool Workspace preview as well
  toolResultContent?.classList.remove('blur-locked');
  toolResultOverlay?.classList.add('hidden');
  render();
  saveState();
  if (state.pendingDownload) {
    const pending = state.pendingDownload;
    const fn = pendingDownloadFn;
    state.pendingDownload = null;
    pendingDownloadFn = null;
    els.planModal.classList.add('hidden');
    if (fn) fn();
    else if (pending === 'pdf') executePdfDownload();
    else if (pending === 'docx') executeDocxDownload();
    else if (pending === 'tool-download') triggerToolDownload();
  } else {
    els.planModal.classList.add('hidden');
  }
});

let deviceSeq = 2;
els.addDeviceBtn?.addEventListener('click', () => {
  let evictedName = null;
  if (state.devices.length >= 1) {
    const removed = state.devices.shift();
    evictedName = removed?.name;
  }
  state.devices.push({
    id: `dev-${Date.now()}`,
    name: `Device #${deviceSeq++} (Active)`,
    lastSeen: 'Active now',
  });
  if (evictedName) {
    els.deviceError.textContent = `✓ नए डिवाइस से लॉगिन हुआ — पुराना डिवाइस "${evictedName}" अपने-आप लॉगआउट हो गया (1/1 सक्रिय)।`;
    els.deviceError.classList.remove('hidden');
  } else {
    els.deviceError.classList.add('hidden');
  }
  render();
  saveState();
});

let currentUiLang = localStorage.getItem('paper2word_ui_lang') === 'en' ? 'en' : 'hi';

function applyUiLanguage(lang) {
  currentUiLang = lang === 'en' ? 'en' : 'hi';
  localStorage.setItem('paper2word_ui_lang', currentUiLang);
  if (els.uiLangSelect) els.uiLangSelect.value = currentUiLang;
  document.documentElement.lang = currentUiLang;

  const isEn = currentUiLang === 'en';
  const setText = (sel, hi, en) => {
    const el = typeof sel === 'string' ? document.querySelector(sel) : sel;
    if (el) el.textContent = isEn ? en : hi;
  };
  const setHtml = (sel, hi, en) => {
    const el = typeof sel === 'string' ? document.querySelector(sel) : sel;
    if (el) el.innerHTML = isEn ? en : hi;
  };

  // Topbar
  setSyncStatus();
  setText('#userAuthText', 'लॉगिन', 'Login');
  setText('#signUpBtn', 'साइन अप', 'Sign Up');

  // Tool workspace
  setText('#backToMainBtn', '← मुख्य पेज पर जाएँ', '← Back to Paper2Work');
  setText('#toolHeroDesc', 'अपनी Photo या PDF फाइलें अपलोड करें और तुरंत प्रोसेस करें।', 'Upload your Photo or PDF files and process them instantly.');
  setText('#toolPickBtn', '+ Photo / PDF अपलोड करें', '+ Upload Photo / PDF');
  setText('#toolRunBtn', '⚡ प्रोसेस करें (Process File)', '⚡ Process File');
  setText('#toolProgressWrap span:first-child', 'प्रोसेसिंग हो रही है...', 'Processing...');
  setText('#toolResultTitle', 'परिणाम प्रीव्यू (Review)', 'Result Preview (Review)');
  setText('#toolDownloadBtn', '⬇ Download Now', '⬇ Download Now');
  const toolRenameInput = document.getElementById('toolRenameInput');
  if (toolRenameInput) toolRenameInput.placeholder = isEn ? 'Rename output file...' : 'फ़ाइल का नाम बदलें...';
  setText('#toolResultOverlay h3', '👁 प्रीव्यू (लॉक्ड)', '👁 Review (Locked)');
  setText('#toolResultOverlay p', 'रिजल्ट प्रीव्यू देखने और डाउनलोड करने के लिए ₹30 या ₹50 का प्लान चुनें।', 'Choose a ₹30, ₹50, or ₹499 plan to view the result preview and download.');
  setText('#toolResultOverlay button', '🔓 Preview / Unlock करें', '🔓 Preview / Unlock');

  // Main workspace - Left Panel
  setText('.left-panel .card:first-child h2', '1. टारगेट फाइलें बैच (Photo + PDF)', '1. Target Files Batch (Photo + PDF)');
  setText('#targetPickBtn', '+ फोटो / PDF जोड़ें', '+ Add Photo / PDF');
  setText('#autoGroupBtn', '🤖 ऑटो-ग्रुप', '🤖 Auto-Group');
  setText('#previewSlideBtn', '🔍 प्रीव्यू', '🔍 Preview');
  setText('#deleteSlideBtn', '🗑 हटाएँ', '🗑 Delete');
  setText('#splitHereBtn', '✂ यहाँ से नया पेपर', '✂ New Paper Here');
  setText('#sliderEmpty', 'अभी कोई टारगेट इमेज नहीं है। ऊपर से 1 या अधिक फोटोस जोड़ें।', 'No target images yet. Add 1 or more photos from above.');

  setText('.left-panel .card:nth-child(2) h2', '2. भाषा, फॉन्ट और कन्वर्जन', '2. Language, Font & Conversion');
  const fields = document.querySelectorAll('.controls-grid .field > span');
  if (fields[0]) fields[0].textContent = isEn ? 'Output Language' : 'आउटपुट भाषा (Language)';
  if (fields[1]) fields[1].textContent = isEn ? 'MS Word Font' : 'MS Word फॉन्ट (Font)';
  if (fields[2]) fields[2].textContent = isEn ? 'Font Size & Style' : 'फॉन्ट साइज और स्टाइल';
  setText('#convertBtn', '⚡ MS Word में बदलें (Convert to Word)', '⚡ Convert to MS Word');
  setText('#convertHint', 'कन्वर्ट करने के लिए कम से कम 1 टारगेट इमेज डालें।', 'Add at least 1 target image to convert.');

  // Right Panel
  setText('.toolbar-title', 'लाइव डॉक्यूमेंट प्रीव्यू (Live Word Preview)', 'Live Document Preview (MS Word)');
  setText('#downloadPdfBtn', '🖨 Download PDF Now', '🖨 Download PDF Now');
  setText('#downloadDocxBtn', '⬇ Download .DOCX Now', '⬇ Download .DOCX Now');
  setText('.placeholder-doc h3', 'लाइव MS Word प्रीव्यू यहाँ दिखेगा', 'Live MS Word Preview Will Appear Here');
  setHtml('.placeholder-doc p:nth-of-type(1)',
    'बाईं तरफ से कागज़ की फोटोस अपलोड करें, भाषा और फॉन्ट चुनें, और <strong>"MS Word में बदलें"</strong> पर क्लिक करें।',
    'Upload paper photos on the left, choose language and font, and click <strong>"Convert to MS Word"</strong>.');
  setHtml('.placeholder-doc p:nth-of-type(2)',
    'कन्वर्जन के बाद आप यहाँ सीधे टेक्स्ट एडिट कर सकते हैं और <code>.docx</code> फाइल डाउनलोड कर सकते हैं।',
    'After conversion, you can edit text directly here and download the <code>.docx</code> file.');
  setText('#previewLockOverlay h3', '👁 प्रीव्यू (लॉक्ड)', '👁 Preview (Locked)');
  setText('#previewLockOverlay p', 'साफ पेपर देखने और डाउनलोड करने के लिए ₹30 या ₹50 का प्लान चुनें।', 'Choose a ₹30, ₹50, or ₹499 plan to view the full paper and download.');
  setText('#unlockPreviewBtn', '🔓 Preview / Unlock करें', '🔓 Preview / Unlock');

  // Preview Modal
  setText('#previewModalTitle', 'फाइल प्रीव्यू', 'File Preview');
  setText('#closePreviewModalBtn', '✕ बंद करें', '✕ Close');

  // Login Modal
  setText('#loginModal h2', '🔐 लॉगिन करें (फ़ोन नंबर या ईमेल)', '🔐 Login (Phone Number or Email)');
  setText('#loginModal > .modal > p.hint',
    'पेपर प्रीव्यू और ₹30 / ₹50 / ₹499 प्लान से जुड़ने के लिए अपना फ़ोन नंबर या ईमेल वेरीफाई करें:',
    'Verify your phone number or email to unlock paper preview and ₹30 / ₹50 / ₹499 plans:');
  const authName = document.getElementById('authNameInput');
  if (authName) authName.placeholder = isEn ? 'Your Full Name (for Sign Up)' : 'आपका पूरा नाम (Sign Up के लिए)';
  const authContact = document.getElementById('authContactInput');
  if (authContact) authContact.placeholder = isEn ? 'Enter Phone Number (e.g. 9876543210) or Email' : 'फ़ोन नंबर (जैसे 9876543210) या ईमेल लिखें';
  setText('#sendOtpBtn', '📩 OTP भेजें (Send OTP)', '📩 Send OTP');
  const otpInput = document.getElementById('otpCodeInput');
  if (otpInput) otpInput.placeholder = isEn ? 'Enter 6-digit OTP' : '6-अंक का OTP डालें';
  setText('#verifyOtpBtn', '✓ OTP वेरीफाई करें और आगे बढ़ें', '✓ Verify OTP & Continue');

  // Plan Modal
  setText('#planModal h2', 'प्रीमियम सब्सक्रिप्शन प्लान', 'Premium Subscription Plans');
  setText('#paywallBanner', '🔒 फ़ाइल डाउनलोड करने के लिए अपना पसंदीदा प्लान चुनें:', '🔒 Choose your preferred plan to download the file:');
  const planCards = document.querySelectorAll('#planModal .plan-card');
  if (planCards[0]) {
    setHtml(planCards[0].querySelector('.plan-price'), '₹30<span>/माह</span>', '₹30<span>/month</span>');
    setHtml(planCards[0].querySelector('ul'),
      '<li>✓ 100 पेज/माह OCR</li><li>✓ हिंदी व अंग्रेज़ी MS Word</li><li>✓ PDF एक्सपोर्ट</li>',
      '<li>✓ 100 Pages/month OCR</li><li>✓ Hindi & English MS Word</li><li>✓ PDF Export</li>');
  }
  if (planCards[1]) {
    setHtml(planCards[1].querySelector('.plan-price'), '₹50<span>/माह</span>', '₹50<span>/month</span>');
    setHtml(planCards[1].querySelector('ul'),
      '<li>✓ अनलिमिटेड बैच कन्वर्जन</li><li>✓ सभी PDF टूल्स अनलॉक</li><li>✓ Word, PDF व JPG एक्सपोर्ट</li>',
      '<li>✓ Unlimited Batch Conversion</li><li>✓ All PDF Tools Unlocked</li><li>✓ Word, PDF & JPG Export</li>');
  }
  if (planCards[2]) {
    setHtml(planCards[2].querySelector('.plan-price'), '₹499<span>/साल</span>', '₹499<span>/year</span>');
    setHtml(planCards[2].querySelector('ul'),
      '<li>✓ पूरे 12 महीने अनलिमिटेड</li><li>✓ सभी PDF व AI टूल्स</li><li>✓ ₹101 की सीधी बचत</li>',
      '<li>✓ Full 12 Months Unlimited</li><li>✓ All PDF & AI Tools</li><li>✓ Direct Savings of ₹101</li>');
  }
  document.querySelectorAll('.select-plan-btn').forEach((btn) => {
    btn.textContent = isEn ? 'Choose Plan' : 'प्लान चुनें';
  });
  if (utrInput) utrInput.placeholder = isEn ? 'Enter 12-digit UTR number after payment' : 'पेमेंट के बाद 12-अंक का UTR नंबर डालें';
  setText('#verifyPayBtn', '✓ पेमेंट कन्फर्म करें', '✓ Confirm Payment');
}

els.uiLangSelect?.addEventListener('change', (e) => {
  applyUiLanguage(e.target.value);
});

window.addEventListener('online', () => setSyncStatus('synced'));
window.addEventListener('offline', () => setSyncStatus('synced'));

(async function init() {
  await loadState();
  render();
  applyUiLanguage(currentUiLang);
  const m = /^#tool=([^&]+)/.exec(window.location.hash || '');
  if (m) {
    openToolInterface(decodeURIComponent(m[1]));
  }
})();
