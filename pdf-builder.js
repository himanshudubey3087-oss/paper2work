// Pure-JS PDF 1.4 builder that embeds JPEG images as real A4 PDF pages (zero dependencies)
function dataUrlToJpegBytes(dataUrl) {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      const c = document.createElement('canvas');
      c.width = img.naturalWidth || 800;
      c.height = img.naturalHeight || 1000;
      const ctx = c.getContext('2d');
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, c.width, c.height);
      ctx.drawImage(img, 0, 0);
      const jpgUrl = c.toDataURL('image/jpeg', 0.9);
      const b64 = jpgUrl.split(',')[1];
      const bin = atob(b64);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      resolve({ bytes, width: c.width, height: c.height });
    };
    img.onerror = () => resolve(null);
    img.src = dataUrl;
  });
}

export async function createPdfBlobFromImages(dataUrls) {
  const images = [];
  for (const url of dataUrls) {
    const item = await dataUrlToJpegBytes(url);
    if (item) images.push(item);
  }
  if (images.length === 0) {
    return new Blob(['%PDF-1.4\n%%EOF'], { type: 'application/pdf' });
  }

  const enc = new TextEncoder();
  const chunks = [];
  const offsets = [0];
  let pos = 0;

  const pushStr = (s) => {
    const b = enc.encode(s);
    chunks.push(b);
    pos += b.length;
  };
  const pushBytes = (b) => {
    chunks.push(b);
    pos += b.length;
  };
  const startObj = (id) => {
    offsets[id] = pos;
    pushStr(`${id} 0 obj\n`);
  };

  pushStr('%PDF-1.4\n');

  const pageIds = [];
  let nextId = 3; // 1 = Catalog, 2 = Pages

  // Pre-calculate object IDs: each page uses 3 objects (Page, Contents, Image)
  const pageEntries = images.map((img) => {
    const pageId = nextId++;
    const contentId = nextId++;
    const imgId = nextId++;
    pageIds.push(pageId);
    return { img, pageId, contentId, imgId };
  });

  startObj(1);
  pushStr(`<< /Type /Catalog /Pages 2 0 R >>\nendobj\n`);

  startObj(2);
  pushStr(`<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pageIds.length} >>\nendobj\n`);

  const pageW = 595.28; // A4 width in pt
  const pageH = 841.89; // A4 height in pt
  const margin = 28;

  for (const { img, pageId, contentId, imgId } of pageEntries) {
    const maxW = pageW - margin * 2;
    const maxH = pageH - margin * 2;
    const scale = Math.min(maxW / img.width, maxH / img.height);
    const drawW = (img.width * scale).toFixed(2);
    const drawH = (img.height * scale).toFixed(2);
    const x = ((pageW - Number(drawW)) / 2).toFixed(2);
    const y = ((pageH - Number(drawH)) / 2).toFixed(2);

    const streamStr = `q\n${drawW} 0 0 ${drawH} ${x} ${y} cm\n/Im0 Do\nQ\n`;

    startObj(pageId);
    pushStr(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pageW} ${pageH}] /Resources << /XObject << /Im0 ${imgId} 0 R >> >> /Contents ${contentId} 0 R >>\nendobj\n`);

    startObj(contentId);
    pushStr(`<< /Length ${streamStr.length} >>\nstream\n${streamStr}endstream\nendobj\n`);

    startObj(imgId);
    pushStr(`<< /Type /XObject /Subtype /Image /Width ${img.width} /Height ${img.height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${img.bytes.length} >>\nstream\n`);
    pushBytes(img.bytes);
    pushStr(`\nendstream\nendobj\n`);
  }

  const xrefPos = pos;
  const totalObjs = nextId;
  pushStr(`xref\n0 ${totalObjs}\n0000000000 65535 f \n`);
  for (let id = 1; id < totalObjs; id++) {
    pushStr(`${String(offsets[id]).padStart(10, '0')} 00000 n \n`);
  }
  pushStr(`trailer\n<< /Size ${totalObjs} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF`);

  return new Blob(chunks, { type: 'application/pdf' });
}
