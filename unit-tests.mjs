import test from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import { createDocxBlob, escapeXml, buildZip } from './docx-builder.js';
import { createPptxBlob } from './pptx-builder.js';
import { createPdfBlobFromImages } from './pdf-builder.js';

function apiRequest(method, path, body) {
  return new Promise((resolve, reject) => {
    const payload = body ? JSON.stringify(body) : null;
    const req = http.request(
      {
        hostname: '127.0.0.1',
        port: 4173,
        path,
        method,
        headers: payload
          ? { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(payload) }
          : {},
      },
      (res) => {
        let out = '';
        res.on('data', (c) => (out += c));
        res.on('end', () => {
          try {
            resolve({ status: res.statusCode, json: JSON.parse(out) });
          } catch {
            resolve({ status: res.statusCode, text: out });
          }
        });
      }
    );
    req.on('error', reject);
    if (payload) req.write(payload);
    req.end();
  });
}

test('Unit 1: docx-builder (escapeXml, buildZip, createDocxBlob)', async () => {
  assert.equal(escapeXml('A & B <C> "D"'), 'A &amp; B &lt;C&gt; &quot;D&quot;');
  const zipBlob = buildZip([{ name: 'hello.txt', content: 'Namaste' }]);
  const zipBuf = Buffer.from(await zipBlob.arrayBuffer());
  assert.equal(zipBuf[0], 0x50);
  assert.equal(zipBuf[1], 0x4b);

  const blob = createDocxBlob(
    [
      { tag: 'H1', text: 'अर्द्धवार्षिक परीक्षा' },
      { tag: 'P', text: 'Question 1. What is Paper2Work?' },
    ],
    'Nirmala UI'
  );
  assert.ok(blob.size > 200);
  const buf = Buffer.from(await blob.arrayBuffer());
  assert.equal(buf[0], 0x50);
  assert.equal(buf[1], 0x4b);
});

test('Unit 2: pptx-builder (createPptxBlob)', async () => {
  const blob = createPptxBlob([
    { title: 'स्लाइड 1', body: 'हिंदी और English टेक्स्ट' },
    { title: 'Slide 2', body: 'Second slide content' },
  ]);
  assert.ok(blob.size > 500);
  const buf = Buffer.from(await blob.arrayBuffer());
  assert.equal(buf[0], 0x50);
  assert.equal(buf[1], 0x4b);
});

test('Unit 3: pdf-builder (createPdfBlobFromImages)', async () => {
  const blob = await createPdfBlobFromImages([]);
  const text = await blob.text();
  assert.ok(text.startsWith('%PDF-1.4'));
});

test('Unit 4: server PDF Merge, Split, Extract, Remove & Reorder', async () => {
  const pages = [1, 2, 3, 4].map((n) => ({
    name: `p${n}.html`,
    dataUrl: 'data:text/html;base64,' + Buffer.from(`Page ${n} हिंदी`).toString('base64'),
  }));

  const merged = await apiRequest('POST', '/api/pdf-merge', { files: pages });
  assert.equal(merged.status, 200);
  assert.equal(merged.json.totalPages, 4);

  const pdfFile = { name: '4p.pdf', type: 'pdf', dataUrl: merged.json.dataUrl };

  const splitRes = await apiRequest('POST', '/api/pdf-split', { files: [pdfFile], mode: 'split', spec: '2' });
  assert.equal(splitRes.status, 200);
  assert.equal(splitRes.json.parts.length, 2);

  const extractRes = await apiRequest('POST', '/api/pdf-split', { files: [pdfFile], mode: 'extract', spec: '2' });
  assert.equal(extractRes.status, 200);
  assert.equal(extractRes.json.parts[0].pageCount, 1);

  const removeRes = await apiRequest('POST', '/api/pdf-split', { files: [pdfFile], mode: 'remove', spec: '2' });
  assert.equal(removeRes.status, 200);
  assert.equal(removeRes.json.parts[0].pageCount, 3);

  const reorderRes = await apiRequest('POST', '/api/pdf-reorder', { files: [pdfFile], order: [4, 2, 1, 3] });
  assert.equal(reorderRes.status, 200);
  assert.equal(reorderRes.json.totalPages, 4);
});

test('Unit 5: server PDF Edit, Protect/Unlock & Build-PPTX', async () => {
  const sampleHtml = {
    name: 'doc.html',
    dataUrl: 'data:text/html;base64,' + Buffer.from('<h1>हिंदी</h1><p>English বাংলা मराठी</p>').toString('base64'),
  };
  const ext = await apiRequest('POST', '/api/extract-doc-text', { files: [sampleHtml] });
  assert.equal(ext.status, 200);
  assert.deepEqual(ext.json.extracted[0].lines, ['हिंदी', 'English বাংলা मराठी']);

  const merged = await apiRequest('POST', '/api/pdf-merge', { files: [sampleHtml] });
  const pdfFile = { name: 'doc.pdf', type: 'pdf', dataUrl: merged.json.dataUrl };

  for (const action of ['rotate', 'pagenum', 'watermark', 'crop', 'compress', 'repair', 'pdfa']) {
    const res = await apiRequest('POST', '/api/pdf-edit', { files: [pdfFile], action, options: { angle: 90, text: 'TEST', margin: 20 } });
    assert.equal(res.status, 200, `${action} failed`);
    assert.equal(res.json.ok, true);
  }

  const prot = await apiRequest('POST', '/api/pdf-edit', { files: [pdfFile], action: 'protect', options: { password: 'secret' } });
  assert.equal(prot.status, 200);
  const lockedFile = { name: 'locked.pdf', type: 'pdf', dataUrl: prot.json.dataUrl };

  const chkLocked = await apiRequest('POST', '/api/pdf-check-lock', { files: [lockedFile] });
  assert.equal(chkLocked.json.isLocked, true);

  const badUnlock = await apiRequest('POST', '/api/pdf-edit', { files: [lockedFile], action: 'unlock', options: { password: 'wrong' } });
  assert.equal(badUnlock.status, 500);

  const goodUnlock = await apiRequest('POST', '/api/pdf-edit', { files: [lockedFile], action: 'unlock', options: { password: 'secret' } });
  assert.equal(goodUnlock.status, 200);

  const chkUnlocked = await apiRequest('POST', '/api/pdf-check-lock', {
    files: [{ name: 'unlocked.pdf', type: 'pdf', dataUrl: goodUnlock.json.dataUrl }],
  });
  assert.equal(chkUnlocked.json.isLocked, false);

  const ppt = await apiRequest('POST', '/api/build-pptx', {
    slides: [{ title: 'Title\x00\x0b1', body: 'Body\x0c हिंदी + English' }],
  });
  assert.equal(ppt.status, 200);
  assert.equal(ppt.json.ok, true);
});

test('Unit 6: server Auth OTP & UPI Config', async () => {
  const otp = await apiRequest('POST', '/api/send-otp', { contact: '9876543210' });
  assert.equal(otp.status, 200);
  assert.ok(otp.json.demoOtp);

  const ver = await apiRequest('POST', '/api/verify-otp', { contact: '9876543210', otp: otp.json.demoOtp });
  assert.equal(ver.status, 200);
  assert.equal(ver.json.userId, '9876543210');

  const upi = await apiRequest('GET', '/api/upi-config');
  assert.equal(upi.status, 200);
  assert.ok(upi.json.payeeName);
});
