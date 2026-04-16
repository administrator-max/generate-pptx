// ================================================================
//  SUB AGENT C  |  Render Server  (Node.js + Express)
//  Routes:
//    POST /generate-pptx      ← dari Apps Script (JSON → PPTX binary)
//    POST /hellosign-create   ← dari Apps Script (buat signature request HelloSign)
//    POST /hellosign-webhook  ← dari HelloSign (status update → Apps Script)
//  v3.1 — HelloSign (Dropbox Sign) integration
// ================================================================

'use strict';

require('dotenv').config();   // load .env sebelum apapun

const express = require('express');
const pptxgen = require('pptxgenjs');
// @dropbox/sign adalah ES Module — gunakan dynamic import() saat dibutuhkan
// karena server.js ini CommonJS (tidak pakai "type":"module" di package.json)

const app = express();
app.use(express.json({ limit: '10mb' }));

// ── ENV / CONFIG ─────────────────────────────────────────────
const ENV = {
  PORT          : process.env.PORT            || 3000,
  WEBHOOK_SECRET: process.env.WEBHOOK_SECRET  || '',
  GAS_WEBHOOK   : process.env.GAS_WEBHOOK_URL || '',
};

// ── MIDDLEWARE: validasi secret token ────────────────────────
function requireSecret(req, res, next) {
  const token = req.headers['x-webhook-secret'] || req.body?.secret;
  if (!ENV.WEBHOOK_SECRET || token !== ENV.WEBHOOK_SECRET) {
    return res.status(401).json({ ok: false, error: 'Unauthorized' });
  }
  next();
}

// ── HEALTH CHECK ─────────────────────────────────────────────
app.get('/', (req, res) => res.json({ status: 'Sub Agent C — Render Server OK v3.2 (@dropbox/sign)' }));

// ════════════════════════════════════════════════════════════
//  POST /generate-pptx
//  Input : JSON dari Claude extraction (field sesuai PPTX template)
//  Output: File .pptx binary (attachment)
// ════════════════════════════════════════════════════════════

app.post('/generate-pptx', async (req, res) => {
  try {
    const D = req.body;

    // Validasi field wajib
    const required = ['INVESTOR', 'FUND_NAME', 'NOTICE_DATE', 'DUE_DATE', 'AMT_TOTAL'];
    const missing  = required.filter(k => !D[k]);
    if (missing.length) {
      return res.status(400).json({ ok: false, error: 'Missing fields', fields: missing });
    }

    const pptx = buildPptx_(D);
    const buf  = await pptx.write({ outputType: 'nodebuffer' });
    const name = ('CapitalCall_' + (D.FUND_NAME || 'Output').replace(/[^a-zA-Z0-9]/g, '_').slice(0, 40) + '.pptx');

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.presentationml.presentation');
    res.setHeader('Content-Disposition', `attachment; filename="${name}"`);
    res.send(buf);

  } catch (err) {
    console.error('[/generate-pptx]', err);
    res.status(500).json({ ok: false, error: err.message });
  }
});

// ════════════════════════════════════════════════════════════
//  POST /hellosign-create
//  Input : { fileName, pdfBase64, signers[], hsApiKey, hsTestMode }
//  Output: { signatureRequestId } atau { error }
//
//  Menggunakan @dropbox/sign (SDK resmi terbaru, menggantikan hellosign-sdk)
//  Docs: https://developers.hellosign.com/api/reference/operation/signatureRequestSend
//
//  Catatan:
//  - @dropbox/sign adalah ES Module → di-import dengan dynamic import()
//  - Auth: Basic HTTP, username = API key, password = kosong
//  - Jika form_fields_per_document tidak di-set, Dropbox Sign otomatis
//    menambahkan signature page di halaman terakhir untuk semua signer
// ════════════════════════════════════════════════════════════

app.post('/hellosign-create', requireSecret, async (req, res) => {
  const { fileName, pdfBase64, signers, hsApiKey, hsTestMode } = req.body;

  if (!hsApiKey) {
    return res.status(200).json({ ok: false, error: 'HelloSign API key not configured' });
  }

  try {
    // Dynamic import karena @dropbox/sign adalah ES Module
    const DropboxSign = await import('@dropbox/sign');
    const api = new DropboxSign.SignatureRequestApi();
    api.username = hsApiKey;   // Basic auth: API key sebagai username

    // Decode PDF base64 → Buffer → Blob untuk SDK
    const pdfBuffer = Buffer.from(pdfBase64, 'base64');
    const pdfBlob   = new Blob([pdfBuffer], { type: 'application/pdf' });

    // Bangun data signer sesuai format @dropbox/sign
    const signerData = signers.map((s, i) => ({
      emailAddress : s.email,
      name         : s.name,
      order        : i,   // 0-indexed, urutan tanda tangan
    }));

    const data = {
      testMode  : hsTestMode ? 1 : 0,
      title     : 'Capital Call — ' + fileName,
      subject   : 'Mohon Tanda Tangan: ' + fileName,
      message   : 'Silakan tanda tangani dokumen Capital Call ini.',
      signers   : signerData,
      files     : [pdfBlob],
      // Tanpa form_fields_per_document → Dropbox Sign otomatis tambah
      // signature page di akhir dokumen untuk semua signer
    };

    const response = await api.signatureRequestSend(data);
    const srId = response.body.signatureRequest.signatureRequestId;

    console.log('[/hellosign-create] Signature request created:', srId);
    res.json({ ok: true, signatureRequestId: srId });

  } catch (err) {
    const detail = err?.body?.error?.errorMsg || err.message || JSON.stringify(err);
    console.error('[/hellosign-create]', detail);
    res.status(500).json({ ok: false, error: detail });
  }
});

// ════════════════════════════════════════════════════════════
//  POST /hellosign-webhook
//  Dipanggil oleh Dropbox Sign setelah semua signer selesai
//  Event yang di-handle: signature_request_all_signed
//
//  Docs: https://developers.hellosign.com/api/reference/operation/eventCallbackHelper
//
//  PENTING:
//  - Dropbox Sign kirim body sebagai application/x-www-form-urlencoded
//    dengan field "json" berisi string JSON event payload
//  - Response WAJIB: text "Hello API Event Received" (persis, case-sensitive)
//  - Dropbox Sign verifikasi event_hash menggunakan API key Primary Key
// ════════════════════════════════════════════════════════════

app.post('/hellosign-webhook',
  express.urlencoded({ extended: true }),
  async (req, res) => {

  let eventData;
  try {
    const rawJson = req.body.json || req.body;
    eventData = typeof rawJson === 'string' ? JSON.parse(rawJson) : rawJson;
  } catch (e) {
    console.error('[/hellosign-webhook] Failed to parse body:', e.message);
    return res.status(200).send('Hello API Event Received');
  }

  const eventType = eventData?.event?.event_type || '';
  const sr        = eventData?.signature_request  || {};
  console.log('[/hellosign-webhook] Event:', eventType);

  if (eventType === 'signature_request_all_signed' && ENV.GAS_WEBHOOK) {
    try {
      await fetch(ENV.GAS_WEBHOOK, {
        method  : 'POST',
        headers : { 'Content-Type': 'application/json' },
        body    : JSON.stringify({
          event              : 'signature_request_all_signed',
          signatureRequestId : sr.signature_request_id || '',
          documentName       : sr.title || sr.subject  || '',
          secret             : ENV.WEBHOOK_SECRET,
        }),
      });
      console.log('[/hellosign-webhook] Forwarded to Apps Script.');
    } catch (err) {
      console.error('[/hellosign-webhook] Failed to forward:', err.message);
    }
  }

  // Dropbox Sign WAJIB terima response ini persis (case-sensitive)
  res.status(200).send('Hello API Event Received');
});

// ════════════════════════════════════════════════════════════
//  PPTX BUILDER  (Capital Call template — 5 slide)
// ════════════════════════════════════════════════════════════

function buildPptx_(D) {
  const C = {
    NAVY   : '1B2B5E', GOLD   : 'C9A84C', GOLD_LT: 'E8C96A',
    WHITE  : 'FFFFFF', GRAY   : '8A94A6', LIGHT  : 'F5F7FA',
    HD     : '1B2B5E', ALT    : 'EBF0FA', GREEN  : '1A7A4A',
    ORANGE : 'E67E22',
  };

  const pres     = new pptxgen();
  pres.layout    = 'LAYOUT_16x9';
  pres.title     = `Capital Call — ${D.FUND_NAME}`;

  // ── SLIDE 1: Cover ─────────────────────────────────────────
  {
    const s = pres.addSlide();
    s.background = { color: C.NAVY };
    s.addShape(pres.shapes.RECTANGLE, { x:0, y:0, w:.25, h:5.625, fill:{color:C.GOLD}, line:{color:C.GOLD,w:0} });

    s.addText(D.INVESTOR,              { x:.45, y:.5,   w:5,   h:.4,  color:C.WHITE,   bold:true, fontSize:11, valign:'middle' });
    s.addText('APPROVAL FOR MANAGEMENT',{ x:5.45,y:.5,  w:4.1, h:.4,  color:C.GOLD,    bold:true, fontSize:11, align:'right', valign:'middle' });
    s.addText('Capital Call Notice',   { x:.45, y:1.05, w:8.5, h:1.0, color:C.WHITE,   bold:true, fontSize:44 });
    s.addText(D.FUND_NAME,             { x:.45, y:2.05, w:8.5, h:.5,  color:C.GOLD_LT, fontSize:14 });
    s.addShape(pres.shapes.LINE,       { x:.45, y:2.65, w:5.0, h:0,   line:{color:C.GOLD_LT,w:1} });

    [
      { label:'NOTICE DATE', value:D.NOTICE_DATE, x:.45 },
      { label:'DUE DATE',    value:D.DUE_DATE,    x:3.55 },
      { label:'AMOUNT DUE',  value:D.AMT_TOTAL,   x:6.65 },
    ].forEach(k => {
      s.addText(k.label, { x:k.x, y:2.9, w:2.8, h:.3, color:C.GRAY,  bold:true, fontSize:9 });
      s.addText(k.value, { x:k.x, y:3.2, w:2.8, h:.4, color:C.WHITE, bold:true, fontSize:16 });
    });

    s.addShape(pres.shapes.RECTANGLE, { x:.45, y:3.95, w:9.1, h:1.1, fill:{color:C.NAVY}, line:{color:C.GOLD,w:1} });
    s.addText('FUND DETAILS',  { x:.65, y:4.02, w:8.7, h:.3,  color:C.GOLD,    bold:true, fontSize:9 });
    s.addText(`${D.FUND_NAME}  —  ${D.FUND_MANAGER||''}`, { x:.65, y:4.32, w:8.7, h:.4, color:C.WHITE, fontSize:12 });
    s.addText(`Fund Close: ${D.FUND_CLOSE||''}  |  Equalization Interest included`, { x:.65, y:4.72, w:8.7, h:.28, color:C.GOLD_LT, fontSize:11 });
    s.addText(`${D.INVESTOR}  |  CONFIDENTIAL`, { x:.45, y:5.3, w:9.1, h:.2, color:C.GRAY, fontSize:8 });
  }

  // ── SLIDE 2: Capital Call Summary ─────────────────────────
  {
    const s = pres.addSlide();
    s.background = { color: C.LIGHT };
    s.addShape(pres.shapes.RECTANGLE, { x:0, y:0, w:10, h:.9, fill:{color:C.NAVY}, line:{color:C.NAVY,w:0} });
    s.addText('CAPITAL CALL SUMMARY', { x:.45, y:.15, w:9.1, h:.4, color:C.GOLD, bold:true, fontSize:18 });
    s.addText(D.FUND_NAME,            { x:.45, y:.5,  w:9.1, h:.35, color:C.WHITE, fontSize:11 });

    const hd = (t) => ({ text:t, options:{ fill:{color:C.HD}, color:C.WHITE, bold:true, fontSize:10 } });
    const td = (t, alt) => ({ text:t||'', options:{ color:C.NAVY, fontSize:9.5, fill: alt?{color:C.ALT}:undefined } });
    const tdr= (t, alt) => ({ text:t||'', options:{ color:C.NAVY, fontSize:9.5, align:'right', fill: alt?{color:C.ALT}:undefined } });

    s.addTable([
      [ hd('Description'), hd('Amount') ],
      [ td('Investments / Expenses'),  tdr(D.AMT_INVESTMENTS) ],
      [ td('Management Fees',true),    tdr(D.AMT_MGMT_FEE,true) ],
      [ td('Equalization Interest*'),  tdr(D.AMT_EQ_INT) ],
      [ { text:'TOTAL CAPITAL CALL', options:{fill:{color:C.HD},color:C.WHITE,bold:true,fontSize:10} },
        { text:D.AMT_TOTAL, options:{fill:{color:C.HD},color:C.WHITE,bold:true,fontSize:10,align:'right'} } ],
      [ td(''), tdr('') ],
      [ td('Capital Commitment'),      tdr(D.COMMITMENT) ],
      [ td('Total Drawn Capital',true),tdr(D.DRAWN,true) ],
      [ td('Remaining Commitment'),    tdr(D.REMAINING) ],
    ], { x:.45, y:1.05, w:9.1, colW:[6.5,2.6], rowH:.32 });

    s.addText('* Equalization interest calculated per section 2.2.5 of the Amended and Restated LPA.',
      { x:.45, y:4.5, w:9.1, h:.3, color:C.GRAY, fontSize:8, italic:true });
    s.addText(`LP Account: ${D.INVESTOR}`,
      { x:.45, y:4.85, w:9.1, h:.3, color:C.NAVY, bold:true, fontSize:9 });
  }

  // ── SLIDE 3: Portfolio Overview ────────────────────────────
  {
    const s = pres.addSlide();
    s.background = { color: C.LIGHT };
    s.addShape(pres.shapes.RECTANGLE, { x:0, y:0, w:10, h:.9, fill:{color:C.NAVY}, line:{color:C.NAVY,w:0} });
    s.addText('PORTFOLIO OVERVIEW',    { x:.45, y:.15, w:9.1, h:.4, color:C.GOLD,  bold:true, fontSize:18 });
    s.addText('LPE Investment Summary',{ x:.45, y:.5,  w:9.1, h:.35, color:C.WHITE, fontSize:11 });

    const portfolio = D.PORTFOLIO || [];
    const hOpt = t => ({ text:t, options:{ fill:{color:C.HD}, color:C.WHITE, bold:true, fontSize:9, align:'center' } });
    const dOpt = (t, alt) => ({ text:t||'—', options:{ color:C.NAVY, fontSize:8.5, align:'center', fill:alt?{color:C.ALT}:undefined } });

    const tableRows = [
      [ hOpt('#'), hOpt('Clearlake'), hOpt('Galvanize'), hOpt('Thoma Bravo'), hOpt('CA Select ★'), hOpt('TOTAL') ],
      ...portfolio.map((r, i) => [
        dOpt(r.label,     i%2!==0), dOpt(r.clearlake,  i%2!==0),
        dOpt(r.galvanize, i%2!==0), dOpt(r.thomaBravo, i%2!==0),
        dOpt(r.caSelect,  i%2!==0), dOpt(r.total,      i%2!==0),
      ]),
      [
        { text:'',              options:{fill:{color:C.HD}} },
        { text:'Total Invested',options:{fill:{color:C.HD},color:C.WHITE,bold:true,fontSize:8.5} },
        { text:D.PORT_TOTAL_CLEARLAKE||'', options:{fill:{color:C.HD},color:C.WHITE,bold:true,fontSize:8.5,align:'center'} },
        { text:D.PORT_TOTAL_GALVANIZE||'', options:{fill:{color:C.HD},color:C.WHITE,bold:true,fontSize:8.5,align:'center'} },
        { text:D.PORT_TOTAL_THOMA||'',     options:{fill:{color:C.HD},color:C.WHITE,bold:true,fontSize:8.5,align:'center'} },
        { text:D.PORT_TOTAL_CA||'',        options:{fill:{color:C.HD},color:C.WHITE,bold:true,fontSize:8.5,align:'center'} },
      ],
    ];

    s.addTable(tableRows, { x:.3, y:1.0, w:9.4, colW:[.4,2.1,2.1,2.1,2.1,.9], rowH:.38 });
    s.addText(`★ Current Capital Call — Due ${D.DUE_DATE}`,
      { x:.3, y:5.25, w:9.4, h:.25, color:C.GOLD, bold:true, fontSize:8.5 });
  }

  // ── SLIDE 4: Wire Transfer Instructions ────────────────────
  {
    const s = pres.addSlide();
    s.background = { color: C.LIGHT };
    s.addShape(pres.shapes.RECTANGLE, { x:0, y:0, w:10, h:.9, fill:{color:C.NAVY}, line:{color:C.NAVY,w:0} });
    s.addText('WIRE TRANSFER INSTRUCTIONS', { x:.45, y:.15, w:9.1, h:.4, color:C.GOLD, bold:true, fontSize:18 });
    s.addText(`Payment Due: ${D.DUE_DATE}`,  { x:.45, y:.5,  w:9.1, h:.35, color:C.WHITE, fontSize:11 });

    // Panel kiri — Source Fund
    s.addShape(pres.shapes.RECTANGLE, { x:.4, y:1.0, w:4.5, h:3.2, fill:{color:C.LIGHT}, line:{color:C.GOLD,w:1} });
    s.addText('SOURCE FUND', { x:.6, y:1.08, w:4.1, h:.25, color:C.GOLD, bold:true, fontSize:9 });
    [
      ['Bank Name',      D.SOURCE_BANK||''],
      ['Account Holder', D.INVESTOR],
      ['Account No.',    D.SOURCE_ACCT||''],
      ['Currency',       'USD'],
      ['Amount',         D.AMT_TOTAL],
    ].forEach((f, i) => {
      const y = 1.42 + i * .38;
      s.addText(f[0], { x:.6,  y, w:1.5,  h:.22, color:C.GRAY, bold:true, fontSize:8 });
      s.addText(f[1], { x:2.15,y, w:2.65, h:.22, color:C.NAVY, bold:true, fontSize:9.5 });
    });

    // Panel kanan — Beneficiary
    s.addShape(pres.shapes.RECTANGLE, { x:5.2, y:1.0, w:4.5, h:3.2, fill:{color:C.LIGHT}, line:{color:C.NAVY,w:1} });
    s.addText('BENEFICIARY', { x:5.4, y:1.08, w:4.1, h:.25, color:C.NAVY, bold:true, fontSize:9 });
    [
      ['Bank Name',    D.BANK_NAME||''],
      ['Bank Address', D.BANK_ADDR||''],
      ['ABA No.',      D.ABA||''],
      ['Account Name', D.ACCT_NAME||''],
      ['Account No.',  D.ACCT_NO||''],
      ['SWIFT Code',   D.SWIFT||''],
      ['Further Ref',  D.FURTHER_REF||''],
    ].forEach((f, i) => {
      const y = 1.38 + i * .27;
      s.addText(f[0], { x:5.4, y, w:1.5, h:.22, color:C.GRAY, bold:true, fontSize:8 });
      s.addText(f[1], { x:6.9, y, w:2.7, h:.22, color:C.NAVY, fontSize:8.5 });
    });

    // Badge verified
    s.addShape(pres.shapes.RECTANGLE, { x:7.8, y:3.7, w:1.5, h:.35, fill:{color:C.GREEN}, line:{color:C.GREEN,w:0} });
    s.addText('✔  VERIFIED', { x:7.8, y:3.7, w:1.5, h:.35, color:C.WHITE, bold:true, fontSize:9, align:'center', valign:'middle' });

    // Warning box
    s.addShape(pres.shapes.RECTANGLE, { x:.4, y:4.3, w:9.3, h:.75, fill:{color:'FFF3E0'}, line:{color:C.ORANGE,w:.5} });
    s.addText('⚠  Funds must be received from an account in the exact name of the Investor as stated in the Subscription Agreement.',
      { x:.6, y:4.35, w:9.0, h:.65, color:C.NAVY, fontSize:8 });
  }

  // ── SLIDE 5: Management Approval ──────────────────────────
  {
    const s = pres.addSlide();
    s.background = { color: C.NAVY };
    s.addShape(pres.shapes.RECTANGLE, { x:0, y:0, w:.25, h:5.625, fill:{color:C.GOLD}, line:{color:C.GOLD,w:0} });

    s.addText('MANAGEMENT APPROVAL', { x:.45, y:.6, w:9.1, h:.7, color:C.WHITE, bold:true, fontSize:32 });
    s.addText('Please review and approve the following capital call payment',
      { x:.45, y:1.3, w:9.1, h:.3, color:C.GOLD_LT, fontSize:12 });
    s.addShape(pres.shapes.LINE, { x:.45, y:1.7, w:9.1, h:0, line:{color:C.GOLD_LT,w:1} });

    [
      ['Fund:',       D.FUND_NAME,        false],
      ['Manager:',    D.FUND_MANAGER||'', false],
      ['LP Account:', D.INVESTOR,         false],
      ['Amount Due:', `${D.AMT_TOTAL}  |  Due: ${D.DUE_DATE}`, true],
    ].forEach((d, i) => {
      const y = 1.85 + i * .38;
      s.addText(d[0], { x:.45, y, w:3,   h:.3, color:C.GRAY, bold:true, fontSize:9 });
      s.addText(d[1], { x:3.45,y, w:5.5, h:.3, color: d[2]?C.GOLD:C.WHITE, bold:d[2], fontSize:11 });
    });

    // Signature boxes — dynamic (1 Prepared + 1-3 Approvers)
    const sigs = [{ label:'Prepared by', name: D.PREPARED_BY||'' }];
    if (D.APPROVER_1) sigs.push({ label:'Approved by', name: D.APPROVER_1 });
    if (D.APPROVER_2) sigs.push({ label:'Approved by', name: D.APPROVER_2 });
    if (D.APPROVER_3) sigs.push({ label:'Approved by', name: D.APPROVER_3 });
    if (sigs.length === 1) sigs.push({ label:'Approved by', name: D.APPROVED_BY||'' });

    const count  = sigs.length;
    const gap    = .15;
    const boxW   = (9.1 - gap * (count - 1)) / count;
    const boxY   = 3.55;
    const fs     = count <= 2 ? 14 : count === 3 ? 12 : 10;

    sigs.forEach((sig, i) => {
      const x = .45 + i * (boxW + gap);
      s.addShape(pres.shapes.RECTANGLE, { x, y:boxY, w:boxW, h:1.1, fill:{color:C.WHITE}, line:{color:C.GOLD_LT,w:.5} });
      s.addText(sig.label, { x:x+.18, y:boxY+.08, w:boxW-.36, h:.22, color:C.GRAY, fontSize:8 });
      s.addText(sig.name,  { x:x+.18, y:boxY+.35, w:boxW-.36, h:.4,  color:C.NAVY, bold:true, fontSize:fs });
      s.addShape(pres.shapes.LINE, { x:x+.18, y:boxY+.88, w:boxW-.36, h:0, line:{color:C.GOLD_LT,w:.5} });
    });

    s.addText(`${D.INVESTOR}  |  CONFIDENTIAL`,
      { x:.45, y:5.35, w:9.1, h:.18, color:C.GRAY, fontSize:8 });
  }

  return pres;
}

// ── START SERVER ──────────────────────────────────────────────
app.listen(ENV.PORT, () => {
  console.log(`[Sub Agent C] Render server running on port ${ENV.PORT}`);
  console.log(`[Sub Agent C] Webhook secret: ${ENV.WEBHOOK_SECRET ? 'SET ✓' : 'NOT SET ✗'}`);
  console.log(`[Sub Agent C] GAS webhook URL: ${ENV.GAS_WEBHOOK || 'NOT SET ✗'}`);
});
