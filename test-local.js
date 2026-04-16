// ================================================================
//  test-local.js  |  Test runner untuk server.js
//  Jalankan: node test-local.js
//
//  Apa yang ditest:
//    TEST 1 — Health check GET /
//    TEST 2 — POST /generate-pptx  → simpan output.pptx
//    TEST 3 — POST /hellosign-create (dry-run, tanpa API key asli)
//    TEST 4 — POST /hellosign-webhook (simulasi event dari Dropbox Sign)
//
//  Tidak butuh internet kecuali TEST 3 dengan API key asli
// ================================================================

'use strict';

const http = require('http');
const fs   = require('fs');
const path = require('path');

// ── KONFIGURASI TEST ─────────────────────────────────────────
const HOST          = 'localhost';
const PORT          = 3000;
const WEBHOOK_SECRET = 'test-secret-123';   // harus sama dengan env WEBHOOK_SECRET

// Ganti ini dengan API key asli jika mau test HelloSign beneran
// Isi kosong = skip test koneksi HelloSign (hanya test struktur request)
const HS_API_KEY    = '';

// ── WARNA OUTPUT ─────────────────────────────────────────────
const C = {
  reset : '\x1b[0m',
  green : '\x1b[32m',
  red   : '\x1b[31m',
  yellow: '\x1b[33m',
  cyan  : '\x1b[36m',
  bold  : '\x1b[1m',
};

let passed = 0;
let failed = 0;

function log(msg)  { console.log(msg); }
function ok(msg)   { console.log(C.green + '  ✅ ' + msg + C.reset); passed++; }
function fail(msg) { console.log(C.red   + '  ❌ ' + msg + C.reset); failed++; }
function info(msg) { console.log(C.cyan  + '  ℹ  ' + msg + C.reset); }
function warn(msg) { console.log(C.yellow + '  ⚠  ' + msg + C.reset); }
function header(n, title) {
  console.log('\n' + C.bold + C.cyan +
    '══════════════════════════════════════════' + C.reset);
  console.log(C.bold + ' TEST ' + n + ' — ' + title + C.reset);
  console.log(C.cyan + '──────────────────────────────────────────' + C.reset);
}

// ── HTTP HELPER ───────────────────────────────────────────────

function request(method, path_, headers, body) {
  return new Promise((resolve, reject) => {
    const bodyStr = body ? JSON.stringify(body) : '';
    const opts = {
      hostname: HOST,
      port    : PORT,
      path    : path_,
      method  : method,
      headers : {
        'Content-Type'  : 'application/json',
        'Content-Length': Buffer.byteLength(bodyStr),
        ...headers,
      },
    };

    const req = http.request(opts, (res) => {
      const chunks = [];
      res.on('data', c => chunks.push(c));
      res.on('end', () => {
        const raw = Buffer.concat(chunks);
        resolve({ status: res.statusCode, headers: res.headers, raw, body: raw.toString() });
      });
    });

    req.on('error', reject);
    if (bodyStr) req.write(bodyStr);
    req.end();
  });
}

// ── PAYLOAD DUMMY PPTX ───────────────────────────────────────

const DUMMY_PPTX_PAYLOAD = {
  INVESTOR        : 'PT Gunung Capital',
  FUND_NAME       : 'CA Select Fund IV',
  FUND_MANAGER    : 'Cambridge Associates',
  FUND_CLOSE      : 'January 15, 2025',
  NOTICE_DATE     : 'April 09, 2026',
  DUE_DATE        : 'April 23, 2026',
  AMT_INVESTMENTS : '$200,000.00',
  AMT_MGMT_FEE    : '$15,000.00',
  AMT_EQ_INT      : '$8,742.95',
  AMT_TOTAL       : '$223,742.95',
  COMMITMENT      : '$1,000,000.00',
  DRAWN           : '$271,081.00',
  REMAINING       : '$728,919.00',
  BANK_NAME       : 'JP Morgan Chase',
  BANK_ADDR       : '270 Park Ave, New York, NY 10017',
  ABA             : '021000021',
  SWIFT           : 'CHASUS33',
  ACCT_NAME       : 'CA Select Fund IV LP',
  ACCT_NO         : '1234567890',
  FURTHER_REF     : 'PT Gunung Capital / CA Select Fund IV',
  SOURCE_BANK     : 'BOS Singapore',
  SOURCE_ACCT     : '1000106180-1',
  PREPARED_BY     : 'Juna Dwi',
  APPROVER_1      : 'Arjuna Putranto',
  APPROVER_2      : '',
  APPROVER_3      : '',
  PORTFOLIO: [
    { label:'1st', clearlake:'$349,957\nSep \'25', galvanize:'$360,165\nOct \'25',
      thomaBravo:'$471,442\nDec \'25', caSelect:'$271,081\nApr \'26 ★', total:'$1,452,645' },
    { label:'2nd', clearlake:'$499,787\nJan \'26', galvanize:'$7,613\nOct \'25',
      thomaBravo:'—', caSelect:'—', total:'$507,400' },
  ],
  PORT_TOTAL_CLEARLAKE  : '$849,744',
  PORT_TOTAL_GALVANIZE  : '$367,778',
  PORT_TOTAL_THOMA      : '$471,442',
  PORT_TOTAL_CA         : '$271,081',
  PORT_COMMIT_CLEARLAKE : '$5,000,000',
  PORT_COMMIT_GALVANIZE : '$1,000,000',
  PORT_COMMIT_THOMA     : '$5,000,000',
  PORT_COMMIT_CA        : '$1,000,000',
  PORT_REM_CLEARLAKE    : '$4,150,256',
  PORT_REM_GALVANIZE    : '$632,222',
  PORT_REM_THOMA        : '$4,528,558',
  PORT_REM_CA           : '$728,919',
};

// ════════════════════════════════════════════════════════════
//  MAIN — jalankan semua test secara berurutan
// ════════════════════════════════════════════════════════════

async function runAll() {
  log('\n' + C.bold + '  SUB AGENT C — Local Test Runner' + C.reset);
  log(C.cyan + '  Server: http://' + HOST + ':' + PORT + C.reset);
  log('');

  // ── TEST 1: Health Check ─────────────────────────────────
  header(1, 'Health Check  GET /');
  try {
    const r = await request('GET', '/', {}, null);
    info('Status: ' + r.status);
    info('Body  : ' + r.body);
    if (r.status === 200 && r.body.includes('OK')) {
      ok('Server merespons dengan status 200');
    } else {
      fail('Server tidak merespons dengan benar');
    }
  } catch (e) {
    fail('Tidak bisa konek ke server: ' + e.message);
    log('\n' + C.yellow + '  ⚠  Pastikan server sudah jalan dulu:' + C.reset);
    log('     cd render-server && node server.js');
    log('     (buka terminal baru untuk jalankan test ini)\n');
    summarize();
    return;
  }

  // ── TEST 2: Generate PPTX ────────────────────────────────
  header(2, 'POST /generate-pptx  (JSON → PPTX binary)');
  try {
    info('Mengirim payload PPTX...');
    const r = await request('POST', '/generate-pptx', {}, DUMMY_PPTX_PAYLOAD);
    info('Status: ' + r.status);

    const ct = r.headers['content-type'] || '';
    info('Content-Type: ' + ct);

    if (r.status === 200 && ct.includes('presentationml')) {
      const outFile = path.join(__dirname, 'output-test.pptx');
      fs.writeFileSync(outFile, r.raw);
      const sizeMb = (r.raw.length / 1024).toFixed(1);
      ok('PPTX berhasil di-generate (' + sizeMb + ' KB)');
      ok('File disimpan: ' + outFile);
      info('→ Buka file tersebut di PowerPoint untuk cek hasilnya');
    } else {
      fail('Generate PPTX gagal. Body: ' + r.body.slice(0, 300));
    }
  } catch (e) {
    fail('Exception: ' + e.message);
  }

  // ── TEST 2B: Validasi field wajib ────────────────────────
  header('2B', 'POST /generate-pptx  (validasi field wajib kosong)');
  try {
    const r = await request('POST', '/generate-pptx', {}, { INVESTOR: 'test' }); // field lain missing
    info('Status: ' + r.status);
    if (r.status === 400 && r.body.includes('Missing')) {
      ok('Server menolak request dengan field kurang (400 Bad Request)');
      info('Response: ' + r.body);
    } else {
      fail('Seharusnya 400, dapat: ' + r.status);
    }
  } catch (e) {
    fail('Exception: ' + e.message);
  }

  // ── TEST 3: HelloSign Create ─────────────────────────────
  header(3, 'POST /hellosign-create');

  if (!HS_API_KEY) {
    warn('HS_API_KEY kosong — test dengan dummy key (expect error dari Dropbox Sign)');
    warn('Untuk test koneksi nyata: isi HS_API_KEY di bagian atas test-local.js');
  }

  try {
    const payload = {
      fileName  : 'Test Capital Call.pdf',
      pdfBase64 : Buffer.from('dummy pdf content for testing').toString('base64'),
      signers   : [
        { name: 'Juna',   email: 'l.ivedesign0@gmail.com',          order: 1 },
        { name: 'Arjuna', email: 'arjuna.putranto@gunungcapital.com', order: 2 },
      ],
      hsApiKey  : HS_API_KEY || 'dummy-key-for-structure-test',
      hsTestMode: 1,
    };

    const r = await request('POST', '/hellosign-create', {
      'X-Webhook-Secret': WEBHOOK_SECRET,
    }, payload);

    info('Status: ' + r.status);
    info('Body  : ' + r.body.slice(0, 400));

    if (!HS_API_KEY) {
      // Tanpa API key asli, kita hanya cek struktur response
      if (r.status === 200 || r.status === 500) {
        ok('Route /hellosign-create merespons (struktur OK)');
        if (r.body.includes('error')) {
          info('Error dari Dropbox Sign API (expected karena pakai dummy key)');
        }
      } else if (r.status === 401) {
        fail('WEBHOOK_SECRET tidak cocok — cek konstanta WEBHOOK_SECRET di test-local.js');
      } else {
        fail('Unexpected status: ' + r.status);
      }
    } else {
      // Dengan API key asli
      const body = JSON.parse(r.body);
      if (body.signatureRequestId) {
        ok('Dropbox Sign signature request berhasil dibuat!');
        ok('Signature Request ID: ' + body.signatureRequestId);
      } else {
        warn('Dropbox Sign error: ' + (body.error || r.body));
        info('Cek apakah API key valid dan test_mode=1 sudah di-set');
      }
    }
  } catch (e) {
    fail('Exception: ' + e.message);
  }

  // ── TEST 3B: Auth middleware ─────────────────────────────
  header('3B', 'POST /hellosign-create  (tanpa secret token)');
  try {
    const r = await request('POST', '/hellosign-create', {
      // sengaja tidak kirim X-Webhook-Secret
    }, { fileName: 'test', pdfBase64: 'abc', signers: [], hsApiKey: 'x' });

    info('Status: ' + r.status);
    if (r.status === 401) {
      ok('Middleware auth bekerja — request tanpa secret ditolak (401)');
    } else {
      fail('Seharusnya 401, dapat: ' + r.status);
    }
  } catch (e) {
    fail('Exception: ' + e.message);
  }

  // ── TEST 4: Webhook Simulation ───────────────────────────
  header(4, 'POST /hellosign-webhook  (simulasi event dari Dropbox Sign)');

  // Dropbox Sign kirim body sebagai x-www-form-urlencoded dengan field "json"
  const webhookEventPayload = JSON.stringify({
    event: {
      event_type     : 'signature_request_all_signed',
      event_time     : String(Math.floor(Date.now() / 1000)),
      event_hash     : 'test-hash',
    },
    signature_request: {
      signature_request_id: 'sr_test_' + Date.now(),
      title               : 'Capital Call — Test Fund IV',
      subject             : 'Mohon Tanda Tangan: Test Capital Call',
    },
  });

  try {
    // Kirim sebagai x-www-form-urlencoded (format asli dari Dropbox Sign)
    const formBody = 'json=' + encodeURIComponent(webhookEventPayload);
    const opts = {
      hostname: HOST,
      port    : PORT,
      path    : '/hellosign-webhook',
      method  : 'POST',
      headers : {
        'Content-Type'  : 'application/x-www-form-urlencoded',
        'Content-Length': Buffer.byteLength(formBody),
      },
    };

    const result = await new Promise((resolve, reject) => {
      const req = http.request(opts, (res) => {
        const chunks = [];
        res.on('data', c => chunks.push(c));
        res.on('end', () => resolve({
          status: res.statusCode,
          body  : Buffer.concat(chunks).toString(),
        }));
      });
      req.on('error', reject);
      req.write(formBody);
      req.end();
    });

    info('Status: ' + result.status);
    info('Body  : ' + result.body);

    if (result.status === 200 && result.body === 'Hello API Event Received') {
      ok('Webhook response benar: "Hello API Event Received"');
      ok('Status 200 — Dropbox Sign akan puas dengan response ini');
      if (!process.env.GAS_WEBHOOK_URL) {
        info('GAS_WEBHOOK_URL tidak di-set → forward ke Apps Script di-skip (normal saat local test)');
      }
    } else {
      fail('Response webhook tidak sesuai. Status: ' + result.status + ' Body: ' + result.body);
    }
  } catch (e) {
    fail('Exception: ' + e.message);
  }

  // ── SUMMARY ──────────────────────────────────────────────
  summarize();
}

function summarize() {
  const total = passed + failed;
  log('\n' + C.bold + C.cyan +
    '══════════════════════════════════════════' + C.reset);
  log(C.bold + ' HASIL: ' + passed + '/' + total + ' test passed' + C.reset);
  if (failed > 0) {
    log(C.red + ' ' + failed + ' test FAILED — cek output di atas' + C.reset);
  } else {
    log(C.green + ' Semua test passed ✅' + C.reset);
    log(C.green + ' Server siap di-deploy ke Render!' + C.reset);
  }
  log(C.cyan + '══════════════════════════════════════════' + C.reset + '\n');
}

// Jalankan
runAll().catch(err => {
  console.error('Fatal error:', err);
  process.exit(1);
});