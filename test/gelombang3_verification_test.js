const assert = require('assert');
const http = require('http');
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');

console.log('=== STARTING GELOMBANG 3 (TAHAP 07, 08, 09) VERIFICATION TEST ===\n');

const jsContent = fs.readFileSync(path.join(__dirname, '../public/pengadaan.js'), 'utf8');

console.log('1. Checking public/pengadaan.js Gelombang 3 UX...');
assert(jsContent.includes('Dokumen III: BAB I — SSUK (67 Klausul)'), 'Tahap 7 card must reference SSUK 67 Klausul');
assert(jsContent.includes('Dokumen IV: BAB II — SSKK (26 Klausul A–Z)'), 'Tahap 7 card must reference SSKK 26 Klausul A-Z');
assert(!jsContent.includes('Naskah SSUK (15 Pasal)'), 'Tahap 7 card must NOT contain stale 15 Pasal label');
assert(jsContent.includes('DATA WARISAN TAHAP 1–6'), 'Tahap 7 modal must include Auto-Inherited card');
assert(jsContent.includes('mu_t7_batas_waktu_spp') && jsContent.includes('mu_t7_pengawas_pekerjaan') && jsContent.includes('mu_t7_fasilitas_ppk'), 'Tahap 7 modal must include dynamic SSKK C/J/O fields');
assert(jsContent.includes('3 Komponen Dokumen Resmi Tahap 8'), 'Tahap 8 card must show 3 official documents');
assert(jsContent.includes('Live Checklist Kelengkapan 10 Berkas DPP'), 'Tahap 8 card must show live 10 DPP checklist');
assert(jsContent.includes('DATA WARISAN TAHAP 1–7'), 'Tahap 8 modal must include Auto-Inherited card');
assert(jsContent.includes('mu_t8_aspek_status_') && jsContent.includes('mu_t8_jadwal_pemilihan'), 'Tahap 8 modal must include 7 Aspek Reviu & target jadwal inputs');
assert(!jsContent.includes('mu_no_pengantar_display'), 'Tahap 8 modal must NOT duplicate Nomor Surat Penyerahan DPP');
assert(jsContent.includes('4 Komponen Dokumen Resmi Tahap 9'), 'Tahap 9 card must show 4 official documents (Opsi 2)');
assert(jsContent.includes('mu_t9_no_kk_seleksi') && jsContent.includes('mu_t9_kand_nama_') && jsContent.includes('mu_t9_kand_link_'), 'Tahap 9 modal must include Dok. I Seleksi Kandidat & Link Etalase inputs');
assert(jsContent.includes('mu_t9_link_drive_screenshot') && !jsContent.includes('mu_t9_screenshot_input'), 'Tahap 9 modal must use Google Drive folder link instead of base64 image upload');
assert(!jsContent.includes('sumS2C') && !jsContent.includes('sumS2M'), 'Tahap 9 must NOT borrow PPK Tahap 5 survey prices (Segregation of Duties)');
assert(!jsContent.includes('SK KPA KPU Kabupaten Ngawi'), 'UI must NOT fallback PP signature/label to SK KPA');
assert(jsContent.includes('PASAL 14 PERLEM LKPP NO. 2/2026') && !jsContent.includes('PARAMETER TRANSAKSI E-KATALOG VERSI 6.0 (KEPKA LKPP 177/2024)'), 'Tahap 9 modal must cite Perlem LKPP 2/2026 instead of stale Kepka LKPP 177/2024');
assert(jsContent.includes('Hemat vs Pagu DIPA:'), 'Tahap 9 card must show dual efficiency (vs HPS & vs Pagu)');
assert(jsContent.includes('DATA WARISAN TAHAP 1–8'), 'Tahap 9 modal must include Auto-Inherited card');
console.log('   ✔ public/pengadaan.js Gelombang 3 UX verified 100%!\n');

function makeRequest(options, postData, binary = false) {
  return new Promise((resolve, reject) => {
    const req = http.request(options, (res) => {
      const chunks = [];
      res.on('data', chunk => chunks.push(chunk));
      res.on('end', () => {
        const buf = Buffer.concat(chunks);
        if (binary) return resolve({ status: res.statusCode, buffer: buf });
        const body = buf.toString('utf8');
        try {
          resolve({ status: res.statusCode, data: JSON.parse(body) });
        } catch (e) {
          resolve({ status: res.statusCode, raw: body });
        }
      });
    });
    req.on('error', reject);
    if (postData) req.write(JSON.stringify(postData));
    req.end();
  });
}

async function auditWordXml(label, buf) {
  const zip = await JSZip.loadAsync(buf);
  const xmlFiles = Object.keys(zip.files).filter(n => /^word\/(document|header\d*|footer\d*)\.xml$/i.test(n));
  let smallSizes = 0, nonCambria = 0, leftAligned = 0, leakyTables = 0;
  for (const n of xmlFiles) {
    const xml = await zip.file(n).async('string');
    for (const m of (xml.match(/<w:sz\s+w:val="([0-9.]+)"\s*\/>/g) || [])) {
      if (parseFloat(m.match(/"([0-9.]+)"/)[1]) < 22) smallSizes++;
    }
    for (const m of (xml.match(/<w:rFonts\b[^>]*\/>/g) || [])) {
      if (!m.includes('Cambria')) nonCambria++;
    }
    if (n.toLowerCase() === 'word/document.xml') {
      leftAligned += (xml.match(/<w:jc\s+w:val="(left|start)"\s*\/>/g) || []).length;
      for (const t of (xml.match(/<w:tbl>(?:(?!<w:tbl>)[\s\S])*?<\/w:tbl>/g) || [])) {
        const tb = (t.match(/<w:tblBorders>[\s\S]*?<\/w:tblBorders>/) || [''])[0];
        const tcs = t.match(/<w:tcBorders>[\s\S]*?<\/w:tcBorders>/g) || [];
        const tbHas = /w:val="(single|double|thick|dashed|dotted)"/.test(tb);
        const cellHas = tcs.some(b => /w:val="(single|double|thick|dashed|dotted)"/.test(b));
        if (tbHas && tcs.length > 0 && !cellHas) leakyTables++;
      }
    }
  }
  assert.strictEqual(smallSizes, 0, `${label}: found font < 11pt`);
  assert.strictEqual(nonCambria, 0, `${label}: found non-Cambria font`);
  assert.strictEqual(leftAligned, 0, `${label}: found left-aligned paragraphs`);
  assert.strictEqual(leakyTables, 0, `${label}: found leaky layout table borders`);
  console.log(`   ✔ ${label}: Cambria 100% | >=11pt | Justify | 0 leaky layout tables`);
}

async function run() {
  console.log('2. Triggering bootstrap & verifying Paket 1 chronology (Tahap 03-09)...');
  const boot = await makeRequest({ hostname: 'localhost', port: 3456, path: '/api/cakra/bootstrap', method: 'GET' });
  assert.strictEqual(boot.status, 200);

  const getRes = await makeRequest({ hostname: 'localhost', port: 3456, path: '/api/cakra/paket/1', method: 'GET' });
  assert.strictEqual(getRes.status, 200);
  const { paket, tahaps } = getRes.data;
  const byNo = n => tahaps.find(t => Number(t.no_tahap) === n) || {};
  const t6 = byNo(6), t7 = byNo(7), t8 = byNo(8), t9 = byNo(9);

  console.log(`   T06: ${t6.tanggal_dokumen} | ${t6.nomor_dokumen}`);
  console.log(`   T07: ${t7.tanggal_dokumen} | ${t7.nomor_dokumen}`);
  console.log(`   T08: ${t8.tanggal_dokumen} | ${t8.nomor_dokumen} | BA-RDPP: ${t8.no_reviu_dpp}`);
  console.log(`   T09: ${t9.tanggal_dokumen} | ${t9.nomor_dokumen} | BA-NEGO: ${t9.no_ba_nego} | BAHP: ${t9.no_bahp}`);

  assert(t7.tanggal_dokumen >= t6.tanggal_dokumen, 'Tahap 7 date must be >= Tahap 6 date');
  assert(t8.tanggal_dokumen >= t7.tanggal_dokumen, 'Tahap 8 date must be >= Tahap 7 date');
  assert(t9.tanggal_dokumen >= t8.tanggal_dokumen, 'Tahap 9 date must be >= Tahap 8 date');
  assert(t8.nomor_dokumen.includes('/SP-DPP/'), 'Tahap 8 Surat Penyerahan must use /SP-DPP/');
  assert(t8.no_reviu_dpp && t8.no_reviu_dpp.includes('/BA-RDPP/'), 'Tahap 8 must have valid /BA-RDPP/');
  assert(!String(t9.no_bahp).includes('/XI/2026'), 'Tahap 9 no_bahp must NOT have corrupted /XI/2026');
  assert(String(t9.no_bahp).includes('/V/2026'), 'Tahap 9 no_bahp must be in month /V/2026');
  console.log('   ✔ Chronology & official numbers verified 100%!\n');

  console.log('3. Testing POST saves for Tahap 07, 08, and 09...');
  for (const st of [7, 8, 9]) {
    const row = byNo(st);
    const res = await makeRequest({
      hostname: 'localhost',
      port: 3456,
      path: '/api/cakra/paket',
      method: 'POST',
      headers: { 'Content-Type': 'application/json' }
    }, {
      ...paket,
      id: 1,
      stageUpdate: {
        no_tahap: st,
        fase: row.fase || (st === 7 ? 2 : 3),
        nama_tahap: row.nama_tahap,
        nomor_dokumen: row.nomor_dokumen,
        tanggal_dokumen: row.tanggal_dokumen,
        status_tahap: row.status_tahap || 'Selesai',
        link_drive_dokumen: row.link_drive_dokumen,
        catatan_tahap: row.catatan_tahap,
        no_reviu_dpp: row.no_reviu_dpp || paket.no_reviu_dpp,
        no_ba_nego: row.no_ba_nego || paket.no_ba_nego,
        no_bahp: row.no_bahp || paket.no_bahp
      }
    });
    assert.strictEqual(res.status, 200, `POST Tahap ${st} must return 200`);
    assert(res.data.ok, `POST Tahap ${st} ok must be true`);
    console.log(`   ✔ POST Tahap 0${st} saved cleanly (HTTP 200)`);
  }

  console.log('\n4. Auditing Live Word Output XML for Tahap 07, 08, 09...');
  for (const st of [7, 8, 9]) {
    const docxRes = await makeRequest({ hostname: 'localhost', port: 3456, path: `/api/cakra/download/docx/1?tahap=${st}`, method: 'GET' }, null, true);
    assert.strictEqual(docxRes.status, 200);
    await auditWordXml(`Live Word Tahap 0${st}`, docxRes.buffer);
  }

  console.log('\n=== ALL GELOMBANG 3 VERIFICATION TESTS PASSED 100%! ===\n');
}

run().catch(e => { console.error('TEST FAILED:', e); process.exit(1); });
