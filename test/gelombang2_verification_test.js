const assert = require('assert');
const http = require('http');
const fs = require('fs');
const path = require('path');

console.log('=== STARTING GELOMBANG 2 + TAHAP 04 KAK REFINEMENT VERIFICATION TEST ===\n');

// 1. Verify public/pengadaan.js contents
const jsContent = fs.readFileSync(path.join(__dirname, '../public/pengadaan.js'), 'utf8');

console.log('1. Checking public/pengadaan.js fields...');
assert(!jsContent.includes('id="mu_no_sbbk_bmn"'), 'Tahap 4 must NOT contain SBBK input mu_no_sbbk_bmn');
assert(!jsContent.includes('id="mu_tgl_sbbk_bmn"'), 'Tahap 4 must NOT contain SBBK input mu_tgl_sbbk_bmn');
assert(jsContent.includes('id="mu_maksud_tujuan"'), 'Tahap 4 must include mu_maksud_tujuan');
assert(jsContent.includes('id="mu_garansi_purna_jual"'), 'Tahap 4 must include mu_garansi_purna_jual');
assert(jsContent.includes('id="mu_sla_respon"'), 'Tahap 4 must include mu_sla_respon');
assert(jsContent.includes('id="mu_ketentuan_doa"'), 'Tahap 4 must include mu_ketentuan_doa');
assert(jsContent.includes('id="mu_legalitas_lisensi_haki"'), 'Tahap 4 must include mu_legalitas_lisensi_haki');
assert(jsContent.includes('id="mu_green_procurement_k3"'), 'Tahap 4 must include mu_green_procurement_k3');
assert(jsContent.includes('id="mu_pengemasan_pengiriman"'), 'Tahap 4 must include mu_pengemasan_pengiriman');
assert(jsContent.includes('id="mu_ketentuan_uji_fungsi"'), 'Tahap 4 must include mu_ketentuan_uji_fungsi');
assert(jsContent.includes('id="mu_syarat_dokumen_bmn"'), 'Tahap 4 must include mu_syarat_dokumen_bmn');
assert(jsContent.includes('lokasi_server'), 'Tahap 4 must include lokasi_server');
assert(jsContent.includes('lokasi_workstation'), 'Tahap 4 must include lokasi_workstation');
assert(jsContent.includes('no_kk_ap'), 'Tahap 5 must include no_kk_ap');
assert(jsContent.includes('sumber_survei_1'), 'Tahap 5 must include sumber_survei_1');
assert(jsContent.includes('no_kk_hps'), 'Tahap 6 must include no_kk_hps');
assert(jsContent.includes('syncHpsFromTahap5'), 'Tahap 6 must include syncHpsFromTahap5 function');
console.log('   ✔ public/pengadaan.js verified 100%!\n');

// 2. Verify word_engine.js dedicated buildStage4Sections
const weCode = fs.readFileSync(path.join(__dirname, '../src/pengadaan/word_engine.js'), 'utf8');
console.log('2. Checking word_engine.js buildStage4Sections...');
assert(weCode.includes('function buildStage4Sections('), 'word_engine.js must define buildStage4Sections');
assert(weCode.includes('if (stageNo === 4)'), 'buildSectionsForStage must dispatch stageNo === 4');
assert(weCode.includes('outlineLevel: 0'), 'buildStage4Sections must use Word native outlineLevel: 0 for Bab');
assert(weCode.includes('outlineLevel: 1'), 'buildStage4Sections must use Word native outlineLevel: 1 for Sub-Bab');
console.log('   ✔ word_engine.js verified 100%!\n');

function makeRequest(options, postData, binary = false) {
  return new Promise((resolve, reject) => {
    const req = http.request(options, (res) => {
      const chunks = [];
      res.on('data', chunk => chunks.push(chunk));
      res.on('end', () => {
        const buf = Buffer.concat(chunks);
        if (binary) {
          return resolve({ status: res.statusCode, headers: res.headers, buffer: buf });
        }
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

async function runTests() {
  console.log('3. Testing HTTP API & Word KAK Generation on port 3456...');

  const getRes = await makeRequest({ hostname: 'localhost', port: 3456, path: '/api/cakra/paket/1', method: 'GET' });
  assert.strictEqual(getRes.status, 200, 'GET /api/cakra/paket/1 must return 200');
  const basePaket = getRes.data.paket;
  const existingT4 = getRes.data.tahaps.find(t => Number(t.no_tahap) === 4) || {};
  console.log('   ✔ GET /api/cakra/paket/1 returned 200 OK');

  // Update Tahap 4 with clean KAK data (without SBBK), preserving Selesai status & Drive link
  const t4Payload = {
    ...basePaket,
    id: 1,
    stageUpdate: {
      no_tahap: 4,
      fase: 2,
      nama_tahap: existingT4.nama_tahap || 'Penetapan KAK, Spesifikasi Teknis, DED & SMKK (PDN/TKDN)',
      nomor_dokumen: existingT4.nomor_dokumen || '004/SPEK/PBJ-2026-001/PPK-PBJ/KPU-NGW/V/2026',
      tanggal_dokumen: existingT4.tanggal_dokumen || '2026-05-19',
      status_tahap: existingT4.status_tahap || 'Selesai',
      catatan_tahap: 'Penetapan KAK & Spesifikasi Teknis 8 Bab Baku (Non-SBBK pada Tahap 04)',
      link_drive_dokumen: existingT4.link_drive_dokumen || 'https://drive.google.com/drive/folders/1p9l1BNKXVS8tjQ5CxW8TY7Mlmb4gYFDH?usp=drive_link',
      tahap_data: {
        maksud_tujuan: 'Menyediakan perangkat pengolah data dan server operasional berkinerja tinggi guna mendukung pemrosesan data pemilih berkelanjutan (SIDALIH) dan operasional Satker KPU Kabupaten Ngawi TA 2026.',
        dasar_hukum_tambahan: '',
        status_ded_smkk: 'TIDAK DIPERSYARATKAN (N/A) — Sesuai Lampiran II Peraturan LKPP Nomor 3 Tahun 2026, persyaratan Detailed Engineering Design (DED) dan Rancangan Konseptual SMKK tidak dipersyaratkan karena paket ini merupakan Pengadaan Barang.',
        garansi_purna_jual: 'Barang yang diserahkan wajib 100% Baru (Brand New In Box / BNIB) dan dilengkapi garansi resmi pabrikan/distributor tunggal Indonesia minimal 3 (tiga) tahun Layanan di Tempat (3 Years Onsite Service NBD) untuk PC Server Tower serta minimal 1 (satu) tahun Onsite untuk PC Workstation.',
        sla_respon: 'Penyedia wajib merespons aduan gangguan teknis selambat-lambatnya 1 x 24 jam hari kerja; teknisi resmi wajib hadir di lokasi Kantor KPU Kabupaten Ngawi selambat-lambatnya 2 x 24 jam.',
        ketentuan_doa: 'Apabila unit mengalami kerusakan fungsi atau cacat produksi (Dead on Arrival / DOA) dalam kurun waktu 14 (empat belas) hari kalender sejak Berita Acara Uji Fungsi, penyedia wajib melakukan penggantian unit baru (one-to-one unit replacement).',
        legalitas_lisensi_haki: 'Seluruh sistem operasi (Windows Server 2025 Standard dan Windows 11 Pro) wajib lisensi asli (OEM/FPP) teraktivasi resmi secara daring (Anti-Piracy Compliance) serta bebas sengketa HAKI/paten.',
        green_procurement_k3: 'Berpedoman pada Pasal 67 Perpres 46/2025, PSU server bersertifikasi minimal 80 Plus Platinum / Energy Star, kebisingan workstation < 45 dB, dan komponen RoHS Compliant.',
        pengemasan_pengiriman: 'Kemasan 100% baru tersegel pabrik (BNIB) dengan pelindung anti-guncangan dan kedap air. Penyerahan Franco Kantor KPU Kabupaten Ngawi.',
        ketentuan_uji_fungsi: 'Uji fungsi menyeluruh: cek spesifikasi hardware, aktivasi OS asli, konfigurasi RAID mirroring, uji nyala 24 jam bersama Tim Teknis KPU Ngawi.',
        klasifikasi_bmn: 'Aset Tetap Intrakomptabel — Modul Aset Tetap SAKTI (MAK 532111 / PMK 181/PMK.06/2016)',
        penanggung_jawab_bmn: 'Pengelola BMN / Subbagian Keuangan, Umum, dan Logistik (KUL) Satker KPU Kabupaten Ngawi',
        syarat_dokumen_bmn: 'Penyedia wajib menyerahkan daftar Nomor Seri Pabrik (Serial Number) per unit, sertifikat garansi resmi, manual operasional, dan faktur pajak resmi untuk pencatatan NUP SAKTI. Distribusi internal ke unit pengguna (BAST Pemakaian BMN / DBR / KIR) dilakukan pada Tahap 17.',
        lokasi_server: 'Ruang Server & Data Center Lt. 2 KPU Kab. Ngawi (Subbag RENDATIN)',
        lokasi_workstation: 'Ruang Kerja Operator SIDALIH & Logistik (Subbag KUL)'
      }
    }
  };

  const t4Res = await makeRequest({
    hostname: 'localhost',
    port: 3456,
    path: '/api/cakra/paket',
    method: 'POST',
    headers: { 'Content-Type': 'application/json' }
  }, t4Payload);
  assert.strictEqual(t4Res.status, 200, 'POST /api/cakra/paket (Tahap 4) must return 200');
  assert(t4Res.data.ok, 'Response ok must be true for Tahap 4');
  console.log('   ✔ POST Tahap 4 saved cleanly without SBBK fields');

  // Verify persistence
  const verifyRes = await makeRequest({ hostname: 'localhost', port: 3456, path: '/api/cakra/paket/1', method: 'GET' });
  const t4Saved = verifyRes.data.tahaps.find(t => Number(t.no_tahap) === 4);
  assert(!t4Saved.tahap_data.no_sbbk_bmn, 'no_sbbk_bmn must be absent from Tahap 4');
  assert(t4Saved.tahap_data.maksud_tujuan && t4Saved.tahap_data.garansi_purna_jual && t4Saved.tahap_data.green_procurement_k3, 'Full KAK fields must persist');
  console.log('   ✔ Tahap 4 full dynamic KAK fields verified in DB');

  // Generate Word DOCX for Tahap 4
  const docxRes = await makeRequest({
    hostname: 'localhost',
    port: 3456,
    path: '/api/cakra/download/docx/1?tahap=4',
    method: 'GET'
  }, null, true);
  assert.strictEqual(docxRes.status, 200, 'GET /api/cakra/download/docx/1?tahap=4 must return 200');
  assert(docxRes.buffer.length > 10000, 'Generated Word DOCX must be non-trivial (>10KB)');
  const outPath = path.join(__dirname, '../tmp/test_tahap04_kak.docx');
  fs.mkdirSync(path.dirname(outPath), { recursive: true });
  fs.writeFileSync(outPath, docxRes.buffer);
  console.log(`   ✔ Word DOCX Tahap 04 generated (${docxRes.buffer.length} bytes) -> ${outPath}`);

  console.log('\n=== ALL TAHAP 04 REFINEMENT TESTS PASSED 100%! ===\n');
}

runTests().catch(err => {
  console.error('Test Failed:', err);
  process.exit(1);
});
