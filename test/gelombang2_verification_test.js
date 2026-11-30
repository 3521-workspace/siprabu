const assert = require('assert');
const http = require('http');
const fs = require('fs');
const path = require('path');

console.log('=== STARTING GELOMBANG 2 VERIFICATION TEST ===\n');

// 1. Verify public/pengadaan.js contents
const jsContent = fs.readFileSync(path.join(__dirname, '../public/pengadaan.js'), 'utf8');

console.log('1. Checking public/pengadaan.js fields...');
assert(jsContent.includes('no_sbbk_bmn'), 'Tahap 4 must include no_sbbk_bmn');
assert(jsContent.includes('tgl_sbbk_bmn'), 'Tahap 4 must include tgl_sbbk_bmn');
assert(jsContent.includes('lokasi_server'), 'Tahap 4 must include lokasi_server');
assert(jsContent.includes('lokasi_workstation'), 'Tahap 4 must include lokasi_workstation');
assert(jsContent.includes('no_kk_ap'), 'Tahap 5 must include no_kk_ap');
assert(jsContent.includes('sumber_survei_1'), 'Tahap 5 must include sumber_survei_1');
assert(jsContent.includes('no_kk_hps'), 'Tahap 6 must include no_kk_hps');
assert(jsContent.includes('syncHpsFromTahap5'), 'Tahap 6 must include syncHpsFromTahap5 function');
assert(jsContent.includes('140.350.000') || jsContent.includes('140350000'), 'Tahap 6 must include reference HPS Rp 140.350.000');
console.log('   ✔ public/pengadaan.js verified 100%!\n');

// 2. Verify db_pengadaan.js resilience
const dbCode = fs.readFileSync(path.join(__dirname, '../src/pengadaan/db_pengadaan.js'), 'utf8');
console.log('2. Checking db_pengadaan.js resilience...');
assert(dbCode.includes('hasTahapDataJson'), 'db_pengadaan.js must have hasTahapDataJson check');
assert(dbCode.includes('<!--TAHAP_DATA:'), 'db_pengadaan.js must have <!--TAHAP_DATA: fallback');
console.log('   ✔ db_pengadaan.js resilience verified 100%!\n');

// 3. Test HTTP API on localhost:3456
function makeRequest(options, postData) {
  return new Promise((resolve, reject) => {
    const req = http.request(options, (res) => {
      let body = '';
      res.on('data', chunk => body += chunk);
      res.on('end', () => {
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

async function runApiTests() {
  console.log('3. Testing HTTP API endpoints on port 3456 (/api/cakra/paket)...');

  // A. Get Paket 1
  const getRes = await makeRequest({
    hostname: 'localhost',
    port: 3456,
    path: '/api/cakra/paket/1',
    method: 'GET'
  });
  assert.strictEqual(getRes.status, 200, 'GET /api/cakra/paket/1 must return 200');
  const basePaket = getRes.data.paket;
  console.log('   ✔ GET /api/cakra/paket/1 returned 200 OK');

  // B. Save Tahap 4 via POST /api/cakra/paket
  const t4Payload = {
    ...basePaket,
    id: 1,
    stageUpdate: {
      no_tahap: 4,
      fase: 1,
      nama_tahap: 'Penyusunan KAK & Spesifikasi Teknis',
      nomor_dokumen: '004/SPEK/PBJ-2026-001/PPK-PBJ/KPU-NGW/V/2026',
      tanggal_dokumen: '2026-05-19',
      status_tahap: 'Draft',
      catatan_tahap: 'Penyusunan KAK dan SBBK BMN Tahap 4 siap di-QC',
      link_drive_dokumen: 'https://drive.google.com/drive/folders/test-tahap-4',
      tahap_data: {
        no_spek: '004/SPEK/PBJ-2026-001/PPK-PBJ/KPU-NGW/V/2026',
        tgl_spek: '2026-05-19',
        no_sbbk_bmn: '004/SBBK/PBJ-2026-001/BMN-KUL/V/2026',
        tgl_sbbk_bmn: '2026-05-19',
        lokasi_server: 'Ruang Server Data Center Lt. 2 KPU Ngawi (Subbag RENDATIN)',
        lokasi_workstation: 'Ruang Kerja Operator SIDALIH KPU Ngawi (Subbag KUL)'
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
  console.log('   ✔ POST Tahap 4 saved successfully without database errors');

  // C. Save Tahap 5 via POST /api/cakra/paket
  const t5Payload = {
    ...basePaket,
    id: 1,
    stageUpdate: {
      no_tahap: 5,
      fase: 1,
      nama_tahap: 'Analisa Pasar & Penilaian E-Katalog',
      nomor_dokumen: '005/AP/PBJ-2026-001/PPK-PBJ/KPU-NGW/V/2026',
      tanggal_dokumen: '2026-05-20',
      status_tahap: 'Draft',
      catatan_tahap: 'Analisa Pasar 3 Vendor E-Katalog Tahap 5',
      link_drive_dokumen: 'https://drive.google.com/drive/folders/test-tahap-5',
      tahap_data: {
        no_ba_ap: '005/AP/PBJ-2026-001/PPK-PBJ/KPU-NGW/V/2026',
        tgl_ba_ap: '2026-05-20',
        no_kk_ap: '005/KK-AP/PBJ-2026-001/PPK-PBJ/KPU-NGW/V/2026',
        tgl_kk_ap: '2026-05-20',
        vendor_terpilih: 'CV. GRAFIKA PRATAMA',
        total_estimasi_pasar: 140350000,
        potensi_efisiensi_rp: 4650000,
        potensi_efisiensi_persen: '3.21%'
      }
    }
  };
  const t5Res = await makeRequest({
    hostname: 'localhost',
    port: 3456,
    path: '/api/cakra/paket',
    method: 'POST',
    headers: { 'Content-Type': 'application/json' }
  }, t5Payload);
  assert.strictEqual(t5Res.status, 200, 'POST /api/cakra/paket (Tahap 5) must return 200');
  assert(t5Res.data.ok, 'Response ok must be true for Tahap 5');
  console.log('   ✔ POST Tahap 5 saved successfully without database errors');

  // D. Save Tahap 6 via POST /api/cakra/paket
  const t6Payload = {
    ...basePaket,
    id: 1,
    nilai_hps: 140350000,
    stageUpdate: {
      no_tahap: 6,
      fase: 1,
      nama_tahap: 'Penyusunan & Penetapan HPS',
      nomor_dokumen: '006/HPS/PBJ-2026-001/PPK-PBJ/KPU-NGW/V/2026',
      tanggal_dokumen: '2026-05-20',
      status_tahap: 'Draft',
      catatan_tahap: 'Penetapan HPS Rp 140.350.000 Tahap 6',
      link_drive_dokumen: 'https://drive.google.com/drive/folders/test-tahap-6',
      tahap_data: {
        no_ba_hps: '006/HPS/PBJ-2026-001/PPK-PBJ/KPU-NGW/V/2026',
        tgl_ba_hps: '2026-05-20',
        no_kk_hps: '006/KK-HPS/PBJ-2026-001/PPK-PBJ/KPU-NGW/V/2026',
        tgl_kk_hps: '2026-05-20',
        total_hps: 140350000,
        efisiensi_anggaran_rp: 4650000,
        efisiensi_anggaran_persen: '3.21%'
      }
    }
  };
  const t6Res = await makeRequest({
    hostname: 'localhost',
    port: 3456,
    path: '/api/cakra/paket',
    method: 'POST',
    headers: { 'Content-Type': 'application/json' }
  }, t6Payload);
  assert.strictEqual(t6Res.status, 200, 'POST /api/cakra/paket (Tahap 6) must return 200');
  assert(t6Res.data.ok, 'Response ok must be true for Tahap 6');
  console.log('   ✔ POST Tahap 6 saved successfully without database errors');

  // E. Verify data retrieved back
  const verifyRes = await makeRequest({
    hostname: 'localhost',
    port: 3456,
    path: '/api/cakra/paket/1',
    method: 'GET'
  });
  const t4 = verifyRes.data.tahaps.find(t => Number(t.no_tahap) === 4);
  const t5 = verifyRes.data.tahaps.find(t => Number(t.no_tahap) === 5);
  const t6 = verifyRes.data.tahaps.find(t => Number(t.no_tahap) === 6);

  assert(t4.tahap_data && t4.tahap_data.no_sbbk_bmn, 'Tahap 4 data must persist');
  assert(t5.tahap_data && t5.tahap_data.no_kk_ap, 'Tahap 5 data must persist');
  assert(t6.tahap_data && t6.tahap_data.no_kk_hps, 'Tahap 6 data must persist');
  console.log('   ✔ Data persistence verified for Tahap 4, 5, and 6!');

  console.log('\n=== ALL GELOMBANG 2 VERIFICATION TESTS PASSED 100%! ===\n');
}

runApiTests().catch(err => {
  console.error('Test Failed:', err);
  process.exit(1);
});
