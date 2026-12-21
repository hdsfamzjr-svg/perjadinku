/**
 * =========================================================================
 * PERJADINKU — Sistem Informasi Administrasi Perjalanan Dinas (Multi Tahun)
 * Backend: Google Apps Script (Code.gs) + Google Spreadsheet Database
 * Versi 2.0: RBAC Ketat, Isolasi Data Antaroperator, Identitas Instansi,
 *            Audit Trail, Migrasi Otomatis Tanpa Hapus Data Lama
 * =========================================================================
 * PETUNJUK SINGKAT:
 * 1. Buka project Google Apps Script Anda di script.google.com
 * 2. Ganti isi Code.gs dengan file ini
 * 3. Ganti isi Index.html dengan file Index.html terbaru
 * 4. Jalankan fungsi "setupDatabase" (aman untuk database baru maupun lama;
 *    otomatis menambah kolom created_by/operator_name/updated_by & sheet Audit_Logs)
 * 5. Deploy -> Manage deployments -> Edit -> Version: New version -> Deploy
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 6. Login default:
 *    - Admin      : admin / dkpg2027
 *    - Operator 1 : operator1 / op12027
 *    - Operator 2 : operator2 / op22027
 *    - Operator   : operator / op2027
 * =========================================================================
 */

const APP_CONFIG = {
  APP_NAME: 'PERJADINKU',
  DB_NAME: 'DB_PERJADINKU_2027_2030',
  ASSETS_FOLDER_NAME: 'PERJADINKU_Assets',
  PROP_SS_ID: 'PERDIN_SPREADSHEET_ID', // Pertahankan key lama agar database existing tetap terhubung
  PASSWORD_SALT: 'DKPG_PB_2027_SALT_', // Pertahankan salt lama agar password existing tetap valid
  SESSION_TTL_SECONDS: 21600, // 6 jam
  YEARS: [2027, 2028, 2029, 2030]
};

const SHEETS = {
  PENGATURAN: 'Pengaturan',
  USERS: 'Users',
  PEGAWAI: 'Pegawai',
  SPT: 'SPT',
  SPPD: 'SPPD',
  VISUM: 'Visum',
  LAPORAN_PERJALANAN: 'Laporan_Perjalanan',
  LAPORAN_DINAS_LUAR: 'Laporan_Dinas_Luar',
  KWITANSI: 'Kwitansi',
  AUDIT_LOGS: 'Audit_Logs'
};

/**
 * Entry point Web App
 */
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('PERJADINKU — Sistem Informasi Administrasi Perjalanan Dinas')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * =========================================================================
 * 1. SETUP & MIGRASI DATABASE (AMAN UNTUK DATABASE BARU MAUPUN LAMA)
 * =========================================================================
 */

/**
 * JSON API Bridge untuk domain eksternal (POST text/plain -> bebas CORS preflight)
 * Memungkinkan index.html di domain sendiri terhubung langsung ke Google Spreadsheet.
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const fn = String(body.fn || '');
    const args = Array.isArray(body.args) ? body.args : [];

    // Health check endpoint dari layar konfigurasi domain
    if (fn === 'ping') {
      return jsonOut_({ ok: true, result: { success: true, app: APP_CONFIG.APP_NAME, time: new Date().toISOString() } });
    }

    const ALLOWED = {
      loginUser: loginUser,
      logoutUser: logoutUser,
      getAppData: getAppData,
      saveSettings: saveSettings,
      uploadIdentityAsset: uploadIdentityAsset,
      saveUserAccount: saveUserAccount,
      deleteUserAccount: deleteUserAccount,
      changeMyPassword: changeMyPassword,
      savePegawai: savePegawai,
      deletePegawai: deletePegawai,
      saveSPT: saveSPT,
      deleteSPT: deleteSPT,
      saveSPPD: saveSPPD,
      deleteSPPD: deleteSPPD,
      saveVisum: saveVisum,
      deleteVisum: deleteVisum,
      saveLaporanPerjalanan: saveLaporanPerjalanan,
      deleteLaporanPerjalanan: deleteLaporanPerjalanan,
      saveLaporanDinasLuar: saveLaporanDinasLuar,
      deleteLaporanDinasLuar: deleteLaporanDinasLuar,
      saveKwitansi: saveKwitansi,
      deleteKwitansi: deleteKwitansi
    };

    if (!Object.prototype.hasOwnProperty.call(ALLOWED, fn)) {
      return jsonOut_({ ok: false, error: 'Fungsi API tidak diizinkan: ' + fn });
    }

    const result = ALLOWED[fn].apply(null, args);
    return jsonOut_({ ok: true, result: result });
  } catch (err) {
    return jsonOut_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function setupDatabase() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty(APP_CONFIG.PROP_SS_ID);
  let ss = null;

  if (ssId) {
    try {
      ss = SpreadsheetApp.openById(ssId);
    } catch (err) {
      ss = null;
    }
  }

  if (!ss) {
    ss = SpreadsheetApp.create(APP_CONFIG.DB_NAME);
    ssId = ss.getId();
    props.setProperty(APP_CONFIG.PROP_SS_ID, ssId);
  }

  const schemas = {
    [SHEETS.PENGATURAN]: {
      color: '#14532d',
      headers: ['key', 'value', 'keterangan']
    },
    [SHEETS.USERS]: {
      color: '#1e3a8a',
      headers: ['id', 'username', 'password_hash', 'nama_lengkap', 'nip', 'role', 'status', 'created_at']
    },
    [SHEETS.PEGAWAI]: {
      color: '#0f766e',
      headers: [
        'id', 'nama', 'nip', 'pangkat_golongan', 'jabatan', 'unit_kerja',
        'is_atasan', 'is_kepala', 'is_plt_kepala', 'is_bendahara', 'is_keuangan', 'aktif',
        'created_by'
      ]
    },
    [SHEETS.SPT]: {
      color: '#166534',
      headers: [
        'id', 'tahun', 'nomor_urut', 'nomor_spt', 'tanggal_spt',
        'dasar', 'dari', 'pegawai_json', 'maksud_kegiatan', 'tempat_tujuan',
        'lama_hari', 'tanggal_berangkat', 'tanggal_kembali', 'mata_anggaran',
        'penandatangan_id', 'status', 'created_at', 'created_by', 'operator_name', 'updated_by', 'updated_at'
      ]
    },
    [SHEETS.SPPD]: {
      color: '#15803d',
      headers: [
        'id', 'tahun', 'spt_id', 'nomor_urut', 'nomor_sppd', 'tanggal_sppd',
        'pegawai_id', 'pegawai_nama', 'pegawai_nip', 'pegawai_pangkat', 'pegawai_jabatan',
        'tingkat_biaya', 'maksud_perjalanan', 'alat_angkutan', 'tempat_berangkat',
        'tempat_tujuan', 'lama_hari', 'tanggal_berangkat', 'tanggal_kembali',
        'pengikut_json', 'skpd', 'mata_anggaran', 'keterangan_lain',
        'penandatangan_id', 'status', 'created_at', 'created_by', 'operator_name', 'updated_by', 'updated_at'
      ]
    },
    [SHEETS.VISUM]: {
      color: '#0369a1',
      headers: [
        'id', 'tahun', 'sppd_id', 'nomor_sppd',
        'visum_1_dari', 'visum_1_ke', 'visum_1_tgl', 'visum_1_jabatan_atas', 'visum_1_jabatan_bawah', 'visum_1_pejabat', 'visum_1_pangkat', 'visum_1_nip',
        'visum_2_tiba', 'visum_2_tgl', 'visum_2_pejabat', 'visum_2_nip',
        'visum_3_dari', 'visum_3_ke', 'visum_3_tgl', 'visum_3_pejabat', 'visum_3_nip',
        'visum_4_tiba', 'visum_4_tgl', 'visum_4_pejabat', 'visum_4_nip',
        'visum_5_dari', 'visum_5_ke', 'visum_5_tgl', 'visum_5_pejabat', 'visum_5_nip',
        'visum_6_tiba', 'visum_6_tgl', 'visum_6_pejabat_id',
        'catatan_lain', 'updated_at', 'created_by', 'operator_name', 'updated_by'
      ]
    },
    [SHEETS.LAPORAN_PERJALANAN]: {
      color: '#b45309',
      headers: [
        'id', 'tahun', 'sppd_id', 'nomor_sppd', 'tanggal_sppd',
        'pegawai_id', 'pegawai_nama', 'pegawai_nip', 'pegawai_pangkat', 'pegawai_jabatan',
        'maksud_perjalanan', 'tempat_tujuan',
        'tiket_pergi', 'tiket_pulang', 'transport_lokal', 'transport_darat', 'hotel',
        'jumlah_total', 'keterangan_lain', 'tanggal_laporan', 'tanggal_diterima',
        'keuangan_id', 'updated_at', 'created_by', 'operator_name', 'updated_by'
      ]
    },
    [SHEETS.LAPORAN_DINAS_LUAR]: {
      color: '#7c2d12',
      headers: [
        'id', 'tahun', 'sppd_id', 'nomor_spt', 'nomor_sppd',
        'pegawai_id', 'atasan_id', 'dasar', 'dalam_rangka', 'tempat_tujuan',
        'lama_hari', 'tanggal_berangkat', 'tanggal_kembali',
        'hasil_kegiatan_json', 'kendala_json', 'tindak_lanjut_json', 'bukti_dukung_json',
        'tanggal_laporan', 'updated_at', 'created_by', 'operator_name', 'updated_by'
      ]
    },
    [SHEETS.KWITANSI]: {
      color: '#4c1d95',
      headers: [
        'id', 'tahun', 'sppd_id', 'nomor_rekening', 'nomor_kwitansi',
        'terima_dari', 'untuk_pengeluaran',
        'uang_harian_rate', 'uang_harian_hari', 'uang_harian_total',
        'biaya_transportasi', 'penginapan_rate', 'penginapan_malam', 'penginapan_total',
        'uang_representasi', 'biaya_taksi', 'total_bayar', 'terbilang',
        'tanggal_kwitansi', 'pegawai_id', 'kpa_id', 'bendahara_id',
        'status_bayar', 'updated_at', 'created_by', 'operator_name', 'updated_by'
      ]
    },
    [SHEETS.AUDIT_LOGS]: {
      color: '#334155',
      headers: ['id', 'timestamp', 'user_id', 'username', 'nama_lengkap', 'role', 'action', 'module', 'record_id', 'description']
    }
  };

  Object.keys(schemas).forEach(sheetName => {
    let sh = ss.getSheetByName(sheetName);
    const cfg = schemas[sheetName];
    if (!sh) {
      sh = ss.insertSheet(sheetName);
    }
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, cfg.headers.length).setValues([cfg.headers]);
      sh.getRange(1, 1, 1, cfg.headers.length)
        .setBackground(cfg.color)
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setVerticalAlignment('middle');
      sh.setFrozenRows(1);
      sh.setRowHeight(1, 30);
    } else {
      // Migrasi aman: tambahkan header kolom baru yang belum ada di kanan tanpa menghapus data lama
      const existingHeaders = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
      const missing = cfg.headers.filter(h => existingHeaders.indexOf(h) === -1);
      if (missing.length > 0) {
        const startCol = existingHeaders.length + 1;
        sh.getRange(1, startCol, 1, missing.length).setValues([missing]);
        sh.getRange(1, startCol, 1, missing.length)
          .setBackground(cfg.color)
          .setFontColor('#ffffff')
          .setFontWeight('bold')
          .setVerticalAlignment('middle');
      }
    }
  });

  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) {
    try { ss.deleteSheet(defaultSheet); } catch (e) {}
  }

  seedPengaturan_(ss);
  seedUsers_(ss);
  seedPegawai_(ss);
  seedSampleData2027_(ss);

  const url = ss.getUrl();
  Logger.log('✅ SETUP / MIGRASI PERJADINKU SELESAI!');
  Logger.log('Spreadsheet ID  : ' + ssId);
  Logger.log('URL Spreadsheet : ' + url);
  Logger.log('Admin           : admin / dkpg2027');
  Logger.log('Operator 1      : operator1 / op12027');
  Logger.log('Operator 2      : operator2 / op22027');

  return {
    success: true,
    spreadsheetId: ssId,
    spreadsheetUrl: url,
    message: 'Database PERJADINKU siap digunakan!'
  };
}

function seedPengaturan_(ss) {
  const sh = ss.getSheetByName(SHEETS.PENGATURAN);
  const existingKeys = sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]))
    : [];

  const defaults = [
    ['app_name', 'PERJADINKU', 'Nama aplikasi'],
    ['nama_pemda', 'PEMERINTAH PROVINSI PAPUA BARAT', 'Baris 1 Kop Surat'],
    ['nama_dinas', 'DINAS KETAHANAN PANGAN', 'Baris 2 Kop Surat'],
    ['alamat_dinas', 'Jalan Brigadir Jenderal Marinir Abraham O. Atururi, Arfai Manokwari Papua Barat', 'Alamat pada Kop Surat'],
    ['kota_surat', 'Manokwari', 'Kota tempat penerbitan surat'],
    ['skpd_nama', 'Dinas Ketahanan Pangan Provinsi Papua Barat', 'Nama SKPD lengkap'],
    ['pa_jabatan', 'Kepala Dinas Ketahanan Pangan Provinsi Papua Barat', 'Jabatan Pengguna Anggaran'],
    ['kode_spt_prefix', '800.1.11.1/', 'Prefix nomor SPT'],
    ['kode_spt_suffix', '/SPT/DKPG-PB/', 'Suffix nomor SPT (diikuti tahun)'],
    ['kode_sppd_prefix', '000.1.2.3/', 'Prefix nomor SPPD'],
    ['kode_sppd_suffix', '/SPPD/DKPG-PB/', 'Suffix nomor SPPD (diikuti tahun)'],
    ['kode_kwitansi_suffix', '/BKT-TU/KEAMANAN/DKPG-PB/', 'Suffix nomor Kwitansi (diikuti tahun)'],
    ['no_rekening_default', '5.1.02.04.001.00001', 'Nomor rekening belanja perjalanan dinas'],
    ['tahun_aktif_default', String(new Date().getFullYear()), 'Tahun anggaran default aplikasi'],
    ['logo_url', '', 'URL/Data logo resmi instansi'],
    ['logo_width', '62', 'Lebar logo pada kop surat (px)'],
    ['logo_align', 'left', 'Perataan logo (left/center/right)'],
    ['kop_mode', 'standard', 'Mode kop surat: standard (logo+teks) atau image (gambar kop penuh)'],
    ['kop_image_url', '', 'URL/Data gambar kop surat penuh'],
    ['kop_height', '95', 'Tinggi gambar kop surat penuh (px)'],
    ['kop_align', 'center', 'Perataan teks kop surat (center/left)'],
    ['doc_orientation', 'portrait', 'Orientasi default cetak dokumen (portrait/landscape)']
  ];

  const toAdd = defaults.filter(d => existingKeys.indexOf(d[0]) === -1);
  if (toAdd.length > 0) {
    sh.getRange(sh.getLastRow() + 1, 1, toAdd.length, 3).setValues(toAdd);
  }
}

function seedUsers_(ss) {
  const sh = ss.getSheetByName(SHEETS.USERS);
  const existingUsernames = sh.getLastRow() > 1
    ? sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]).toLowerCase())
    : [];

  const now = new Date().toISOString();
  const candidates = [
    ['USR-001', 'admin', hashPassword_('dkpg2027'), 'Administrator PERJADINKU', '-', 'ADMIN', 'AKTIF', now],
    ['USR-002', 'operator', hashPassword_('op2027'), 'Operator Perjalanan Dinas', '-', 'OPERATOR', 'AKTIF', now],
    ['USR-003', 'operator1', hashPassword_('op12027'), 'Operator 1', '-', 'OPERATOR', 'AKTIF', now],
    ['USR-004', 'operator2', hashPassword_('op22027'), 'Operator 2', '-', 'OPERATOR', 'AKTIF', now]
  ];

  const toAdd = candidates.filter(u => existingUsernames.indexOf(u[1]) === -1);
  if (toAdd.length > 0) {
    sh.getRange(sh.getLastRow() + 1, 1, toAdd.length, 8).setValues(toAdd);
  }
}

function seedPegawai_(ss) {
  const sh = ss.getSheetByName(SHEETS.PEGAWAI);
  if (sh.getLastRow() > 1) return;

  const rows = [
    ['PEG-001', 'NENCY TITTY LIDYA WYZER, S.H.,M.M', '19680708 199003 2 003', 'Pembina Utama Muda (IV/c)', 'Plt. KEPALA DINAS', 'Dinas Ketahanan Pangan', 'TIDAK', 'TIDAK', 'YA', 'TIDAK', 'TIDAK', 'YA', 'USR-001'],
    ['PEG-002', 'AGUS SUSILO, S.P.,M.M', '19810824 200909 1 002', 'Pembina (IV/a)', 'Kasubbag Program', 'Dinas Ketahanan Pangan', 'YA', 'TIDAK', 'TIDAK', 'TIDAK', 'TIDAK', 'YA', 'USR-001'],
    ['PEG-003', 'DESSY DORA MEIDODGA, S.P', '19870803 201412 2 001', 'Penata Muda Tk.I (III/b)', 'Bendahara Pengeluaran', 'Dinas Ketahanan Pangan', 'TIDAK', 'TIDAK', 'TIDAK', 'YA', 'TIDAK', 'YA', 'USR-001'],
    ['PEG-004', 'ELLY MANDACAN, S.Sos', '19900417 201412 1 001', 'Penata Muda (III/a)', 'Keuangan SKPD', 'Dinas Ketahanan Pangan', 'TIDAK', 'TIDAK', 'TIDAK', 'TIDAK', 'YA', 'YA', 'USR-001'],
    ['PEG-005', 'SELVIANI SUMALONG, S.Farm', '19910912 202607 2 001', 'Penata Muda (III/a)', 'Staf Subbag Program', 'Dinas Ketahanan Pangan', 'TIDAK', 'TIDAK', 'TIDAK', 'TIDAK', 'TIDAK', 'YA', 'USR-001']
  ];
  sh.getRange(2, 1, rows.length, 13).setValues(rows);
  sh.autoResizeColumns(1, 13);
}

function seedSampleData2027_(ss) {
  const sptSh = ss.getSheetByName(SHEETS.SPT);
  if (sptSh.getLastRow() > 1) return;

  const now = new Date().toISOString();
  const sptId = 'SPT-2027-001';
  const sppdId = 'SPPD-2027-001';

  upsertRow_(ss, SHEETS.SPT, {
    id: sptId, tahun: 2027, nomor_urut: '001', nomor_spt: '800.1.11.1/001/SPT/DKPG-PB/2027', tanggal_spt: '2027-01-12',
    dasar: 'Dokumen Pelaksanaan Anggaran (DPA) T.A 2027',
    dari: 'Kepala Dinas Ketahanan Pangan Provinsi Papua Barat',
    pegawai_json: JSON.stringify(['PEG-005']),
    maksud_kegiatan: 'Dalam rangka melakukan pengambilan data pelaku usaha (Post Market) Pangan Segar Asal Tumbuhan (PSAT) di Kab. Manokwari Selatan',
    tempat_tujuan: 'Kab. Manokwari Selatan',
    lama_hari: 5, tanggal_berangkat: '2027-01-13', tanggal_kembali: '2027-01-17',
    mata_anggaran: 'DPA Dinas Ketahanan Pangan Provinsi Papua Barat T.A 2027',
    penandatangan_id: 'PEG-001', status: 'AKTIF', created_at: now, created_by: 'USR-003', operator_name: 'Operator 1', updated_by: 'USR-003', updated_at: now
  });

  upsertRow_(ss, SHEETS.SPPD, {
    id: sppdId, tahun: 2027, spt_id: sptId, nomor_urut: '001', nomor_sppd: '000.1.2.3/001/SPPD/DKPG-PB/2027', tanggal_sppd: '2027-01-12',
    pegawai_id: 'PEG-005', pegawai_nama: 'SELVIANI SUMALONG, S.Farm', pegawai_nip: '19910912 202607 2 001', pegawai_pangkat: 'Penata Muda (III/a)', pegawai_jabatan: 'Staf Subbag Program',
    tingkat_biaya: '-',
    maksud_perjalanan: 'Dalam rangka melakukan pengambilan data pelaku usaha (Post Market) Pangan Segar Asal Tumbuhan (PSAT) di Kab. Manokwari Selatan.',
    alat_angkutan: 'Transportasi Darat', tempat_berangkat: 'Manokwari', tempat_tujuan: 'Manokwari Selatan',
    lama_hari: 5, tanggal_berangkat: '2027-01-13', tanggal_kembali: '2027-01-17',
    pengikut_json: '[]', skpd: 'Dinas Ketahanan Pangan Provinsi Papua Barat',
    mata_anggaran: 'DPA Dinas Ketahanan Pangan Provinsi Papua Barat Tahun Anggaran 2027.',
    keterangan_lain: 'Membawa perlengkapan seperlunya dan diberikan uang harian.',
    penandatangan_id: 'PEG-001', status: 'AKTIF', created_at: now, created_by: 'USR-003', operator_name: 'Operator 1', updated_by: 'USR-003', updated_at: now
  });

  upsertRow_(ss, SHEETS.VISUM, {
    id: 'VSM-2027-001', tahun: 2027, sppd_id: sppdId, nomor_sppd: '000.1.2.3/001/SPPD/DKPG-PB/2027',
    visum_1_dari: 'Manokwari', visum_1_ke: 'Manokwari Selatan', visum_1_tgl: '2027-01-13',
    visum_1_jabatan_atas: 'Kepala Sub Bagian Program', visum_1_jabatan_bawah: 'Selaku PEJABAT PELAKSANA TEKNIS KEGIATAN',
    visum_1_pejabat: 'AGUS SUSILO, S.P.,M.M', visum_1_pangkat: 'Pembina (IV/a)', visum_1_nip: '19810824 200909 1 002',
    visum_2_tiba: 'Manokwari Selatan', visum_2_tgl: '2027-01-13', visum_2_pejabat: '', visum_2_nip: '',
    visum_3_dari: 'Manokwari Selatan', visum_3_ke: 'Manokwari', visum_3_tgl: '2027-01-17', visum_3_pejabat: '', visum_3_nip: '',
    visum_4_tiba: '', visum_4_tgl: '', visum_4_pejabat: '', visum_4_nip: '',
    visum_5_dari: '', visum_5_ke: '', visum_5_tgl: '', visum_5_pejabat: '', visum_5_nip: '',
    visum_6_tiba: 'Manokwari', visum_6_tgl: '2027-01-17', visum_6_pejabat_id: 'PEG-001',
    catatan_lain: '', updated_at: now, created_by: 'USR-003', operator_name: 'Operator 1', updated_by: 'USR-003'
  });

  upsertRow_(ss, SHEETS.LAPORAN_PERJALANAN, {
    id: 'LPD-2027-001', tahun: 2027, sppd_id: sppdId, nomor_sppd: '000.1.2.3/001/SPPD/DKPG-PB/2027', tanggal_sppd: '2027-01-12',
    pegawai_id: 'PEG-005', pegawai_nama: 'SELVIANI SUMALONG, S.Farm', pegawai_nip: '19910912 202607 2 001', pegawai_pangkat: 'Penata Muda (III/a)', pegawai_jabatan: 'Staf Subbag Program',
    maksud_perjalanan: 'Dalam rangka melakukan pengambilan data pelaku usaha (Post Market) Pangan Segar Asal Tumbuhan (PSAT) di Kab. Manokwari Selatan.',
    tempat_tujuan: 'Manokwari Selatan',
    tiket_pergi: 0, tiket_pulang: 0, transport_lokal: 0, transport_darat: 1500000, hotel: 2220000, jumlah_total: 3720000,
    keterangan_lain: '', tanggal_laporan: '2027-01-18', tanggal_diterima: '2027-01-18', keuangan_id: 'PEG-004',
    updated_at: now, created_by: 'USR-003', operator_name: 'Operator 1', updated_by: 'USR-003'
  });

  upsertRow_(ss, SHEETS.LAPORAN_DINAS_LUAR, {
    id: 'LDL-2027-001', tahun: 2027, sppd_id: sppdId, nomor_spt: '800.1.11.1/001/SPT/DKPG-PB/2027', nomor_sppd: '000.1.2.3/001/SPPD/DKPG-PB/2027',
    pegawai_id: 'PEG-005', atasan_id: 'PEG-002', dasar: 'Dokumen Pelaksanaan Anggaran (DPA) T.A 2027',
    dalam_rangka: 'Dalam rangka melakukan pengambilan data pelaku usaha (Post Market) Pangan Segar Asal Tumbuhan (PSAT) di Kab. Manokwari Selatan.',
    tempat_tujuan: 'Manokwari Selatan', lama_hari: 5, tanggal_berangkat: '2027-01-13', tanggal_kembali: '2027-01-17',
    hasil_kegiatan_json: JSON.stringify(['Terkumpulnya data pelaku usaha Pangan Segar Asal Tumbuhan (PSAT) di Kab. Manokwari Selatan.']),
    kendala_json: JSON.stringify(['Tidak ada kendala']),
    tindak_lanjut_json: JSON.stringify(['Laporan disampaikan kepada pimpinan.']),
    bukti_dukung_json: JSON.stringify({ spt: true, sppd_visum: true, tiket: false, boarding_pass: false, bill_hotel: true, foto: true, scan_pdf: true }),
    tanggal_laporan: '2027-01-18', updated_at: now, created_by: 'USR-003', operator_name: 'Operator 1', updated_by: 'USR-003'
  });

  upsertRow_(ss, SHEETS.KWITANSI, {
    id: 'KWT-2027-001', tahun: 2027, sppd_id: sppdId, nomor_rekening: '5.1.02.04.001.00001', nomor_kwitansi: '001/BKT-TU/KEAMANAN/DKPG-PB/2027',
    terima_dari: 'Bendahara Pengeluaran Dinas Ketahanan Pangan',
    untuk_pengeluaran: 'Belanja perjalanan dinas Manokwari – Manokwari Selatan (PP). Dalam rangka melakukan pengambilan data pelaku usaha (Post Market) Pangan Segar Asal Tumbuhan (PSAT) di Kab. Manokwari Selatan, dengan rincian :',
    uang_harian_rate: 480000, uang_harian_hari: 5, uang_harian_total: 2400000,
    biaya_transportasi: 1500000, penginapan_rate: 555000, penginapan_malam: 4, penginapan_total: 2220000,
    uang_representasi: 0, biaya_taksi: 0, total_bayar: 6120000, terbilang: terbilangRupiah_(6120000),
    tanggal_kwitansi: '2027-01-18', pegawai_id: 'PEG-005', kpa_id: 'PEG-001', bendahara_id: 'PEG-003',
    status_bayar: 'LUNAS', updated_at: now, created_by: 'USR-003', operator_name: 'Operator 1', updated_by: 'USR-003'
  });
}

/**
 * =========================================================================
 * 2. AUTENTIKASI, RBAC & AUDIT TRAIL
 * =========================================================================
 */
function hashPassword_(plain) {
  const raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    APP_CONFIG.PASSWORD_SALT + String(plain || '')
  );
  return raw.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

function isAdmin_(user) {
  return String((user && user.role) || '').toUpperCase() === 'ADMIN';
}

function loginUser(username, password) {
  try {
    const ss = getSS_();
    const users = readSheetObjects_(ss, SHEETS.USERS);
    const uname = String(username || '').trim().toLowerCase();
    const hash = hashPassword_(String(password || ''));

    const found = users.find(u =>
      String(u.username || '').trim().toLowerCase() === uname &&
      String(u.password_hash || '') === hash &&
      String(u.status || 'AKTIF').toUpperCase() === 'AKTIF'
    );

    if (!found) {
      return { success: false, message: 'Username atau password salah, atau akun tidak aktif.' };
    }

    const token = Utilities.getUuid();
    const sessionData = {
      id: found.id,
      username: found.username,
      nama_lengkap: found.nama_lengkap,
      nip: found.nip,
      role: String(found.role || 'OPERATOR').toUpperCase()
    };
    CacheService.getScriptCache().put('SESSION_' + token, JSON.stringify(sessionData), APP_CONFIG.SESSION_TTL_SECONDS);
    logAudit_(ss, sessionData, 'LOGIN', 'AUTH', found.id, 'Login berhasil ke PERJADINKU');

    return {
      success: true,
      token: token,
      user: sessionData
    };
  } catch (err) {
    return { success: false, message: 'Gagal login: ' + err.message };
  }
}

function logoutUser(token) {
  if (token) {
    try {
      const s = checkSession(token);
      if (s.valid) {
        logAudit_(getSS_(), s.user, 'LOGOUT', 'AUTH', s.user.id, 'Logout dari PERJADINKU');
      }
    } catch (e) {}
    CacheService.getScriptCache().remove('SESSION_' + token);
  }
  return { success: true };
}

function checkSession(token) {
  if (!token) return { valid: false };
  const raw = CacheService.getScriptCache().get('SESSION_' + token);
  if (!raw) return { valid: false };
  return { valid: true, user: JSON.parse(raw) };
}

function requireAuth_(token) {
  const s = checkSession(token);
  if (!s.valid) {
    throw new Error('SESI_HABIS: Silakan login kembali.');
  }
  return s.user;
}

function requireAdmin_(token) {
  const user = requireAuth_(token);
  if (!isAdmin_(user)) {
    throw new Error('AKSES_DITOLAK: Fitur ini khusus Admin PERJADINKU.');
  }
  return user;
}

/**
 * Validasi ketat kepemilikan data antaroperator di sisi server
 */
function assertOwnerOrAdmin_(ss, sheetName, recordId, user) {
  if (!recordId || isAdmin_(user)) return null;
  const rows = readSheetObjects_(ss, sheetName);
  const existing = rows.find(r => String(r.id) === String(recordId));
  if (!existing) return null;
  if (String(existing.created_by || '') !== String(user.id)) {
    throw new Error('AKSES_DITOLAK: Anda tidak berhak mengakses atau mengubah data milik Operator lain.');
  }
  return existing;
}

function filterOwned_(rows, user) {
  if (isAdmin_(user)) return rows;
  return rows.filter(r => String(r.created_by || '') === String(user.id));
}

function logAudit_(ss, user, action, moduleName, recordId, description) {
  try {
    const sh = ss.getSheetByName(SHEETS.AUDIT_LOGS);
    if (!sh) return;
    sh.appendRow([
      generateId_('LOG'),
      new Date().toISOString(),
      user ? user.id : '-',
      user ? user.username : '-',
      user ? user.nama_lengkap : '-',
      user ? user.role : '-',
      action,
      moduleName,
      recordId || '-',
      description || ''
    ]);
  } catch (e) {}
}

function changeMyPassword(token, oldPassword, newPassword) {
  const user = requireAuth_(token);
  if (!newPassword || String(newPassword).length < 4) {
    return { success: false, message: 'Password baru minimal 4 karakter.' };
  }
  const ss = getSS_();
  const sh = ss.getSheetByName(SHEETS.USERS);
  const rows = readSheetObjects_(ss, SHEETS.USERS);
  const idx = rows.findIndex(r => r.id === user.id);
  if (idx === -1) return { success: false, message: 'User tidak ditemukan.' };
  if (rows[idx].password_hash !== hashPassword_(oldPassword)) {
    return { success: false, message: 'Password lama tidak sesuai.' };
  }
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const colHash = headers.indexOf('password_hash') + 1;
  sh.getRange(idx + 2, colHash).setValue(hashPassword_(newPassword));
  logAudit_(ss, user, 'UPDATE', 'PASSWORD', user.id, 'Mengganti password akun sendiri');
  return { success: true, message: 'Password berhasil diperbarui.' };
}

/**
 * =========================================================================
 * 3. BOOTSTRAP DATA (TERISOLASI PER OPERATOR DI SISI SERVER)
 * =========================================================================
 */
function getAppData(token, tahunFilter) {
  const user = requireAuth_(token);
  const ss = getSS_();
  const tahun = tahunFilter && tahunFilter !== 'ALL' ? Number(tahunFilter) : null;

  const settingsArr = readSheetObjects_(ss, SHEETS.PENGATURAN);
  const settings = {};
  settingsArr.forEach(s => { settings[s.key] = s.value; });

  const pegawai = readSheetObjects_(ss, SHEETS.PEGAWAI);
  const filterByTahun = arr => tahun ? arr.filter(r => Number(r.tahun) === tahun) : arr;

  // Isolasi ketat: Operator hanya menerima data miliknya sendiri
  const allSpt = filterOwned_(readSheetObjects_(ss, SHEETS.SPT), user);
  const allSppd = filterOwned_(readSheetObjects_(ss, SHEETS.SPPD), user);
  const allVisum = filterOwned_(readSheetObjects_(ss, SHEETS.VISUM), user);
  const allLpd = filterOwned_(readSheetObjects_(ss, SHEETS.LAPORAN_PERJALANAN), user);
  const allLdl = filterOwned_(readSheetObjects_(ss, SHEETS.LAPORAN_DINAS_LUAR), user);
  const allKwitansi = filterOwned_(readSheetObjects_(ss, SHEETS.KWITANSI), user);

  const allLogs = readSheetObjects_(ss, SHEETS.AUDIT_LOGS);
  const auditLogs = filterOwnedByUserId_(allLogs, user).slice(-200).reverse();

  const users = isAdmin_(user)
    ? readSheetObjects_(ss, SHEETS.USERS).map(u => ({
        id: u.id, username: u.username, nama_lengkap: u.nama_lengkap,
        nip: u.nip, role: u.role, status: u.status, created_at: u.created_at
      }))
    : [];

  // Rekapitulasi per Operator (khusus Admin)
  const rekapOperator = [];
  if (isAdmin_(user)) {
    const mapOp = {};
    const touch = (uid, uname) => {
      const k = uid || 'UNASSIGNED';
      if (!mapOp[k]) mapOp[k] = { operator_id: k, operator_name: uname || 'Data Lama / Belum Ditandai', spt: 0, sppd: 0, visum: 0, laporan: 0, kwitansi: 0, totalBiaya: 0 };
      return mapOp[k];
    };
    allSpt.forEach(r => touch(r.created_by, r.operator_name).spt++);
    allSppd.forEach(r => touch(r.created_by, r.operator_name).sppd++);
    allVisum.forEach(r => touch(r.created_by, r.operator_name).visum++);
    allLpd.forEach(r => touch(r.created_by, r.operator_name).laporan++);
    allKwitansi.forEach(r => {
      const o = touch(r.created_by, r.operator_name);
      o.kwitansi++;
      o.totalBiaya += (Number(r.total_bayar) || 0);
    });
    Object.keys(mapOp).forEach(k => rekapOperator.push(mapOp[k]));
  }

  return {
    success: true,
    user: user,
    settings: settings,
    pegawai: pegawai,
    spt: filterByTahun(allSpt),
    sppd: filterByTahun(allSppd),
    visum: filterByTahun(allVisum),
    laporanPerjalanan: filterByTahun(allLpd),
    laporanDinasLuar: filterByTahun(allLdl),
    kwitansi: filterByTahun(allKwitansi),
    auditLogs: auditLogs,
    users: users,
    rekapOperator: rekapOperator,
    spreadsheetUrl: isAdmin_(user) ? ss.getUrl() : '',
    summaryByYear: (() => {
      const ySet = new Set();
      [allSpt, allSppd, allKwitansi, allLpd].forEach(arr => {
        arr.forEach(r => { const n = Number(r.tahun); if (n >= 1990 && n <= 2100) ySet.add(n); });
      });
      if (!ySet.size) ySet.add(new Date().getFullYear());
      return Array.from(ySet).sort((a, b) => a - b).map(y => {
        const k = allKwitansi.filter(r => Number(r.tahun) === y);
        const totalBiaya = k.reduce((acc, r) => acc + (Number(r.total_bayar) || 0), 0);
        return {
          tahun: y,
          spt: allSpt.filter(r => Number(r.tahun) === y).length,
          sppd: allSppd.filter(r => Number(r.tahun) === y).length,
          laporan: allLpd.filter(r => Number(r.tahun) === y).length,
          kwitansi: k.length,
          totalBiaya: totalBiaya
        };
      });
    })()
  };
}

function filterOwnedByUserId_(logs, user) {
  if (isAdmin_(user)) return logs;
  return logs.filter(l => String(l.user_id || '') === String(user.id));
}

/**
 * =========================================================================
 * 4. IDENTITAS INSTANSI, UPLOAD ASET (LOGO/KOP) & PENGATURAN (ADMIN ONLY)
 * =========================================================================
 */
function uploadIdentityAsset(token, assetKey, fileName, mimeType, base64Data) {
  const user = requireAdmin_(token);
  if (!['logo_url', 'kop_image_url'].includes(assetKey)) {
    return { success: false, message: 'Kunci aset tidak valid.' };
  }
  const ss = getSS_();
  let storedValue = '';

  // Jika data URI cukup kecil (<45KB), simpan langsung agar cepat & tanpa ketergantungan link eksternal.
  // Jika lebih besar, simpan ke Google Drive folder PERJADINKU_Assets dengan akses publik viewer.
  const fullDataUri = 'data:' + mimeType + ';base64,' + base64Data;
  if (fullDataUri.length < 45000) {
    storedValue = fullDataUri;
  } else {
    const folders = DriveApp.getFoldersByName(APP_CONFIG.ASSETS_FOLDER_NAME);
    const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(APP_CONFIG.ASSETS_FOLDER_NAME);
    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType, fileName || (assetKey + '.png'));
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    storedValue = 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1200';
  }

  saveSettingKey_(ss, assetKey, storedValue, 'Aset identitas instansi');
  logAudit_(ss, user, 'UPDATE', 'IDENTITAS_INSTANSI', assetKey, 'Upload aset ' + assetKey + ' (' + (fileName || 'file') + ')');
  return { success: true, url: storedValue, message: 'Aset berhasil diunggah dan diterapkan.' };
}

function saveSettingKey_(ss, key, value, desc) {
  const sh = ss.getSheetByName(SHEETS.PENGATURAN);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === key) {
      sh.getRange(i + 1, 2).setValue(String(value ?? ''));
      return;
    }
  }
  sh.appendRow([key, String(value ?? ''), desc || 'Custom']);
}

function saveSettings(token, settingsObj) {
  const user = requireAdmin_(token);
  const ss = getSS_();
  const sh = ss.getSheetByName(SHEETS.PENGATURAN);
  const data = sh.getDataRange().getValues();
  const keysMap = {};
  for (let i = 1; i < data.length; i++) {
    keysMap[data[i][0]] = i + 1;
  }
  Object.keys(settingsObj).forEach(k => {
    const val = String(settingsObj[k] ?? '');
    if (keysMap[k]) {
      sh.getRange(keysMap[k], 2).setValue(val);
    } else {
      sh.appendRow([k, val, 'Custom']);
    }
  });
  logAudit_(ss, user, 'UPDATE', 'PENGATURAN', 'GLOBAL', 'Memperbarui identitas instansi / pengaturan aplikasi');
  return { success: true, message: 'Pengaturan & identitas instansi berhasil disimpan.' };
}

/**
 * =========================================================================
 * 5. CRUD API: PEGAWAI & MANAJEMEN PENGGUNA
 * =========================================================================
 */
function savePegawai(token, payload) {
  const user = requireAuth_(token);
  const ss = getSS_();
  if (!String(payload.nama || '').trim()) {
    return { success: false, message: 'Nama pegawai wajib diisi.' };
  }
  const existing = payload.id ? readSheetObjects_(ss, SHEETS.PEGAWAI).find(r => r.id === payload.id) : null;
  const obj = {
    id: payload.id || generateId_('PEG'),
    nama: String(payload.nama || '').trim(),
    nip: String(payload.nip || '').trim(),
    pangkat_golongan: String(payload.pangkat_golongan || '').trim(),
    jabatan: String(payload.jabatan || '').trim(),
    unit_kerja: String(payload.unit_kerja || 'Dinas Ketahanan Pangan').trim(),
    is_atasan: payload.is_atasan ? 'YA' : 'TIDAK',
    is_kepala: payload.is_kepala ? 'YA' : 'TIDAK',
    is_plt_kepala: payload.is_plt_kepala ? 'YA' : 'TIDAK',
    is_bendahara: payload.is_bendahara ? 'YA' : 'TIDAK',
    is_keuangan: payload.is_keuangan ? 'YA' : 'TIDAK',
    aktif: payload.aktif !== false && payload.aktif !== 'TIDAK' ? 'YA' : 'TIDAK',
    created_by: existing ? (existing.created_by || user.id) : user.id
  };
  upsertRow_(ss, SHEETS.PEGAWAI, obj);
  logAudit_(ss, user, existing ? 'UPDATE' : 'CREATE', 'PEGAWAI', obj.id, (existing ? 'Ubah ' : 'Tambah ') + 'pegawai: ' + obj.nama);
  return { success: true, data: obj };
}

function deletePegawai(token, id) {
  const user = requireAdmin_(token);
  const ss = getSS_();
  deleteRowById_(ss, SHEETS.PEGAWAI, id);
  logAudit_(ss, user, 'DELETE', 'PEGAWAI', id, 'Menghapus data pegawai');
  return { success: true };
}

function saveUserAccount(token, payload) {
  const admin = requireAdmin_(token);
  const ss = getSS_();
  const rows = readSheetObjects_(ss, SHEETS.USERS);
  const existing = payload.id ? rows.find(r => r.id === payload.id) : null;

  if (!existing && !payload.password) {
    return { success: false, message: 'Password wajib diisi untuk user baru.' };
  }
  const uname = String(payload.username || '').trim().toLowerCase();
  if (!uname) return { success: false, message: 'Username wajib diisi.' };
  const duplicate = rows.find(r => String(r.username).toLowerCase() === uname && r.id !== payload.id);
  if (duplicate) {
    return { success: false, message: 'Username sudah digunakan.' };
  }

  const obj = {
    id: payload.id || generateId_('USR'),
    username: uname,
    password_hash: payload.password ? hashPassword_(payload.password) : existing.password_hash,
    nama_lengkap: String(payload.nama_lengkap || '').trim(),
    nip: String(payload.nip || '-').trim(),
    role: String(payload.role || 'OPERATOR').toUpperCase(),
    status: String(payload.status || 'AKTIF').toUpperCase(),
    created_at: existing ? existing.created_at : new Date().toISOString()
  };
  upsertRow_(ss, SHEETS.USERS, obj);
  logAudit_(ss, admin, existing ? 'UPDATE' : 'CREATE', 'USERS', obj.id, (existing ? 'Ubah ' : 'Tambah ') + 'akun: ' + obj.username + ' (' + obj.role + ')');
  return { success: true, message: 'Data user berhasil disimpan.' };
}

function deleteUserAccount(token, id) {
  const me = requireAdmin_(token);
  if (me.id === id) {
    return { success: false, message: 'Tidak dapat menghapus akun sendiri yang sedang login.' };
  }
  const ss = getSS_();
  deleteRowById_(ss, SHEETS.USERS, id);
  logAudit_(ss, me, 'DELETE', 'USERS', id, 'Menghapus akun user');
  return { success: true };
}

/**
 * =========================================================================
 * 6. CRUD API OPERASIONAL (DENGAN VALIDASI KEPEMILIKAN & AUDIT TRAIL)
 * =========================================================================
 */
function saveSPT(token, payload) {
  const user = requireAuth_(token);
  const ss = getSS_();
  const existing = assertOwnerOrAdmin_(ss, SHEETS.SPT, payload.id, user);
  const tahun = Number(payload.tahun) || 2027;
  const now = new Date().toISOString();
  const obj = {
    id: payload.id || generateId_('SPT-' + tahun),
    tahun: tahun,
    nomor_urut: String(payload.nomor_urut || '').trim(),
    nomor_spt: String(payload.nomor_spt || '').trim(),
    tanggal_spt: String(payload.tanggal_spt || '').trim(),
    dasar: String(payload.dasar || '').trim(),
    dari: String(payload.dari || '').trim(),
    pegawai_json: Array.isArray(payload.pegawai_ids) ? JSON.stringify(payload.pegawai_ids) : (payload.pegawai_json || '[]'),
    maksud_kegiatan: String(payload.maksud_kegiatan || '').trim(),
    tempat_tujuan: String(payload.tempat_tujuan || '').trim(),
    lama_hari: Number(payload.lama_hari) || 1,
    tanggal_berangkat: String(payload.tanggal_berangkat || '').trim(),
    tanggal_kembali: String(payload.tanggal_kembali || '').trim(),
    mata_anggaran: String(payload.mata_anggaran || '').trim(),
    penandatangan_id: String(payload.penandatangan_id || '').trim(),
    status: String(payload.status || 'AKTIF'),
    created_at: existing ? existing.created_at : now,
    created_by: existing ? (existing.created_by || user.id) : user.id,
    operator_name: existing ? (existing.operator_name || user.nama_lengkap) : user.nama_lengkap,
    updated_by: user.id,
    updated_at: now
  };
  upsertRow_(ss, SHEETS.SPT, obj);
  logAudit_(ss, user, existing ? 'UPDATE' : 'CREATE', 'SPT', obj.id, obj.nomor_spt + ' (' + obj.tempat_tujuan + ')');
  return { success: true, data: obj };
}

function deleteSPT(token, id) {
  const user = requireAuth_(token);
  const ss = getSS_();
  assertOwnerOrAdmin_(ss, SHEETS.SPT, id, user);
  deleteRowById_(ss, SHEETS.SPT, id);
  logAudit_(ss, user, 'DELETE', 'SPT', id, 'Menghapus SPT');
  return { success: true };
}

function saveSPPD(token, payload) {
  const user = requireAuth_(token);
  const ss = getSS_();
  const existing = assertOwnerOrAdmin_(ss, SHEETS.SPPD, payload.id, user);
  const tahun = Number(payload.tahun) || 2027;
  const now = new Date().toISOString();
  const obj = {
    id: payload.id || generateId_('SPPD-' + tahun),
    tahun: tahun,
    spt_id: String(payload.spt_id || '').trim(),
    nomor_urut: String(payload.nomor_urut || '').trim(),
    nomor_sppd: String(payload.nomor_sppd || '').trim(),
    tanggal_sppd: String(payload.tanggal_sppd || '').trim(),
    pegawai_id: String(payload.pegawai_id || '').trim(),
    pegawai_nama: String(payload.pegawai_nama || '').trim(),
    pegawai_nip: String(payload.pegawai_nip || '').trim(),
    pegawai_pangkat: String(payload.pegawai_pangkat || '').trim(),
    pegawai_jabatan: String(payload.pegawai_jabatan || '').trim(),
    tingkat_biaya: String(payload.tingkat_biaya || '-').trim(),
    maksud_perjalanan: String(payload.maksud_perjalanan || '').trim(),
    alat_angkutan: String(payload.alat_angkutan || 'Transportasi Darat').trim(),
    tempat_berangkat: String(payload.tempat_berangkat || 'Manokwari').trim(),
    tempat_tujuan: String(payload.tempat_tujuan || '').trim(),
    lama_hari: Number(payload.lama_hari) || 1,
    tanggal_berangkat: String(payload.tanggal_berangkat || '').trim(),
    tanggal_kembali: String(payload.tanggal_kembali || '').trim(),
    pengikut_json: Array.isArray(payload.pengikut) ? JSON.stringify(payload.pengikut) : (payload.pengikut_json || '[]'),
    skpd: String(payload.skpd || 'Dinas Ketahanan Pangan Provinsi Papua Barat').trim(),
    mata_anggaran: String(payload.mata_anggaran || '').trim(),
    keterangan_lain: String(payload.keterangan_lain || '').trim(),
    penandatangan_id: String(payload.penandatangan_id || '').trim(),
    status: String(payload.status || 'AKTIF'),
    created_at: existing ? existing.created_at : now,
    created_by: existing ? (existing.created_by || user.id) : user.id,
    operator_name: existing ? (existing.operator_name || user.nama_lengkap) : user.nama_lengkap,
    updated_by: user.id,
    updated_at: now
  };
  upsertRow_(ss, SHEETS.SPPD, obj);
  logAudit_(ss, user, existing ? 'UPDATE' : 'CREATE', 'SPPD', obj.id, obj.nomor_sppd + ' - ' + obj.pegawai_nama);
  return { success: true, data: obj };
}

function deleteSPPD(token, id) {
  const user = requireAuth_(token);
  const ss = getSS_();
  assertOwnerOrAdmin_(ss, SHEETS.SPPD, id, user);
  deleteRowById_(ss, SHEETS.SPPD, id);
  logAudit_(ss, user, 'DELETE', 'SPPD', id, 'Menghapus SPPD');
  return { success: true };
}

function saveVisum(token, payload) {
  const user = requireAuth_(token);
  const ss = getSS_();
  const existing = assertOwnerOrAdmin_(ss, SHEETS.VISUM, payload.id, user);
  const tahun = Number(payload.tahun) || 2027;
  const obj = {
    id: payload.id || generateId_('VSM-' + tahun),
    tahun: tahun,
    sppd_id: String(payload.sppd_id || '').trim(),
    nomor_sppd: String(payload.nomor_sppd || '').trim(),
    visum_1_dari: String(payload.visum_1_dari || '').trim(),
    visum_1_ke: String(payload.visum_1_ke || '').trim(),
    visum_1_tgl: String(payload.visum_1_tgl || '').trim(),
    visum_1_jabatan_atas: String(payload.visum_1_jabatan_atas || 'Kepala Sub Bagian Program').trim(),
    visum_1_jabatan_bawah: String(payload.visum_1_jabatan_bawah || 'Selaku PEJABAT PELAKSANA TEKNIS KEGIATAN').trim(),
    visum_1_pejabat: String(payload.visum_1_pejabat || '').trim(),
    visum_1_pangkat: String(payload.visum_1_pangkat || '').trim(),
    visum_1_nip: String(payload.visum_1_nip || '').trim(),
    visum_2_tiba: String(payload.visum_2_tiba || '').trim(),
    visum_2_tgl: String(payload.visum_2_tgl || '').trim(),
    visum_2_pejabat: String(payload.visum_2_pejabat || '').trim(),
    visum_2_nip: String(payload.visum_2_nip || '').trim(),
    visum_3_dari: String(payload.visum_3_dari || '').trim(),
    visum_3_ke: String(payload.visum_3_ke || '').trim(),
    visum_3_tgl: String(payload.visum_3_tgl || '').trim(),
    visum_3_pejabat: String(payload.visum_3_pejabat || '').trim(),
    visum_3_nip: String(payload.visum_3_nip || '').trim(),
    visum_4_tiba: String(payload.visum_4_tiba || '').trim(),
    visum_4_tgl: String(payload.visum_4_tgl || '').trim(),
    visum_4_pejabat: String(payload.visum_4_pejabat || '').trim(),
    visum_4_nip: String(payload.visum_4_nip || '').trim(),
    visum_5_dari: String(payload.visum_5_dari || '').trim(),
    visum_5_ke: String(payload.visum_5_ke || '').trim(),
    visum_5_tgl: String(payload.visum_5_tgl || '').trim(),
    visum_5_pejabat: String(payload.visum_5_pejabat || '').trim(),
    visum_5_nip: String(payload.visum_5_nip || '').trim(),
    visum_6_tiba: String(payload.visum_6_tiba || '').trim(),
    visum_6_tgl: String(payload.visum_6_tgl || '').trim(),
    visum_6_pejabat_id: String(payload.visum_6_pejabat_id || '').trim(),
    catatan_lain: String(payload.catatan_lain || '').trim(),
    updated_at: new Date().toISOString(),
    created_by: existing ? (existing.created_by || user.id) : user.id,
    operator_name: existing ? (existing.operator_name || user.nama_lengkap) : user.nama_lengkap,
    updated_by: user.id
  };
  upsertRow_(ss, SHEETS.VISUM, obj);
  logAudit_(ss, user, existing ? 'UPDATE' : 'CREATE', 'VISUM', obj.id, 'Visum ' + obj.nomor_sppd);
  return { success: true, data: obj };
}

function deleteVisum(token, id) {
  const user = requireAuth_(token);
  const ss = getSS_();
  assertOwnerOrAdmin_(ss, SHEETS.VISUM, id, user);
  deleteRowById_(ss, SHEETS.VISUM, id);
  logAudit_(ss, user, 'DELETE', 'VISUM', id, 'Menghapus Visum');
  return { success: true };
}

function saveLaporanPerjalanan(token, payload) {
  const user = requireAuth_(token);
  const ss = getSS_();
  const existing = assertOwnerOrAdmin_(ss, SHEETS.LAPORAN_PERJALANAN, payload.id, user);
  const tahun = Number(payload.tahun) || 2027;
  const tiketPergi = Number(payload.tiket_pergi) || 0;
  const tiketPulang = Number(payload.tiket_pulang) || 0;
  const transLokal = Number(payload.transport_lokal) || 0;
  const transDarat = Number(payload.transport_darat) || 0;
  const hotel = Number(payload.hotel) || 0;
  const jumlah = tiketPergi + tiketPulang + transLokal + transDarat + hotel;

  const obj = {
    id: payload.id || generateId_('LPD-' + tahun),
    tahun: tahun,
    sppd_id: String(payload.sppd_id || '').trim(),
    nomor_sppd: String(payload.nomor_sppd || '').trim(),
    tanggal_sppd: String(payload.tanggal_sppd || '').trim(),
    pegawai_id: String(payload.pegawai_id || '').trim(),
    pegawai_nama: String(payload.pegawai_nama || '').trim(),
    pegawai_nip: String(payload.pegawai_nip || '').trim(),
    pegawai_pangkat: String(payload.pegawai_pangkat || '').trim(),
    pegawai_jabatan: String(payload.pegawai_jabatan || '').trim(),
    maksud_perjalanan: String(payload.maksud_perjalanan || '').trim(),
    tempat_tujuan: String(payload.tempat_tujuan || '').trim(),
    tiket_pergi: tiketPergi,
    tiket_pulang: tiketPulang,
    transport_lokal: transLokal,
    transport_darat: transDarat,
    hotel: hotel,
    jumlah_total: jumlah,
    keterangan_lain: String(payload.keterangan_lain || '').trim(),
    tanggal_laporan: String(payload.tanggal_laporan || '').trim(),
    tanggal_diterima: String(payload.tanggal_diterima || '').trim(),
    keuangan_id: String(payload.keuangan_id || '').trim(),
    updated_at: new Date().toISOString(),
    created_by: existing ? (existing.created_by || user.id) : user.id,
    operator_name: existing ? (existing.operator_name || user.nama_lengkap) : user.nama_lengkap,
    updated_by: user.id
  };
  upsertRow_(ss, SHEETS.LAPORAN_PERJALANAN, obj);
  logAudit_(ss, user, existing ? 'UPDATE' : 'CREATE', 'LAPORAN_PERJALANAN', obj.id, obj.nomor_sppd + ' (Rp ' + jumlah.toLocaleString('id-ID') + ')');
  return { success: true, data: obj };
}

function deleteLaporanPerjalanan(token, id) {
  const user = requireAuth_(token);
  const ss = getSS_();
  assertOwnerOrAdmin_(ss, SHEETS.LAPORAN_PERJALANAN, id, user);
  deleteRowById_(ss, SHEETS.LAPORAN_PERJALANAN, id);
  logAudit_(ss, user, 'DELETE', 'LAPORAN_PERJALANAN', id, 'Menghapus Laporan Perjalanan Dinas');
  return { success: true };
}

function saveLaporanDinasLuar(token, payload) {
  const user = requireAuth_(token);
  const ss = getSS_();
  const existing = assertOwnerOrAdmin_(ss, SHEETS.LAPORAN_DINAS_LUAR, payload.id, user);
  const tahun = Number(payload.tahun) || 2027;
  const obj = {
    id: payload.id || generateId_('LDL-' + tahun),
    tahun: tahun,
    sppd_id: String(payload.sppd_id || '').trim(),
    nomor_spt: String(payload.nomor_spt || '').trim(),
    nomor_sppd: String(payload.nomor_sppd || '').trim(),
    pegawai_id: String(payload.pegawai_id || '').trim(),
    atasan_id: String(payload.atasan_id || '').trim(),
    dasar: String(payload.dasar || '').trim(),
    dalam_rangka: String(payload.dalam_rangka || '').trim(),
    tempat_tujuan: String(payload.tempat_tujuan || '').trim(),
    lama_hari: Number(payload.lama_hari) || 1,
    tanggal_berangkat: String(payload.tanggal_berangkat || '').trim(),
    tanggal_kembali: String(payload.tanggal_kembali || '').trim(),
    hasil_kegiatan_json: Array.isArray(payload.hasil_kegiatan) ? JSON.stringify(payload.hasil_kegiatan) : (payload.hasil_kegiatan_json || '[]'),
    kendala_json: Array.isArray(payload.kendala) ? JSON.stringify(payload.kendala) : (payload.kendala_json || '[]'),
    tindak_lanjut_json: Array.isArray(payload.tindak_lanjut) ? JSON.stringify(payload.tindak_lanjut) : (payload.tindak_lanjut_json || '[]'),
    bukti_dukung_json: typeof payload.bukti_dukung === 'object' ? JSON.stringify(payload.bukti_dukung) : (payload.bukti_dukung_json || '{}'),
    tanggal_laporan: String(payload.tanggal_laporan || '').trim(),
    updated_at: new Date().toISOString(),
    created_by: existing ? (existing.created_by || user.id) : user.id,
    operator_name: existing ? (existing.operator_name || user.nama_lengkap) : user.nama_lengkap,
    updated_by: user.id
  };
  upsertRow_(ss, SHEETS.LAPORAN_DINAS_LUAR, obj);
  logAudit_(ss, user, existing ? 'UPDATE' : 'CREATE', 'LAPORAN_DINAS_LUAR', obj.id, obj.nomor_sppd + ' (' + obj.tempat_tujuan + ')');
  return { success: true, data: obj };
}

function deleteLaporanDinasLuar(token, id) {
  const user = requireAuth_(token);
  const ss = getSS_();
  assertOwnerOrAdmin_(ss, SHEETS.LAPORAN_DINAS_LUAR, id, user);
  deleteRowById_(ss, SHEETS.LAPORAN_DINAS_LUAR, id);
  logAudit_(ss, user, 'DELETE', 'LAPORAN_DINAS_LUAR', id, 'Menghapus Laporan Dinas Luar');
  return { success: true };
}

function saveKwitansi(token, payload) {
  const user = requireAuth_(token);
  const ss = getSS_();
  const existing = assertOwnerOrAdmin_(ss, SHEETS.KWITANSI, payload.id, user);
  const tahun = Number(payload.tahun) || 2027;
  const uhRate = Number(payload.uang_harian_rate) || 0;
  const uhHari = Number(payload.uang_harian_hari) || 0;
  const uhTotal = uhRate * uhHari;
  const biayaTrans = Number(payload.biaya_transportasi) || 0;
  const inapRate = Number(payload.penginapan_rate) || 0;
  const inapMalam = Number(payload.penginapan_malam) || 0;
  const inapTotal = inapRate * inapMalam;
  const rep = Number(payload.uang_representasi) || 0;
  const taksi = Number(payload.biaya_taksi) || 0;
  const total = uhTotal + biayaTrans + inapTotal + rep + taksi;

  const obj = {
    id: payload.id || generateId_('KWT-' + tahun),
    tahun: tahun,
    sppd_id: String(payload.sppd_id || '').trim(),
    nomor_rekening: String(payload.nomor_rekening || '5.1.02.04.001.00001').trim(),
    nomor_kwitansi: String(payload.nomor_kwitansi || '').trim(),
    terima_dari: String(payload.terima_dari || 'Bendahara Pengeluaran Dinas Ketahanan Pangan').trim(),
    untuk_pengeluaran: String(payload.untuk_pengeluaran || '').trim(),
    uang_harian_rate: uhRate,
    uang_harian_hari: uhHari,
    uang_harian_total: uhTotal,
    biaya_transportasi: biayaTrans,
    penginapan_rate: inapRate,
    penginapan_malam: inapMalam,
    penginapan_total: inapTotal,
    uang_representasi: rep,
    biaya_taksi: taksi,
    total_bayar: total,
    terbilang: terbilangRupiah_(total),
    tanggal_kwitansi: String(payload.tanggal_kwitansi || '').trim(),
    pegawai_id: String(payload.pegawai_id || '').trim(),
    kpa_id: String(payload.kpa_id || '').trim(),
    bendahara_id: String(payload.bendahara_id || '').trim(),
    status_bayar: String(payload.status_bayar || 'BELUM').toUpperCase(),
    updated_at: new Date().toISOString(),
    created_by: existing ? (existing.created_by || user.id) : user.id,
    operator_name: existing ? (existing.operator_name || user.nama_lengkap) : user.nama_lengkap,
    updated_by: user.id
  };
  upsertRow_(ss, SHEETS.KWITANSI, obj);
  logAudit_(ss, user, existing ? 'UPDATE' : 'CREATE', 'KWITANSI', obj.id, obj.nomor_kwitansi + ' (Rp ' + total.toLocaleString('id-ID') + ')');
  return { success: true, data: obj };
}

function deleteKwitansi(token, id) {
  const user = requireAuth_(token);
  const ss = getSS_();
  assertOwnerOrAdmin_(ss, SHEETS.KWITANSI, id, user);
  deleteRowById_(ss, SHEETS.KWITANSI, id);
  logAudit_(ss, user, 'DELETE', 'KWITANSI', id, 'Menghapus Kwitansi');
  return { success: true };
}

/**
 * =========================================================================
 * 7. HELPER FUNCTIONS
 * =========================================================================
 */
function getSS_() {
  const ssId = PropertiesService.getScriptProperties().getProperty(APP_CONFIG.PROP_SS_ID);
  if (!ssId) {
    throw new Error('Database belum di-setup. Jalankan fungsi setupDatabase() terlebih dahulu di editor Google Apps Script.');
  }
  return SpreadsheetApp.openById(ssId);
}

function generateId_(prefix) {
  return prefix + '-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jayapura', 'MMddHHmmss') + '-' + Math.floor(100 + Math.random() * 900);
}

function readSheetObjects_(ss, sheetName) {
  const sh = ss.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getDataRange().getValues();
  const headers = values[0];
  const result = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (row.every(c => c === '' || c === null)) continue;
    const obj = {};
    headers.forEach((h, idx) => {
      let val = row[idx];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, Session.getScriptTimeZone() || 'Asia/Jayapura', 'yyyy-MM-dd');
      }
      obj[h] = val;
    });
    result.push(obj);
  }
  return result;
}

function upsertRow_(ss, sheetName, obj) {
  const sh = ss.getSheetByName(sheetName);
  const lastCol = sh.getLastColumn();
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  const rowVals = headers.map(h => (obj[h] !== undefined && obj[h] !== null) ? obj[h] : '');

  const idColIdx = headers.indexOf('id');
  if (idColIdx >= 0 && sh.getLastRow() >= 2) {
    const ids = sh.getRange(2, idColIdx + 1, sh.getLastRow() - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(obj.id)) {
        sh.getRange(i + 2, 1, 1, lastCol).setValues([rowVals]);
        return;
      }
    }
  }
  sh.appendRow(rowVals);
}

function deleteRowById_(ss, sheetName, id) {
  const sh = ss.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return;
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const idColIdx = headers.indexOf('id');
  if (idColIdx < 0) return;
  const ids = sh.getRange(2, idColIdx + 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === String(id)) {
      sh.deleteRow(i + 2);
      return;
    }
  }
}

function angkaKeKata_(n) {
  const satuan = ['', 'Satu', 'Dua', 'Tiga', 'Empat', 'Lima', 'Enam', 'Tujuh', 'Delapan', 'Sembilan', 'Sepuluh', 'Sebelas'];
  n = Math.floor(Math.abs(n));
  if (n < 12) return satuan[n];
  if (n < 20) return angkaKeKata_(n - 10) + ' Belas';
  if (n < 100) return angkaKeKata_(Math.floor(n / 10)) + ' Puluh' + (n % 10 ? ' ' + angkaKeKata_(n % 10) : '');
  if (n < 200) return 'Seratus' + (n - 100 ? ' ' + angkaKeKata_(n - 100) : '');
  if (n < 1000) return angkaKeKata_(Math.floor(n / 100)) + ' Ratus' + (n % 100 ? ' ' + angkaKeKata_(n % 100) : '');
  if (n < 2000) return 'Seribu' + (n - 1000 ? ' ' + angkaKeKata_(n - 1000) : '');
  if (n < 1000000) return angkaKeKata_(Math.floor(n / 1000)) + ' Ribu' + (n % 1000 ? ' ' + angkaKeKata_(n % 1000) : '');
  if (n < 1000000000) return angkaKeKata_(Math.floor(n / 1000000)) + ' Juta' + (n % 1000000 ? ' ' + angkaKeKata_(n % 1000000) : '');
  if (n < 1000000000000) return angkaKeKata_(Math.floor(n / 1000000000)) + ' Miliar' + (n % 1000000000 ? ' ' + angkaKeKata_(n % 1000000000) : '');
  return String(n);
}

function terbilangRupiah_(nominal) {
  const num = Math.floor(Number(nominal) || 0);
  if (num === 0) return 'Nol Rupiah';
  return angkaKeKata_(num).replace(/\s+/g, ' ').trim() + ' Rupiah';
}
