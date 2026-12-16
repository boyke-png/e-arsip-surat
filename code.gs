const CONFIG = {
  SPREADSHEET_ID: '1IQY76JFCMxuxKz2w40fqsTUyhTfz_MkqMkoF5ZaeP2M',
  FOLDER_ROOT_ID: '1BzigtS6yYQJTlwtVcxfdDYRF5PjM2Jwv',
  TEMPLATE_DISPOSISI_ID: '1-LlsE1-SgNc2Fr9M7cyOjKA0lixVJeKJfToi9CkM_18',
  NAMA_FOLDER_SURAT_MASUK: 'Surat_Masuk',
  NAMA_FOLDER_DISPOSISI_SCAN: 'Disposisi_dan_Scan_Surat',
  NAMA_FOLDER_TEMPLATE: 'Template_Surat',
  NAMA_FOLDER_SURAT_KELUAR: 'Surat_Keluar',
  NAMA_FOLDER_SURAT_PENDUKUNG: 'Surat_Pendukung',
  NAMA_FOLDER_SURAT_TUGAS: 'Surat_Tugas',
  NAMA_FOLDER_PINDAH_RAYON: 'Pindah_Rayon',
  NAMA_FOLDER_LEGALISIR: 'Legalisir',
  LOGO_FILE_ID: '16hPGobVYem1EvbPGkYCOr5TRntyqnCmo',
  LOGO_URL: 'https://lh3.googleusercontent.com/d/16hPGobVYem1EvbPGkYCOr5TRntyqnCmo',
  FAVICON_URL: 'https://drive.google.com/uc?id=16hPGobVYem1EvbPGkYCOr5TRntyqnCmo&export=download&format=png',
  TAHUN: '2026'
};

function doGet() {
  const output = HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('E-Arsip | Dinas Pendidikan Kab. Lampung Utara')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');

  try {
    output.setFaviconUrl(CONFIG.FAVICON_URL);
  } catch (e) {
    // Fallback jika ekstensi/format favicon ditolak oleh server Apps Script
  }
  return output;
}

// ================= HELPER SYSTEM & SETTING =================

function getSubFolder(folderName, parentFolder) {
  const parent = parentFolder || DriveApp.getFolderById(CONFIG.FOLDER_ROOT_ID);
  const exact = parent.getFoldersByName(folderName);
  if (exact.hasNext()) return exact.next();

  const targetLower = String(folderName).toLowerCase();
  const all = parent.getFolders();
  while (all.hasNext()) {
    const f = all.next();
    if (f.getName().toLowerCase() === targetLower) {
      return f;
    }
  }
  return parent.createFolder(folderName);
}

function getDisposisiScanFolder() {
  const folderMasuk = getSubFolder(CONFIG.NAMA_FOLDER_SURAT_MASUK);
  return getSubFolder(CONFIG.NAMA_FOLDER_DISPOSISI_SCAN, folderMasuk);
}

function getSuratPendukungFolder() {
  const folderKeluar = getSubFolder(CONFIG.NAMA_FOLDER_SURAT_KELUAR);
  return getSubFolder(CONFIG.NAMA_FOLDER_SURAT_PENDUKUNG, folderKeluar);
}

// Pastikan Sheet Pengaturan_Sistem tersedia (Menyimpan PIN Login, 3 Data TTD Pimpinan & Penomoran)
function getOrCreateSettingsSheet() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName('Pengaturan_Sistem');
  if (!sheet) {
    sheet = ss.insertSheet('Pengaturan_Sistem');
    sheet.appendRow(['Key', 'Value']);
    sheet.appendRow(['PIN_LOGIN', '123456']);
    sheet.appendRow(['NAMA_USER', 'Staf Sekretariat Disdik']);
    sheet.appendRow(['JABATAN_USER', 'Subbag Umum & Kepegawaian']);
    sheet.appendRow(['TTD_AKTIF', '1']);
    sheet.appendRow(['TTD_1_HEADER', 'An. KEPALA DINAS\nSEKRETARIS,\nUb. Kasubbag Umum dan Kepegawaian']);
    sheet.appendRow(['TTD_1_NAMA', 'Elsi Sari, S.E., M.M.']);
    sheet.appendRow(['TTD_1_PANGKAT', 'Penata TK.I']);
    sheet.appendRow(['TTD_1_NIP', '19750809 200701 2 018']);
    sheet.appendRow(['TTD_2_HEADER', '']);
    sheet.appendRow(['TTD_2_NAMA', '']);
    sheet.appendRow(['TTD_2_PANGKAT', '']);
    sheet.appendRow(['TTD_2_NIP', '']);
    sheet.appendRow(['TTD_3_HEADER', '']);
    sheet.appendRow(['TTD_3_NAMA', '']);
    sheet.appendRow(['TTD_3_PANGKAT', '']);
    sheet.appendRow(['TTD_3_NIP', '']);
    sheet.appendRow(['TTD_HEADER', 'An. KEPALA DINAS\nSEKRETARIS,\nUb. Kasubbag Umum dan Kepegawaian']);
    sheet.appendRow(['TTD_NAMA', 'Elsi Sari, S.E., M.M.']);
    sheet.appendRow(['TTD_PANGKAT', 'Penata TK.I']);
    sheet.appendRow(['TTD_NIP', '19750809 200701 2 018']);
    sheet.appendRow(['START_NO_MASUK', '1']);
    sheet.appendRow(['START_NO_KELUAR', '1']);
    sheet.appendRow(['START_NO_TUGAS', '1']);
    sheet.appendRow(['START_NO_PINDAH_RAYON', '1']);
    sheet.appendRow(['START_NO_LEGALISIR', '1']);
  }
  return sheet;
}

function getSystemSettings() {
  const sheet = getOrCreateSettingsSheet();
  const data = sheet.getDataRange().getDisplayValues();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) {
      map[data[i][0]] = data[i][1];
    }
  }

  // Migrasi/fallback untuk spreadsheet lama yang hanya memiliki TTD_* tunggal
  if (!map['TTD_1_NAMA'] && map['TTD_NAMA']) {
    map['TTD_1_HEADER'] = map['TTD_HEADER'] || '';
    map['TTD_1_NAMA'] = map['TTD_NAMA'] || '';
    map['TTD_1_PANGKAT'] = map['TTD_PANGKAT'] || '';
    map['TTD_1_NIP'] = map['TTD_NIP'] || '';
  }

  const aktif = ['1', '2', '3'].includes(String(map['TTD_AKTIF'])) ? String(map['TTD_AKTIF']) : '1';
  map['TTD_AKTIF'] = aktif;
  map['TTD_HEADER'] = map[`TTD_${aktif}_HEADER`] || map['TTD_HEADER'] || '';
  map['TTD_NAMA'] = map[`TTD_${aktif}_NAMA`] || map['TTD_NAMA'] || '';
  map['TTD_PANGKAT'] = map[`TTD_${aktif}_PANGKAT`] || map['TTD_PANGKAT'] || '';
  map['TTD_NIP'] = map[`TTD_${aktif}_NIP`] || map['TTD_NIP'] || '';

  map['START_NO_MASUK'] = String(Math.max(1, parseInt(map['START_NO_MASUK'], 10) || 1));
  map['START_NO_KELUAR'] = String(Math.max(1, parseInt(map['START_NO_KELUAR'], 10) || 1));
  map['START_NO_TUGAS'] = String(Math.max(1, parseInt(map['START_NO_TUGAS'], 10) || 1));
  map['START_NO_PINDAH_RAYON'] = String(Math.max(1, parseInt(map['START_NO_PINDAH_RAYON'], 10) || 1));
  map['START_NO_LEGALISIR'] = String(Math.max(1, parseInt(map['START_NO_LEGALISIR'], 10) || 1));

  return map;
}

// Verifikasi Login
function verifyLogin(pinInput) {
  const settings = getSystemSettings();
  const validPin = settings['PIN_LOGIN'] || '123456';
  if (String(pinInput).trim() === String(validPin).trim()) {
    return {
      status: 'success',
      userName: settings['NAMA_USER'] || 'Admin Disdik',
      userRole: settings['JABATAN_USER'] || 'Dinas Pendidikan Lampung Utara'
    };
  }
  return { status: 'error', message: 'PIN Akses salah. Silakan periksa kembali.' };
}

// Simpan Pengaturan (3 TTD Pimpinan, Penomoran Otomatis & PIN Akun)
function saveSystemSettings(form) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getOrCreateSettingsSheet();
    const data = sheet.getDataRange().getDisplayValues();
    const aktif = ['1', '2', '3'].includes(String(form.ttdAktif)) ? String(form.ttdAktif) : '1';

    const updates = {
      'NAMA_USER': form.namaUser || '',
      'JABATAN_USER': form.jabatanUser || '',
      'TTD_AKTIF': aktif,
      'TTD_1_HEADER': form.ttd1Header || '',
      'TTD_1_NAMA': form.ttd1Nama || '',
      'TTD_1_PANGKAT': form.ttd1Pangkat || '',
      'TTD_1_NIP': form.ttd1Nip || '',
      'TTD_2_HEADER': form.ttd2Header || '',
      'TTD_2_NAMA': form.ttd2Nama || '',
      'TTD_2_PANGKAT': form.ttd2Pangkat || '',
      'TTD_2_NIP': form.ttd2Nip || '',
      'TTD_3_HEADER': form.ttd3Header || '',
      'TTD_3_NAMA': form.ttd3Nama || '',
      'TTD_3_PANGKAT': form.ttd3Pangkat || '',
      'TTD_3_NIP': form.ttd3Nip || '',
      'START_NO_MASUK': String(Math.max(1, parseInt(form.startNoMasuk, 10) || 1)),
      'START_NO_KELUAR': String(Math.max(1, parseInt(form.startNoKeluar, 10) || 1)),
      'START_NO_TUGAS': String(Math.max(1, parseInt(form.startNoTugas, 10) || 1)),
      'START_NO_PINDAH_RAYON': String(Math.max(1, parseInt(form.startNoRayon, 10) || 1)),
      'START_NO_LEGALISIR': String(Math.max(1, parseInt(form.startNoLegalisir, 10) || 1))
    };

    updates['TTD_HEADER'] = updates[`TTD_${aktif}_HEADER`];
    updates['TTD_NAMA'] = updates[`TTD_${aktif}_NAMA`];
    updates['TTD_PANGKAT'] = updates[`TTD_${aktif}_PANGKAT`];
    updates['TTD_NIP'] = updates[`TTD_${aktif}_NIP`];

    if (form.pinBaru && form.pinBaru.trim() !== '') {
      updates['PIN_LOGIN'] = form.pinBaru.trim();
    }

    const existingRows = {};
    for (let i = 1; i < data.length; i++) {
      if (data[i][0]) {
        existingRows[data[i][0]] = i + 1;
      }
    }

    Object.keys(updates).forEach(key => {
      if (existingRows[key]) {
        sheet.getRange(existingRows[key], 2).setValue(updates[key]);
      } else {
        sheet.appendRow([key, updates[key]]);
      }
    });

    return { status: 'success', message: 'Pengaturan TTD Pimpinan, Penomoran & Akun berhasil diperbarui!' };
  } finally {
    lock.releaseLock();
  }
}

function formatTanggalIndo(dateStr) {
  if (!dateStr) return '';
  const bulan = [
    'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
    'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
  ];
  const parts = dateStr.split('-');
  if (parts.length !== 3) return dateStr;
  return `${parts[2]} ${bulan[parseInt(parts[1], 10) - 1]} ${parts[0]}`;
}

function getOrCreateSheet(ss, sheetName, headers) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  if (sheet.getLastRow() === 0 && headers && headers.length) {
    sheet.appendRow(headers);
  }
  return sheet;
}

function getNextNumber(sheetName, startNumber, strictNumericOnly) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(sheetName);
  const start = Math.max(1, parseInt(startNumber, 10) || 1);
  if (!sheet || sheet.getLastRow() <= 1) {
    return String(start).padStart(3, '0');
  }
  const colValues = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getDisplayValues();
  let maxNum = 0;
  for (let i = 0; i < colValues.length; i++) {
    const raw = String(colValues[i][0]).trim();
    if (strictNumericOnly && !/^\d+$/.test(raw)) {
      continue;
    }
    const num = parseInt(raw, 10);
    if (!isNaN(num) && num > maxNum) {
      maxNum = num;
    }
  }
  const nextNum = Math.max(maxNum + 1, start);
  return String(nextNum).padStart(3, '0');
}

function assertValidDataRow(sheet, rowIndex) {
  const row = parseInt(rowIndex, 10);
  if (!sheet || isNaN(row) || row < 2 || row > sheet.getLastRow()) {
    throw new Error('Data baris tidak ditemukan atau sudah dihapus.');
  }
  return row;
}

// ================= AMBIL DATA DASHBOARD =================

function getDashboardData() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const settings = getSystemSettings();

  // 1. Surat Masuk
  const shMasuk = ss.getSheetByName('Surat_Masuk');
  const listMasuk = [];
  if (shMasuk && shMasuk.getLastRow() > 1) {
    const values = shMasuk.getDataRange().getDisplayValues();
    for (let i = 1; i < values.length; i++) {
      listMasuk.push({
        rowIndex: i + 1,
        kode: values[i][0] || '',
        tanggal: values[i][1] || '',
        nomorSurat: values[i][2] || '',
        asalSurat: values[i][3] || '',
        perihal: values[i][4] || '',
        linkScan: values[i][5] || '',
        linkDisposisi: values[i][6] || ''
      });
    }
    listMasuk.reverse();
  }

  // 2. Surat Keluar
  const shKeluar = ss.getSheetByName('Surat_Keluar');
  const listKeluar = [];
  if (shKeluar && shKeluar.getLastRow() > 1) {
    const values = shKeluar.getDataRange().getDisplayValues();
    for (let i = 1; i < values.length; i++) {
      listKeluar.push({
        rowIndex: i + 1,
        noUrut: values[i][0] || '',
        tanggal: values[i][1] || '',
        nomorSurat: values[i][2] || '',
        tujuanSurat: values[i][3] || '',
        perihal: values[i][4] || '',
        jenisTemplate: values[i][5] || '',
        linkDokumen: values[i][6] || '',
        linkPendukung: values[i][7] || ''
      });
    }
    listKeluar.reverse();
  }

  // 3. Surat Tugas
  const shTugas = ss.getSheetByName('Surat_Tugas');
  const listTugas = [];
  if (shTugas && shTugas.getLastRow() > 1) {
    const values = shTugas.getDataRange().getDisplayValues();
    for (let i = 1; i < values.length; i++) {
      listTugas.push({
        rowIndex: i + 1,
        noUrut: values[i][0] || '',
        tanggal: values[i][1] || '',
        nomorSurat: values[i][2] || '',
        tujuanSurat: values[i][3] || '',
        perihal: values[i][4] || '',
        linkDokumen: values[i][5] || '',
        linkPendukung: values[i][6] || ''
      });
    }
    listTugas.reverse();
  }

  // 4. Pindah Rayon
  const shRayon = ss.getSheetByName('Pindah_Rayon');
  const listRayon = [];
  if (shRayon && shRayon.getLastRow() > 1) {
    const values = shRayon.getDataRange().getDisplayValues();
    for (let i = 1; i < values.length; i++) {
      listRayon.push({
        rowIndex: i + 1,
        noUrut: values[i][0] || '',
        tanggal: values[i][1] || '',
        nomorSurat: values[i][2] || '',
        nama: values[i][3] || '',
        asalSekolah: values[i][4] || '',
        tujuanSekolah: values[i][5] || '',
        linkDokumen: values[i][6] || '',
        linkPendukung: values[i][7] || ''
      });
    }
    listRayon.reverse();
  }

  // 5. Legalisir
  const shLegalisir = ss.getSheetByName('Legalisir');
  const listLegalisir = [];
  if (shLegalisir && shLegalisir.getLastRow() > 1) {
    const values = shLegalisir.getDataRange().getDisplayValues();
    for (let i = 1; i < values.length; i++) {
      listLegalisir.push({
        rowIndex: i + 1,
        noUrut: values[i][0] || '',
        tanggal: values[i][1] || '',
        nomorSurat: values[i][2] || '',
        nama: values[i][3] || '',
        keterangan: values[i][4] || '',
        linkDokumen: values[i][5] || ''
      });
    }
    listLegalisir.reverse();
  }

  // 6. Daftar Template (Kecuali template_disposisi)
  const folderTemplate = getSubFolder(CONFIG.NAMA_FOLDER_TEMPLATE);
  const files = folderTemplate.getFilesByType(MimeType.GOOGLE_DOCS);
  const templates = [];
  while (files.hasNext()) {
    const f = files.next();
    if (f.getId() !== CONFIG.TEMPLATE_DISPOSISI_ID && f.getName().toLowerCase() !== 'template_disposisi') {
      templates.push({ id: f.getId(), name: f.getName() });
    }
  }

  const nextSM = getNextNumber('Surat_Masuk', settings['START_NO_MASUK'], true);
  const nextSK = getNextNumber('Surat_Keluar', settings['START_NO_KELUAR']);
  const nextST = getNextNumber('Surat_Tugas', settings['START_NO_TUGAS']);
  const nextPR = getNextNumber('Pindah_Rayon', settings['START_NO_PINDAH_RAYON']);
  const nextLG = getNextNumber('Legalisir', settings['START_NO_LEGALISIR']);

  return {
    stats: {
      totalMasuk: listMasuk.length,
      totalKeluar: listKeluar.length,
      totalTugas: listTugas.length,
      totalRayon: listRayon.length,
      totalLegalisir: listLegalisir.length,
      totalTemplate: templates.length
    },
    previewSM: nextSM,
    previewSK: `800/${nextSK}/04.1-LU/${CONFIG.TAHUN}`,
    previewST: `800/${nextST}-ST/04.1-LU/${CONFIG.TAHUN}`,
    previewPR: `800/${nextPR}/04.1-LU/${CONFIG.TAHUN}`,
    previewLG: `800/${nextLG}/04.1-LU/${CONFIG.TAHUN}`,
    suratMasuk: listMasuk,
    suratKeluar: listKeluar,
    suratTugas: listTugas,
    pindahRayon: listRayon,
    legalisir: listLegalisir,
    templates: templates,
    settings: settings
  };
}

// ================= HELPER UPLOAD ARSIP =================

function uploadArchiveFile(folderOrName, prefix, nomorSurat, fileData) {
  if (!fileData || !fileData.base64) return '';
  const folder = typeof folderOrName === 'string' ? getSubFolder(folderOrName) : folderOrName;
  const decoded = Utilities.base64Decode(fileData.base64);
  const safeNo = String(nomorSurat || '').replace(/[\/\\:*?"<>|]/g, '-');
  const safeName = `${prefix}_${safeNo}_${fileData.fileName}`;
  const blob = Utilities.newBlob(decoded, fileData.mimeType, safeName);
  return folder.createFile(blob).getUrl();
}

// ================= MODUL SURAT MASUK =================

function uploadScanFile(fileData, nomorSurat) {
  return uploadArchiveFile(getDisposisiScanFolder(), 'Scan', nomorSurat, fileData);
}

function generateKartuDisposisi(form) {
  const folderGabungan = getDisposisiScanFolder();
  const templateFile = DriveApp.getFileById(CONFIG.TEMPLATE_DISPOSISI_ID);
  const safeNo = form.nomorSurat.replace(/[\/\\:*?"<>|]/g, '-');
  const newFile = templateFile.makeCopy(`Disposisi_${safeNo}_${form.asalSurat}`, folderGabungan);

  const tglIndo = formatTanggalIndo(form.tanggal);
  const doc = DocumentApp.openById(newFile.getId());
  const body = doc.getBody();

  body.replaceText('{{KODE}}', form.kodeMasalah || '-');
  body.replaceText('{{ASAL}}', form.asalSurat || '-');
  body.replaceText('{{PERIHAL}}', form.perihal || '-');
  body.replaceText('{{TANGGAL}}', tglIndo);
  body.replaceText('{{NOMOR}}', form.nomorSurat || '-');
  body.replaceText('{{TGLNO}}', `${tglIndo} / ${form.nomorSurat}`);
  doc.saveAndClose();

  return newFile.getUrl();
}

const HEADERS_SURAT_MASUK = ['Kode_Masalah', 'Tanggal_Surat', 'Nomor_Surat', 'Asal_Surat', 'Perihal', 'Link_Scan', 'Link_Disposisi'];
const HEADERS_SURAT_KELUAR = ['No_Urut', 'Tanggal_Surat', 'Nomor_Surat', 'Tujuan_Surat', 'Perihal', 'Jenis_Template', 'Link_Dokumen', 'Link_Pendukung'];
const HEADERS_SURAT_TUGAS = ['No_Urut', 'Tanggal_Surat', 'Nomor_Surat', 'Tujuan_Surat', 'Perihal', 'Link_Dokumen', 'Link_Pendukung'];
const HEADERS_PINDAH_RAYON = ['No_Urut', 'Tanggal', 'Nomor_Surat', 'Nama', 'Asal_Sekolah', 'Tujuan_Sekolah', 'Link_Dokumen', 'Link_Pendukung'];
const HEADERS_LEGALISIR = ['No_Urut', 'Tanggal', 'Nomor_Surat', 'Nama', 'Keterangan', 'Link_Dokumen'];

function simpanSuratMasuk(form) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = getOrCreateSheet(ss, 'Surat_Masuk', HEADERS_SURAT_MASUK);
    const settings = getSystemSettings();
    const kodeMasalah = getNextNumber('Surat_Masuk', settings['START_NO_MASUK'], true);
    const formData = Object.assign({}, form, { kodeMasalah: kodeMasalah });

    const linkScan = uploadScanFile(form.fileScan, form.nomorSurat);
    const linkDisposisi = generateKartuDisposisi(formData);
    sheet.appendRow([kodeMasalah, form.tanggal, form.nomorSurat, form.asalSurat, form.perihal, linkScan, linkDisposisi]);

    return {
      status: 'success',
      message: `Surat Masuk (Kode Masalah: ${kodeMasalah}) & Kartu Disposisi berhasil disimpan!`,
      docUrl: linkDisposisi
    };
  } finally {
    lock.releaseLock();
  }
}

function updateSuratMasuk(form) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Surat_Masuk');
    const row = assertValidDataRow(sheet, form.rowIndex);
    const existingKode = sheet.getRange(row, 1).getDisplayValue();
    const kodeMasalah = (form.kodeMasalah && String(form.kodeMasalah).trim() !== '') ? String(form.kodeMasalah).trim() : existingKode;
    const formData = Object.assign({}, form, { kodeMasalah: kodeMasalah });

    let linkScan = form.existingLinkScan || '';
    if (form.fileScan && form.fileScan.base64) {
      linkScan = uploadScanFile(form.fileScan, form.nomorSurat);
    }
    const linkDisposisi = generateKartuDisposisi(formData);

    sheet.getRange(row, 1, 1, 7).setValues([[
      kodeMasalah, form.tanggal, form.nomorSurat, form.asalSurat, form.perihal, linkScan, linkDisposisi
    ]]);

    return { status: 'success', message: `Data Surat Masuk (${kodeMasalah}) & Disposisi diperbarui!`, docUrl: linkDisposisi };
  } finally {
    lock.releaseLock();
  }
}

function hapusSuratMasuk(rowIndex) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Surat_Masuk');
    const row = assertValidDataRow(sheet, rowIndex);
    sheet.deleteRow(row);
    return { status: 'success', message: 'Data Surat Masuk berhasil dihapus.' };
  } finally {
    lock.releaseLock();
  }
}

// ================= MODUL PENCATATAN NOMOR =================

function simpanSuratKeluar(form) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = getOrCreateSheet(ss, 'Surat_Keluar', HEADERS_SURAT_KELUAR);
    const settings = getSystemSettings();
    const noUrut = getNextNumber('Surat_Keluar', settings['START_NO_KELUAR']);
    const nomorResmi = `800/${noUrut}/04.1-LU/${CONFIG.TAHUN}`;
    const linkDokumen = uploadArchiveFile(CONFIG.NAMA_FOLDER_SURAT_KELUAR, 'Scan_SK', nomorResmi, form.fileScan);
    sheet.appendRow([noUrut, form.tanggal, nomorResmi, form.tujuanSurat, form.perihal, 'Pencatatan Nomor', linkDokumen, '']);
    return { status: 'success', message: `Nomor Surat Keluar dicatat: ${nomorResmi}`, docUrl: linkDokumen || null };
  } finally {
    lock.releaseLock();
  }
}

function updateSuratKeluar(form) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Surat_Keluar');
    const row = assertValidDataRow(sheet, form.rowIndex);
    const existing = sheet.getRange(row, 1, 1, 8).getDisplayValues()[0];
    const noUrut = existing[0];
    const nomorResmi = existing[2];
    const jenisTemplate = existing[5] || 'Pencatatan Nomor';
    const linkPendukung = existing[7] || '';

    let linkDokumen = form.existingLinkDokumen !== undefined ? form.existingLinkDokumen : (existing[6] || '');
    if (form.fileScan && form.fileScan.base64) {
      linkDokumen = uploadArchiveFile(CONFIG.NAMA_FOLDER_SURAT_KELUAR, 'Scan_SK', nomorResmi, form.fileScan);
    }

    sheet.getRange(row, 1, 1, 8).setValues([[
      noUrut, form.tanggal, nomorResmi, form.tujuanSurat, form.perihal, jenisTemplate, linkDokumen, linkPendukung
    ]]);

    return { status: 'success', message: `Data Surat Keluar (${nomorResmi}) berhasil diperbarui!`, docUrl: linkDokumen || null };
  } finally {
    lock.releaseLock();
  }
}

function hapusSuratKeluar(rowIndex) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Surat_Keluar');
    const row = assertValidDataRow(sheet, rowIndex);
    sheet.deleteRow(row);
    return { status: 'success', message: 'Data Surat Keluar berhasil dihapus.' };
  } finally {
    lock.releaseLock();
  }
}

function simpanSuratTugas(form) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = getOrCreateSheet(ss, 'Surat_Tugas', HEADERS_SURAT_TUGAS);
    const settings = getSystemSettings();
    const noUrut = getNextNumber('Surat_Tugas', settings['START_NO_TUGAS']);
    const nomorResmi = `800/${noUrut}-ST/04.1-LU/${CONFIG.TAHUN}`;
    const linkDokumen = uploadArchiveFile(CONFIG.NAMA_FOLDER_SURAT_TUGAS, 'Scan_ST', nomorResmi, form.fileScan);
    sheet.appendRow([noUrut, form.tanggal, nomorResmi, form.tujuanSurat, form.perihal, linkDokumen, '']);
    return { status: 'success', message: `Nomor Surat Tugas dicatat: ${nomorResmi}`, docUrl: linkDokumen || null };
  } finally {
    lock.releaseLock();
  }
}

function updateSuratTugas(form) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Surat_Tugas');
    const row = assertValidDataRow(sheet, form.rowIndex);
    const existing = sheet.getRange(row, 1, 1, 7).getDisplayValues()[0];
    const noUrut = existing[0];
    const nomorResmi = existing[2];
    const linkPendukung = existing[6] || '';

    let linkDokumen = form.existingLinkDokumen !== undefined ? form.existingLinkDokumen : (existing[5] || '');
    if (form.fileScan && form.fileScan.base64) {
      linkDokumen = uploadArchiveFile(CONFIG.NAMA_FOLDER_SURAT_TUGAS, 'Scan_ST', nomorResmi, form.fileScan);
    }

    sheet.getRange(row, 1, 1, 7).setValues([[
      noUrut, form.tanggal, nomorResmi, form.tujuanSurat, form.perihal, linkDokumen, linkPendukung
    ]]);

    return { status: 'success', message: `Data Surat Tugas (${nomorResmi}) berhasil diperbarui!`, docUrl: linkDokumen || null };
  } finally {
    lock.releaseLock();
  }
}

function hapusSuratTugas(rowIndex) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Surat_Tugas');
    const row = assertValidDataRow(sheet, rowIndex);
    sheet.deleteRow(row);
    return { status: 'success', message: 'Data Surat Tugas berhasil dihapus.' };
  } finally {
    lock.releaseLock();
  }
}

// ================= MODUL PINDAH RAYON =================

function simpanPindahRayon(form) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = getOrCreateSheet(ss, 'Pindah_Rayon', HEADERS_PINDAH_RAYON);
    const settings = getSystemSettings();
    const noUrut = getNextNumber('Pindah_Rayon', settings['START_NO_PINDAH_RAYON']);
    const nomorResmi = `800/${noUrut}/04.1-LU/${CONFIG.TAHUN}`;
    const linkDokumen = uploadArchiveFile(CONFIG.NAMA_FOLDER_PINDAH_RAYON, 'Scan_PR', nomorResmi, form.fileScan);
    sheet.appendRow([noUrut, form.tanggal, nomorResmi, form.nama, form.asalSekolah, form.tujuanSekolah, linkDokumen, '']);
    return { status: 'success', message: `Nomor Pindah Rayon dicatat: ${nomorResmi}`, docUrl: linkDokumen || null };
  } finally {
    lock.releaseLock();
  }
}

function updatePindahRayon(form) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Pindah_Rayon');
    const row = assertValidDataRow(sheet, form.rowIndex);
    const existing = sheet.getRange(row, 1, 1, 8).getDisplayValues()[0];
    const noUrut = existing[0];
    const nomorResmi = existing[2];
    const linkPendukung = existing[7] || '';

    let linkDokumen = form.existingLinkDokumen !== undefined ? form.existingLinkDokumen : (existing[6] || '');
    if (form.fileScan && form.fileScan.base64) {
      linkDokumen = uploadArchiveFile(CONFIG.NAMA_FOLDER_PINDAH_RAYON, 'Scan_PR', nomorResmi, form.fileScan);
    }

    sheet.getRange(row, 1, 1, 8).setValues([[
      noUrut, form.tanggal, nomorResmi, form.nama, form.asalSekolah, form.tujuanSekolah, linkDokumen, linkPendukung
    ]]);

    return { status: 'success', message: `Data Pindah Rayon (${nomorResmi}) berhasil diperbarui!`, docUrl: linkDokumen || null };
  } finally {
    lock.releaseLock();
  }
}

function hapusPindahRayon(rowIndex) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Pindah_Rayon');
    const row = assertValidDataRow(sheet, rowIndex);
    sheet.deleteRow(row);
    return { status: 'success', message: 'Data Pindah Rayon berhasil dihapus.' };
  } finally {
    lock.releaseLock();
  }
}

// ================= MODUL LEGALISIR =================

function simpanLegalisir(form) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = getOrCreateSheet(ss, 'Legalisir', HEADERS_LEGALISIR);
    const settings = getSystemSettings();
    const noUrut = getNextNumber('Legalisir', settings['START_NO_LEGALISIR']);
    const nomorResmi = `800/${noUrut}/04.1-LU/${CONFIG.TAHUN}`;
    const linkDokumen = uploadArchiveFile(CONFIG.NAMA_FOLDER_LEGALISIR, 'Scan_LG', nomorResmi, form.fileScan);
    sheet.appendRow([noUrut, form.tanggal, nomorResmi, form.nama, form.keterangan, linkDokumen]);
    return { status: 'success', message: `Nomor Legalisir dicatat: ${nomorResmi}`, docUrl: linkDokumen || null };
  } finally {
    lock.releaseLock();
  }
}

function updateLegalisir(form) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Legalisir');
    const row = assertValidDataRow(sheet, form.rowIndex);
    const existing = sheet.getRange(row, 1, 1, 6).getDisplayValues()[0];
    const noUrut = existing[0];
    const nomorResmi = existing[2];

    let linkDokumen = form.existingLinkDokumen !== undefined ? form.existingLinkDokumen : (existing[5] || '');
    if (form.fileScan && form.fileScan.base64) {
      linkDokumen = uploadArchiveFile(CONFIG.NAMA_FOLDER_LEGALISIR, 'Scan_LG', nomorResmi, form.fileScan);
    }

    sheet.getRange(row, 1, 1, 6).setValues([[
      noUrut, form.tanggal, nomorResmi, form.nama, form.keterangan, linkDokumen
    ]]);

    return { status: 'success', message: `Data Legalisir (${nomorResmi}) berhasil diperbarui!`, docUrl: linkDokumen || null };
  } finally {
    lock.releaseLock();
  }
}

function hapusLegalisir(rowIndex) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Legalisir');
    const row = assertValidDataRow(sheet, rowIndex);
    sheet.deleteRow(row);
    return { status: 'success', message: 'Data Legalisir berhasil dihapus.' };
  } finally {
    lock.releaseLock();
  }
}

// ================= MODUL PEMBUATAN SURAT + TTD PIMPINAN =================

function detectTemplateCategory(templateName) {
  const normalized = String(templateName || '')
    .replace(/([a-z])([A-Z])/g, '$1 $2')
    .replace(/[_\-]+/g, ' ')
    .toLowerCase();
  if (normalized.includes('surat tugas')) return 'tugas';
  if (normalized.includes('pindah rayon')) return 'rayon';
  if (normalized.includes('legalisir')) return 'legalisir';
  return 'keluar';
}

function findDynamicField(fields, patterns, fallback) {
  const keys = Object.keys(fields || {});
  for (let i = 0; i < patterns.length; i++) {
    const rx = patterns[i];
    const matchKey = keys.find(k => rx.test(k));
    if (matchKey && String(fields[matchKey]).trim() !== '') {
      return String(fields[matchKey]).trim();
    }
  }
  return fallback || '';
}

function getTemplateFields(templateId) {
  const doc = DocumentApp.openById(templateId);
  const text = doc.getBody().getText();
  const matches = text.match(/\{\{([^}]+)\}\}/g) || [];
  
  const autoTags = [
    'tanggal_surat', 'no_urut', 'tahun', 'nomor_surat',
    'ttd_header', 'ttd_nama', 'ttd_pangkat', 'ttd_nip'
  ];
  const uniqueFields = [];
  
  matches.forEach(tag => {
    const cleanKey = tag.replace(/\{\{|\}\}/g, '').trim();
    if (!autoTags.includes(cleanKey.toLowerCase()) && !uniqueFields.includes(cleanKey)) {
      uniqueFields.push(cleanKey);
    }
  });
  return uniqueFields;
}

function buatSuratDariTemplate(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const settings = getSystemSettings();
    const category = detectTemplateCategory(payload.templateName);
    const fields = payload.dynamicFields || {};

    const perihalOtomatis = payload.templateName
      .replace(/^Template[_\s-]*/i, '')
      .replace(/_/g, ' ')
      .trim();

    let sheetName = 'Surat_Keluar';
    let headers = HEADERS_SURAT_KELUAR;
    let startSettingKey = 'START_NO_KELUAR';
    let folderName = CONFIG.NAMA_FOLDER_SURAT_KELUAR;
    let filePrefix = 'SK';
    let nomorSuffix = '';

    if (category === 'tugas') {
      sheetName = 'Surat_Tugas';
      headers = HEADERS_SURAT_TUGAS;
      startSettingKey = 'START_NO_TUGAS';
      folderName = CONFIG.NAMA_FOLDER_SURAT_TUGAS;
      filePrefix = 'ST';
      nomorSuffix = '-ST';
    } else if (category === 'rayon') {
      sheetName = 'Pindah_Rayon';
      headers = HEADERS_PINDAH_RAYON;
      startSettingKey = 'START_NO_PINDAH_RAYON';
      folderName = CONFIG.NAMA_FOLDER_PINDAH_RAYON;
      filePrefix = 'PR';
      nomorSuffix = '';
    } else if (category === 'legalisir') {
      sheetName = 'Legalisir';
      headers = HEADERS_LEGALISIR;
      startSettingKey = 'START_NO_LEGALISIR';
      folderName = CONFIG.NAMA_FOLDER_LEGALISIR;
      filePrefix = 'LG';
      nomorSuffix = '';
    }

    const sheet = getOrCreateSheet(ss, sheetName, headers);
    const noUrut = getNextNumber(sheetName, settings[startSettingKey]);
    const nomorResmi = `800/${noUrut}${nomorSuffix}/04.1-LU/${CONFIG.TAHUN}`;
    const tglIndo = formatTanggalIndo(payload.tanggal);

    const targetFolder = getSubFolder(folderName);
    const templateFile = DriveApp.getFileById(payload.templateId);
    const namaFileBaru = `${filePrefix}_${noUrut}_${perihalOtomatis}_${payload.tujuanSurat}`;
    const newFile = templateFile.makeCopy(namaFileBaru, targetFolder);

    const doc = DocumentApp.openById(newFile.getId());
    const body = doc.getBody();

    // 1. Isi variabel tanggal & penomoran
    body.replaceText('{{tanggal_surat}}', tglIndo);
    body.replaceText('{{no_urut}}', noUrut);
    body.replaceText('{{tahun}}', CONFIG.TAHUN);
    body.replaceText('{{nomor_surat}}', nomorResmi);

    // 2. Isi variabel TTD Pimpinan sesuai pilihan (atau default TTD_AKTIF)
    const slot = ['1', '2', '3'].includes(String(payload.ttdSlot))
      ? String(payload.ttdSlot)
      : (settings['TTD_AKTIF'] || '1');
    const ttdHeader = settings[`TTD_${slot}_HEADER`] || settings['TTD_HEADER'] || '';
    const ttdNama = settings[`TTD_${slot}_NAMA`] || settings['TTD_NAMA'] || '';
    const ttdPangkat = settings[`TTD_${slot}_PANGKAT`] || settings['TTD_PANGKAT'] || '';
    const ttdNip = settings[`TTD_${slot}_NIP`] || settings['TTD_NIP'] || '';

    body.replaceText('{{ttd_header}}', ttdHeader);
    body.replaceText('{{ttd_nama}}', ttdNama);
    body.replaceText('{{ttd_pangkat}}', ttdPangkat);
    body.replaceText('{{ttd_nip}}', ttdNip);

    // 3. Isi variabel dinamis dari form
    Object.keys(fields).forEach(key => {
      body.replaceText(`{{${key}}}`, fields[key] || '');
    });

    doc.saveAndClose();
    const docUrl = newFile.getUrl();
    const linkPendukung = uploadArchiveFile(getSuratPendukungFolder(), `Pendukung_${filePrefix}`, nomorResmi, payload.filePendukung);

    if (category === 'tugas') {
      if (sheet.getLastRow() >= 1 && !sheet.getRange(1, 7).getDisplayValue()) {
        sheet.getRange(1, 7).setValue('Link_Pendukung');
      }
      const perihalTugas = findDynamicField(fields, [/perihal/i, /kegiatan/i, /maksud/i, /tugas/i], perihalOtomatis);
      sheet.appendRow([noUrut, payload.tanggal, nomorResmi, payload.tujuanSurat, perihalTugas, docUrl, linkPendukung]);
    } else if (category === 'rayon') {
      if (sheet.getLastRow() >= 1 && !sheet.getRange(1, 8).getDisplayValue()) {
        sheet.getRange(1, 8).setValue('Link_Pendukung');
      }
      const namaRayon = findDynamicField(fields, [/^nama$/i, /nama/i], payload.tujuanSurat);
      const asalSekolah = findDynamicField(fields, [/asal/i, /unit_kerja/i], '-');
      const tujuanSekolah = findDynamicField(fields, [/tujuan_sekolah/i, /tujuan/i, /pindah/i], payload.tujuanSurat);
      sheet.appendRow([noUrut, payload.tanggal, nomorResmi, namaRayon, asalSekolah, tujuanSekolah, docUrl, linkPendukung]);
    } else if (category === 'legalisir') {
      const namaLegalisir = findDynamicField(fields, [/^nama$/i, /nama/i], payload.tujuanSurat);
      const ketLegalisir = findDynamicField(fields, [/keterangan/i, /perihal/i], perihalOtomatis);
      sheet.appendRow([noUrut, payload.tanggal, nomorResmi, namaLegalisir, ketLegalisir, docUrl || linkPendukung]);
    } else {
      if (sheet.getLastRow() >= 1 && !sheet.getRange(1, 8).getDisplayValue()) {
        sheet.getRange(1, 8).setValue('Link_Pendukung');
      }
      sheet.appendRow([
        noUrut, payload.tanggal, nomorResmi, payload.tujuanSurat, perihalOtomatis, payload.templateName, docUrl, linkPendukung
      ]);
    }

    const labelKategori = category === 'tugas'
      ? 'Surat Tugas'
      : category === 'rayon'
        ? 'Pindah Rayon'
        : category === 'legalisir'
          ? 'Legalisir'
          : 'Surat Keluar';

    return {
      status: 'success',
      message: `${labelKategori} "${perihalOtomatis}" selesai dibuat & tercatat dengan Nomor: ${nomorResmi}`,
      docUrl: docUrl,
      pendukungUrl: linkPendukung || null
    };
  } finally {
    lock.releaseLock();
  }
}
