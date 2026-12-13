const CONFIG = {
  SPREADSHEET_ID: '1IQY76JFCMxuxKz2w40fqsTUyhTfz_MkqMkoF5ZaeP2M',
  FOLDER_ROOT_ID: '1BzigtS6yYQJTlwtVcxfdDYRF5PjM2Jwv',
  TEMPLATE_DISPOSISI_ID: '1-LlsE1-SgNc2Fr9M7cyOjKA0lixVJeKJfToi9CkM_18',
  NAMA_FOLDER_DISPOSISI_SCAN: 'Disposisi_dan_Scan_Surat',
  NAMA_FOLDER_TEMPLATE: 'Template_Surat',
  NAMA_FOLDER_SURAT_KELUAR: 'Surat_Keluar',
  NAMA_FOLDER_SURAT_TUGAS: 'Surat_Tugas',
  TAHUN: '2026'
};

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('E-Surat | Dinas Pendidikan Kab. Lampung Utara')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

// ================= HELPER SYSTEM & SETTING =================

function getSubFolder(folderName) {
  const root = DriveApp.getFolderById(CONFIG.FOLDER_ROOT_ID);
  const folders = root.getFoldersByName(folderName);
  return folders.hasNext() ? folders.next() : root.createFolder(folderName);
}

// Pastikan Sheet Pengaturan_Sistem tersedia (Menyimpan PIN Login & Data TTD Pimpinan)
function getOrCreateSettingsSheet() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName('Pengaturan_Sistem');
  if (!sheet) {
    sheet = ss.insertSheet('Pengaturan_Sistem');
    sheet.appendRow(['Key', 'Value']);
    sheet.appendRow(['PIN_LOGIN', '123456']);
    sheet.appendRow(['NAMA_USER', 'Staf Sekretariat Disdik']);
    sheet.appendRow(['JABATAN_USER', 'Subbag Umum & Kepegawaian']);
    sheet.appendRow(['TTD_HEADER', 'An. KEPALA DINAS\nSEKRETARIS,\nUb. Kasubbag Umum dan Kepegawaian']);
    sheet.appendRow(['TTD_NAMA', 'Elsi Sari, S.E., M.M.']);
    sheet.appendRow(['TTD_PANGKAT', 'Penata TK.I']);
    sheet.appendRow(['TTD_NIP', '19750809 200701 2 018']);
  }
  return sheet;
}

function getSystemSettings() {
  const sheet = getOrCreateSettingsSheet();
  const data = sheet.getDataRange().getDisplayValues();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    map[data[i][0]] = data[i][1];
  }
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

// Simpan Pengaturan TTD Pimpinan & PIN
function saveSystemSettings(form) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getOrCreateSettingsSheet();
    const data = sheet.getDataRange().getDisplayValues();
    const updates = {
      'TTD_HEADER': form.ttdHeader,
      'TTD_NAMA': form.ttdNama,
      'TTD_PANGKAT': form.ttdPangkat,
      'TTD_NIP': form.ttdNip,
      'NAMA_USER': form.namaUser,
      'JABATAN_USER': form.jabatanUser
    };
    if (form.pinBaru && form.pinBaru.trim() !== '') {
      updates['PIN_LOGIN'] = form.pinBaru.trim();
    }

    for (let i = 1; i < data.length; i++) {
      const key = data[i][0];
      if (updates.hasOwnProperty(key)) {
        sheet.getRange(i + 1, 2).setValue(updates[key]);
      }
    }
    return { status: 'success', message: 'Pengaturan TTD Pimpinan & Akun berhasil diperbarui!' };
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

function getNextNumber(sheetName) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() <= 1) {
    return '001';
  }
  const colValues = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getDisplayValues();
  let maxNum = 0;
  for (let i = 0; i < colValues.length; i++) {
    const num = parseInt(String(colValues[i][0]).trim(), 10);
    if (!isNaN(num) && num > maxNum) {
      maxNum = num;
    }
  }
  return String(maxNum + 1).padStart(3, '0');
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
        linkDokumen: values[i][6] || ''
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
        linkDokumen: values[i][5] || ''
      });
    }
    listTugas.reverse();
  }

  // 4. Daftar Template (Kecuali template_disposisi)
  const folderTemplate = getSubFolder(CONFIG.NAMA_FOLDER_TEMPLATE);
  const files = folderTemplate.getFilesByType(MimeType.GOOGLE_DOCS);
  const templates = [];
  while (files.hasNext()) {
    const f = files.next();
    if (f.getId() !== CONFIG.TEMPLATE_DISPOSISI_ID && f.getName().toLowerCase() !== 'template_disposisi') {
      templates.push({ id: f.getId(), name: f.getName() });
    }
  }

  const nextSK = getNextNumber('Surat_Keluar');
  const nextST = getNextNumber('Surat_Tugas');

  return {
    stats: {
      totalMasuk: listMasuk.length,
      totalKeluar: listKeluar.length,
      totalTugas: listTugas.length,
      totalTemplate: templates.length
    },
    previewSK: `800/${nextSK}/04.1-LU/${CONFIG.TAHUN}`,
    previewST: `800/${nextST}-ST/04.1-LU/${CONFIG.TAHUN}`,
    suratMasuk: listMasuk,
    suratKeluar: listKeluar,
    suratTugas: listTugas,
    templates: templates,
    settings: settings
  };
}

// ================= HELPER UPLOAD ARSIP =================

function uploadArchiveFile(folderName, prefix, nomorSurat, fileData) {
  if (!fileData || !fileData.base64) return '';
  const folder = getSubFolder(folderName);
  const decoded = Utilities.base64Decode(fileData.base64);
  const safeNo = String(nomorSurat || '').replace(/[\/\\:*?"<>|]/g, '-');
  const safeName = `${prefix}_${safeNo}_${fileData.fileName}`;
  const blob = Utilities.newBlob(decoded, fileData.mimeType, safeName);
  return folder.createFile(blob).getUrl();
}

// ================= MODUL SURAT MASUK =================

function uploadScanFile(fileData, nomorSurat) {
  return uploadArchiveFile(CONFIG.NAMA_FOLDER_DISPOSISI_SCAN, 'Scan', nomorSurat, fileData);
}

function generateKartuDisposisi(form) {
  const folderGabungan = getSubFolder(CONFIG.NAMA_FOLDER_DISPOSISI_SCAN);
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
const HEADERS_SURAT_KELUAR = ['No_Urut', 'Tanggal_Surat', 'Nomor_Surat', 'Tujuan_Surat', 'Perihal', 'Jenis_Template', 'Link_Dokumen'];
const HEADERS_SURAT_TUGAS = ['No_Urut', 'Tanggal_Surat', 'Nomor_Surat', 'Tujuan_Surat', 'Perihal', 'Link_Dokumen'];

function simpanSuratMasuk(form) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = getOrCreateSheet(ss, 'Surat_Masuk', HEADERS_SURAT_MASUK);
    const linkScan = uploadScanFile(form.fileScan, form.nomorSurat);
    const linkDisposisi = generateKartuDisposisi(form);
    sheet.appendRow([form.kodeMasalah, form.tanggal, form.nomorSurat, form.asalSurat, form.perihal, linkScan, linkDisposisi]);

    return { status: 'success', message: 'Surat Masuk & Kartu Disposisi berhasil disimpan!', docUrl: linkDisposisi };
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

    let linkScan = form.existingLinkScan || '';
    if (form.fileScan && form.fileScan.base64) {
      linkScan = uploadScanFile(form.fileScan, form.nomorSurat);
    }
    const linkDisposisi = generateKartuDisposisi(form);

    sheet.getRange(row, 1, 1, 7).setValues([[
      form.kodeMasalah, form.tanggal, form.nomorSurat, form.asalSurat, form.perihal, linkScan, linkDisposisi
    ]]);

    return { status: 'success', message: 'Data Surat Masuk & Disposisi diperbarui!', docUrl: linkDisposisi };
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
    const noUrut = getNextNumber('Surat_Keluar');
    const nomorResmi = `800/${noUrut}/04.1-LU/${CONFIG.TAHUN}`;
    const linkDokumen = uploadArchiveFile(CONFIG.NAMA_FOLDER_SURAT_KELUAR, 'Scan_SK', nomorResmi, form.fileScan);
    sheet.appendRow([noUrut, form.tanggal, nomorResmi, form.tujuanSurat, form.perihal, 'Pencatatan Nomor', linkDokumen]);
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
    const existing = sheet.getRange(row, 1, 1, 7).getDisplayValues()[0];
    const noUrut = existing[0];
    const nomorResmi = existing[2];
    const jenisTemplate = existing[5] || 'Pencatatan Nomor';

    let linkDokumen = form.existingLinkDokumen !== undefined ? form.existingLinkDokumen : (existing[6] || '');
    if (form.fileScan && form.fileScan.base64) {
      linkDokumen = uploadArchiveFile(CONFIG.NAMA_FOLDER_SURAT_KELUAR, 'Scan_SK', nomorResmi, form.fileScan);
    }

    sheet.getRange(row, 1, 1, 7).setValues([[
      noUrut, form.tanggal, nomorResmi, form.tujuanSurat, form.perihal, jenisTemplate, linkDokumen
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
    const noUrut = getNextNumber('Surat_Tugas');
    const nomorResmi = `800/${noUrut}-ST/04.1-LU/${CONFIG.TAHUN}`;
    const linkDokumen = uploadArchiveFile(CONFIG.NAMA_FOLDER_SURAT_TUGAS, 'Scan_ST', nomorResmi, form.fileScan);
    sheet.appendRow([noUrut, form.tanggal, nomorResmi, form.tujuanSurat, form.perihal, linkDokumen]);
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
    const existing = sheet.getRange(row, 1, 1, 6).getDisplayValues()[0];
    const noUrut = existing[0];
    const nomorResmi = existing[2];

    let linkDokumen = form.existingLinkDokumen !== undefined ? form.existingLinkDokumen : (existing[5] || '');
    if (form.fileScan && form.fileScan.base64) {
      linkDokumen = uploadArchiveFile(CONFIG.NAMA_FOLDER_SURAT_TUGAS, 'Scan_ST', nomorResmi, form.fileScan);
    }

    sheet.getRange(row, 1, 1, 6).setValues([[
      noUrut, form.tanggal, nomorResmi, form.tujuanSurat, form.perihal, linkDokumen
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

// ================= MODUL PEMBUATAN SURAT + TTD PIMPINAN =================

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
    const sheet = getOrCreateSheet(ss, 'Surat_Keluar', HEADERS_SURAT_KELUAR);

    const settings = getSystemSettings();
    const noUrut = getNextNumber('Surat_Keluar');
    const nomorResmi = `800/${noUrut}/04.1-LU/${CONFIG.TAHUN}`;
    const tglIndo = formatTanggalIndo(payload.tanggal);

    const perihalOtomatis = payload.templateName
      .replace(/^Template[_\s-]*/i, '')
      .replace(/_/g, ' ')
      .trim();

    const folderKeluar = getSubFolder(CONFIG.NAMA_FOLDER_SURAT_KELUAR);
    const templateFile = DriveApp.getFileById(payload.templateId);
    const namaFileBaru = `SK_${noUrut}_${perihalOtomatis}_${payload.tujuanSurat}`;
    const newFile = templateFile.makeCopy(namaFileBaru, folderKeluar);

    const doc = DocumentApp.openById(newFile.getId());
    const body = doc.getBody();

    // 1. Isi variabel tanggal & penomoran
    body.replaceText('{{tanggal_surat}}', tglIndo);
    body.replaceText('{{no_urut}}', noUrut);
    body.replaceText('{{tahun}}', CONFIG.TAHUN);
    body.replaceText('{{nomor_surat}}', nomorResmi);

    // 2. Isi variabel TTD Pimpinan dari Menu Pengaturan
    body.replaceText('{{ttd_header}}', settings['TTD_HEADER'] || '');
    body.replaceText('{{ttd_nama}}', settings['TTD_NAMA'] || '');
    body.replaceText('{{ttd_pangkat}}', settings['TTD_PANGKAT'] || '');
    body.replaceText('{{ttd_nip}}', settings['TTD_NIP'] || '');

    // 3. Isi variabel dinamis dari form
    const fields = payload.dynamicFields || {};
    Object.keys(fields).forEach(key => {
      body.replaceText(`{{${key}}}`, fields[key] || '');
    });

    doc.saveAndClose();
    const docUrl = newFile.getUrl();

    sheet.appendRow([
      noUrut, payload.tanggal, nomorResmi, payload.tujuanSurat, perihalOtomatis, payload.templateName, docUrl
    ]);

    return {
      status: 'success',
      message: `Surat "${perihalOtomatis}" selesai dibuat & tercatat dengan Nomor: ${nomorResmi}`,
      docUrl: docUrl
    };
  } finally {
    lock.releaseLock();
  }
}