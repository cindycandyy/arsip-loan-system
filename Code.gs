/**
 * Sistem Manajemen Peminjaman Arsip Digital
 * Terintegrasi dengan Google Sheets, Google Form, dan notifikasi email otomatis.
 *
 * 
 */

const CONFIG = {
  SHEETS: {
    ARSIP: 'Daftar Arsip',
    PINJAM: 'Peminjaman',
    REKAP: 'Rekap',
  },
  STATUS: {
    TERSEDIA: 'Tersedia',
    DIPINJAM: 'Dipinjam',
    KEMBALI: 'Dikembalikan',
    DITOLAK: 'Ditolak',
  },
  COL_ARSIP: {
    KODE: 0,
    JUDUL: 1,
    KATEGORI: 2,
    TAHUN: 3,
    BOX: 4,
    STATUS: 5,
  },
  COL_PINJAM: {
    ID: 0,
    WAKTU: 1,
    KODE: 2,
    JUDUL: 3,
    NAMA: 4,
    UNIT: 5,
    EMAIL: 6,
    BATAS: 7,
    KEMBALI: 8,
    STATUS: 9,
  },
  REMINDER_HOUR: 8,
  LOCK_TIMEOUT_MS: 15000,
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Arsip')
    .addItem('Tandai dikembalikan', 'tandaiDikembalikan')
    .addItem('Perbarui pilihan form', 'updateFormChoices')
    .addItem('Kirim pengingat sekarang', 'sendOverdueReminders')
    .addItem('Buat rekap', 'buatRekap')
    .addSeparator()
    .addItem('Inisialisasi sistem', 'setup')
    .addToUi();
}

/**
 * Inisialisasi struktur sheet, data awal, Google Form, dan trigger otomatisasi.
 */
function setup() {
  const arsipSheet = getOrCreateSheet(CONFIG.SHEETS.ARSIP);
  const pinjamSheet = getOrCreateSheet(CONFIG.SHEETS.PINJAM);

  const headerArsip = [['Kode Arsip', 'Judul / Uraian', 'Kategori', 'Tahun', 'Lokasi Box', 'Status']];
  arsipSheet.getRange(1, 1, 1, headerArsip[0].length).setValues(headerArsip);
  applyHeaderStyle(arsipSheet, headerArsip[0].length);

  const headerPinjam = [[
    'ID', 'Waktu Pengajuan', 'Kode Arsip', 'Judul', 'Nama Peminjam',
    'Unit', 'Email', 'Batas Kembali', 'Tanggal Kembali', 'Status',
  ]];
  pinjamSheet.getRange(1, 1, 1, headerPinjam[0].length).setValues(headerPinjam);
  applyHeaderStyle(pinjamSheet, headerPinjam[0].length);

  pinjamSheet.getRange('B:B').setNumberFormat('dd/MM/yyyy HH:mm');
  pinjamSheet.getRange('H:I').setNumberFormat('dd/MM/yyyy');

  if (arsipSheet.getLastRow() < 2) {
    seedDummyArsip(arsipSheet);
  }

  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList([CONFIG.STATUS.TERSEDIA, CONFIG.STATUS.DIPINJAM], true)
    .setAllowInvalid(false)
    .build();

  const totalRows = Math.max(arsipSheet.getLastRow() - 1, 1);
  arsipSheet.getRange(2, CONFIG.COL_ARSIP.STATUS + 1, totalRows, 1).setDataValidation(statusRule);

  arsipSheet.autoResizeColumns(1, headerArsip[0].length);
  pinjamSheet.autoResizeColumns(1, headerPinjam[0].length);

  const form = getOrCreateForm();
  updateFormChoices();
  configureTriggers(form);

  const formUrl = form.getPublishedUrl();
  console.info(`Form URL: ${formUrl}`);

  SpreadsheetApp.getUi().alert(
    `Inisialisasi selesai.\n\nLink Form Peminjaman:\n${formUrl}\n\n` +
    `Trigger pengingat keterlambatan harian pukul 08.00 WIB telah aktif.`
  );
}

function seedDummyArsip(sheet) {
  const kategoriList = ['Surat Masuk', 'Surat Keluar', 'Keuangan', 'Kepegawaian', 'Laporan'];
  const rows = [];

  for (let i = 1; i <= 15; i++) {
    const tahun = 2019 + (i % 6);
    const kategori = kategoriList[(i - 1) % kategoriList.length];
    const nomorUrut = String(i).padStart(3, '0');
    const nomorBox = String(Math.floor((i - 1) / 5) + 1).padStart(2, '0');

    rows.push([
      `ARS-${tahun}-${nomorUrut}`,
      `${kategori} Nomor ${nomorUrut}`,
      kategori,
      tahun,
      `BOX-${nomorBox}`,
      CONFIG.STATUS.TERSEDIA,
    ]);
  }

  sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
}

function getOrCreateSheet(sheetName) {
  const ss = SpreadsheetApp.getActive();
  const existing = ss.getSheetByName(sheetName);
  if (existing) return existing;

  const sheets = ss.getSheets();
  if (sheets.length === 1 && sheets[0].getLastRow() === 0) {
    sheets[0].setName(sheetName);
    return sheets[0];
  }

  return ss.insertSheet(sheetName);
}

function applyHeaderStyle(sheet, colCount) {
  sheet.getRange(1, 1, 1, colCount)
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#1f4e79')
    .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
}

function getOrCreateForm() {
  const scriptProps = PropertiesService.getScriptProperties();
  const savedId = scriptProps.getProperty('FORM_ID');

  if (savedId) {
    try {
      return FormApp.openById(savedId);
    } catch (e) {
      console.warn('Form lama tidak ditemukan, membuat form baru.');
    }
  }

  const form = FormApp.create('Form Peminjaman Arsip');
  form.setDescription('Ajukan peminjaman dokumen arsip. Daftar pilihan hanya menampilkan arsip yang tersedia.');
  form.setCollectEmail(false);

  form.addListItem()
    .setTitle('Pilih Arsip')
    .setChoiceValues(['(Memuat daftar arsip...)'])
    .setRequired(true);

  form.addTextItem().setTitle('Nama Peminjam').setRequired(true);
  form.addTextItem().setTitle('Unit / Bagian').setRequired(true);

  const emailValidation = FormApp.createTextValidation().requireTextIsEmail().build();
  form.addTextItem()
    .setTitle('Email')
    .setRequired(true)
    .setValidation(emailValidation);

  form.addDateItem().setTitle('Batas Pengembalian').setRequired(true);

  scriptProps.setProperty('FORM_ID', form.getId());
  return form;
}

/**
 * Menyinkronkan dropdown Google Form dengan daftar arsip berstatus Tersedia.
 */
function updateFormChoices() {
  const formId = PropertiesService.getScriptProperties().getProperty('FORM_ID');
  if (!formId) return;

  const form = FormApp.openById(formId);
  const arsipSheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEETS.ARSIP);
  const lastRow = arsipSheet.getLastRow();
  const availableItems = [];

  if (lastRow >= 2) {
    const records = arsipSheet.getRange(2, 1, lastRow - 1, 6).getValues();
    records.forEach((row) => {
      const kode = row[CONFIG.COL_ARSIP.KODE];
      const judul = row[CONFIG.COL_ARSIP.JUDUL];
      const status = row[CONFIG.COL_ARSIP.STATUS];

      if (kode && status === CONFIG.STATUS.TERSEDIA) {
        availableItems.push(`${kode} - ${judul}`);
      }
    });
  }

  const choices = availableItems.length > 0 ? availableItems : ['(Tidak ada arsip tersedia)'];
  const listItem = form.getItems(FormApp.ItemType.LIST)[0].asListItem();
  listItem.setChoiceValues(choices);
}

function configureTriggers(form) {
  const managedHandlers = ['onFormSubmit', 'sendOverdueReminders'];

  ScriptApp.getProjectTriggers().forEach((trigger) => {
    if (managedHandlers.includes(trigger.getHandlerFunction())) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('onFormSubmit')
    .forForm(form)
    .onFormSubmit()
    .create();

  ScriptApp.newTrigger('sendOverdueReminders')
    .timeBased()
    .everyDays(1)
    .atHour(CONFIG.REMINDER_HOUR)
    .create();
}

/**
 * Handler otomatis ketika ada pengajuan masuk dari Google Form.
 * Menggunakan LockService untuk mencegah race condition pada arsip yang sama.
 */
function onFormSubmit(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);

  try {
    const payload = {};
    e.response.getItemResponses().forEach((item) => {
      payload[item.getItem().getTitle()] = item.getResponse();
    });

    const rawSelection = String(payload['Pilih Arsip'] || '');
    const kodeArsip = rawSelection.split(' - ')[0].trim().toUpperCase();
    const nama = String(payload['Nama Peminjam'] || '').trim();
    const unit = String(payload['Unit / Bagian'] || '').trim();
    const email = String(payload['Email'] || '').trim();
    const batasKembali = parseIsoDate(String(payload['Batas Pengembalian'] || ''));

    const ss = SpreadsheetApp.getActive();
    const arsipSheet = ss.getSheetByName(CONFIG.SHEETS.ARSIP);
    const pinjamSheet = ss.getSheetByName(CONFIG.SHEETS.PINJAM);

    const rowIndex = findArsipRow(arsipSheet, kodeArsip);
    const idTransaksi = `PJM-${String(Math.max(pinjamSheet.getLastRow(), 1)).padStart(4, '0')}`;
    const judulArsip = rowIndex > 0 ? arsipSheet.getRange(rowIndex, CONFIG.COL_ARSIP.JUDUL + 1).getValue() : '';

    const isAvailable = rowIndex > 0 &&
      arsipSheet.getRange(rowIndex, CONFIG.COL_ARSIP.STATUS + 1).getValue() === CONFIG.STATUS.TERSEDIA;

    if (!isAvailable) {
      pinjamSheet.appendRow([
        idTransaksi, new Date(), kodeArsip, judulArsip, nama,
        unit, email, batasKembali, '', CONFIG.STATUS.DITOLAK,
      ]);

      sendNotificationEmail(
        email,
        'Peminjaman arsip ditolak',
        `Halo ${nama},\n\nArsip ${kodeArsip} sudah dipinjam atau tidak tersedia. Silakan ajukan ulang dengan memilih arsip lain pada form.\n`
      );
      updateFormChoices();
      return;
    }

    pinjamSheet.appendRow([
      idTransaksi, new Date(), kodeArsip, judulArsip, nama,
      unit, email, batasKembali, '', CONFIG.STATUS.DIPINJAM,
    ]);

    arsipSheet.getRange(rowIndex, CONFIG.COL_ARSIP.STATUS + 1).setValue(CONFIG.STATUS.DIPINJAM);
    updateFormChoices();

    sendNotificationEmail(
      email,
      'Peminjaman arsip dikonfirmasi',
      `Halo ${nama},\n\nPengajuan peminjaman arsip Anda telah tercatat:\n` +
      `Arsip: ${kodeArsip} - ${judulArsip}\n` +
      `Batas pengembalian: ${formatDateId(batasKembali)}\n\nTerima kasih.\n`
    );
  } finally {
    lock.releaseLock();
  }
}

function tandaiDikembalikan() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    'Tandai Dikembalikan',
    'Masukkan kode arsip yang dikembalikan (contoh: ARS-2024-001):',
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() !== ui.Button.OK) return;

  const kode = response.getResponseText().trim().toUpperCase();
  if (!kode) return;

  const ss = SpreadsheetApp.getActive();
  const arsipSheet = ss.getSheetByName(CONFIG.SHEETS.ARSIP);
  const pinjamSheet = ss.getSheetByName(CONFIG.SHEETS.PINJAM);
  const lastRow = pinjamSheet.getLastRow();

  let targetRow = 0;
  if (lastRow >= 2) {
    const records = pinjamSheet.getRange(2, 1, lastRow - 1, 10).getValues();
    for (let i = records.length - 1; i >= 0; i--) {
      const rowKode = String(records[i][CONFIG.COL_PINJAM.KODE]).toUpperCase();
      const rowStatus = records[i][CONFIG.COL_PINJAM.STATUS];

      if (rowKode === kode && rowStatus === CONFIG.STATUS.DIPINJAM) {
        targetRow = i + 2;
        break;
      }
    }
  }

  if (targetRow === 0) {
    ui.alert(`Tidak ditemukan transaksi peminjaman aktif untuk kode ${kode}.`);
    return;
  }

  pinjamSheet.getRange(targetRow, CONFIG.COL_PINJAM.KEMBALI + 1).setValue(new Date());
  pinjamSheet.getRange(targetRow, CONFIG.COL_PINJAM.STATUS + 1).setValue(CONFIG.STATUS.KEMBALI);

  const arsipRow = findArsipRow(arsipSheet, kode);
  if (arsipRow > 0) {
    arsipSheet.getRange(arsipRow, CONFIG.COL_ARSIP.STATUS + 1).setValue(CONFIG.STATUS.TERSEDIA);
  }

  updateFormChoices();
  ss.toast(`Arsip ${kode} berhasil ditandai dikembalikan.`, 'Status Diperbarui', 5);
}

function sendOverdueReminders() {
  const pinjamSheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEETS.PINJAM);
  const lastRow = pinjamSheet.getLastRow();
  if (lastRow < 2) return;

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  const records = pinjamSheet.getRange(2, 1, lastRow - 1, 10).getValues();
  const overdueList = [];

  records.forEach((row) => {
    const status = row[CONFIG.COL_PINJAM.STATUS];
    const dueDate = row[CONFIG.COL_PINJAM.BATAS];

    if (status === CONFIG.STATUS.DIPINJAM && dueDate instanceof Date && dueDate < today) {
      overdueList.push(row);

      const kode = row[CONFIG.COL_PINJAM.KODE];
      const judul = row[CONFIG.COL_PINJAM.JUDUL];
      const nama = row[CONFIG.COL_PINJAM.NAMA];
      const email = String(row[CONFIG.COL_PINJAM.EMAIL]);

      sendNotificationEmail(
        email,
        'Pengingat: Batas pengembalian arsip terlewat',
        `Halo ${nama},\n\nArsip ${kode} - ${judul} telah melewati batas pengembalian (${formatDateId(dueDate)}).\n` +
        `Mohon segera melakukan pengembalian. Terima kasih.\n`
      );
    }
  });

  if (overdueList.length > 0) {
    const adminEmail = Session.getEffectiveUser().getEmail();
    const summary = overdueList
      .map((r) => `- ${r[CONFIG.COL_PINJAM.KODE]} (${r[CONFIG.COL_PINJAM.NAMA]}, batas ${formatDateId(r[CONFIG.COL_PINJAM.BATAS])})`)
      .join('\n');

    sendNotificationEmail(
      adminEmail,
      `Ringkasan arsip terlambat (${overdueList.length})`,
      summary
    );
  }
}

function buatRekap() {
  const ss = SpreadsheetApp.getActive();
  const pinjamSheet = ss.getSheetByName(CONFIG.SHEETS.PINJAM);
  const rekapSheet = ss.getSheetByName(CONFIG.SHEETS.REKAP) || ss.insertSheet(CONFIG.SHEETS.REKAP);

  rekapSheet.clear();
  rekapSheet.getRange('A1').setValue('REKAP PEMINJAMAN ARSIP').setFontWeight('bold').setFontSize(14);

  rekapSheet.getRange('A3:B3').setValues([['Status Arsip', 'Jumlah']]);
  rekapSheet.getRange('A4').setValue(CONFIG.STATUS.TERSEDIA);
  rekapSheet.getRange('B4').setFormula(`=COUNTIF('${CONFIG.SHEETS.ARSIP}'!F:F, A4)`);
  rekapSheet.getRange('A5').setValue(CONFIG.STATUS.DIPINJAM);
  rekapSheet.getRange('B5').setFormula(`=COUNTIF('${CONFIG.SHEETS.ARSIP}'!F:F, A5)`);

  rekapSheet.getRange('D3:E3').setValues([['Unit', 'Jumlah Peminjaman']]);

  const lastRow = pinjamSheet.getLastRow();
  if (lastRow >= 2) {
    const records = pinjamSheet.getRange(2, 1, lastRow - 1, 10).getValues();
    const uniqueUnits = [...new Set(
      records
        .map((r) => String(r[CONFIG.COL_PINJAM.UNIT]).trim())
        .filter(Boolean)
    )];

    uniqueUnits.forEach((unit, idx) => {
      const rowNum = 4 + idx;
      rekapSheet.getRange(rowNum, 4).setValue(unit);
      rekapSheet.getRange(rowNum, 5).setFormula(`=COUNTIF('${CONFIG.SHEETS.PINJAM}'!F:F, D${rowNum})`);
    });
  }

  rekapSheet.getRange('A3:B3').setFontWeight('bold').setBackground('#ddebf7');
  rekapSheet.getRange('D3:E3').setFontWeight('bold').setBackground('#ddebf7');
  rekapSheet.autoResizeColumns(1, 5);
  ss.setActiveSheet(rekapSheet);
}

function findArsipRow(sheet, kode) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;

  const kodeValues = sheet.getRange(2, CONFIG.COL_ARSIP.KODE + 1, lastRow - 1, 1).getValues();
  const index = kodeValues.findIndex((row) => String(row[0]).trim().toUpperCase() === kode);
  return index !== -1 ? index + 2 : 0;
}

function parseIsoDate(dateStr) {
  const parts = dateStr.split('-');
  if (parts.length !== 3) return '';
  return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
}

function formatDateId(dateObj) {
  if (!(dateObj instanceof Date)) return '-';
  return Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'dd/MM/yyyy');
}

function sendNotificationEmail(recipient, subject, body) {
  if (!recipient || !recipient.includes('@')) return;
  try {
    MailApp.sendEmail(recipient, subject, body);
  } catch (err) {
    console.error(`Gagal mengirim email ke ${recipient}:`, err);
  }
}
