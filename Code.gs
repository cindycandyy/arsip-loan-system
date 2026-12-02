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
    LABEL: 'Label Box',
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
    .addItem('Buat label box', 'buatLabelBox')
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

  // Toast tidak memblokir eksekusi (alert menunggu klik dan bisa membuat skrip kena batas waktu
  // bila dijalankan dari editor). Link form tercatat di Log eksekusi.
  SpreadsheetApp.getActive().toast(
    'Inisialisasi selesai. Trigger pengingat harian pukul 08.00 aktif. Link form ada di Log eksekusi.',
    'Setup', 10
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
  const arsipSheet = ss.getSheetByName(CONFIG.SHEETS.ARSIP);
  const pinjamSheet = ss.getSheetByName(CONFIG.SHEETS.PINJAM);
  const rekapSheet = ss.getSheetByName(CONFIG.SHEETS.REKAP) || ss.insertSheet(CONFIG.SHEETS.REKAP);

  rekapSheet.clear();
  rekapSheet.getRange('A1').setValue('REKAP PEMINJAMAN ARSIP').setFontWeight('bold').setFontSize(14);

  // Angka dihitung di skrip, bukan lewat rumus: setFormula memakai pemisah koma,
  // sehingga menghasilkan #ERROR! pada spreadsheet berlocale Indonesia (pemisah titik koma).
  const hitung = (sheet, kolom, nilai) => {
    const n = sheet.getLastRow() - 1;
    if (n < 1) return 0;
    return sheet.getRange(2, kolom + 1, n, 1).getValues()
      .filter((r) => String(r[0]).trim() === nilai).length;
  };

  rekapSheet.getRange('A3:B3').setValues([['Status Arsip', 'Jumlah']]);
  rekapSheet.getRange('A4:B5').setValues([
    [CONFIG.STATUS.TERSEDIA, hitung(arsipSheet, CONFIG.COL_ARSIP.STATUS, CONFIG.STATUS.TERSEDIA)],
    [CONFIG.STATUS.DIPINJAM, hitung(arsipSheet, CONFIG.COL_ARSIP.STATUS, CONFIG.STATUS.DIPINJAM)],
  ]);

  rekapSheet.getRange('D3:E3').setValues([['Unit', 'Jumlah Peminjaman']]);

  const lastRow = pinjamSheet.getLastRow();
  if (lastRow >= 2) {
    const units = pinjamSheet.getRange(2, CONFIG.COL_PINJAM.UNIT + 1, lastRow - 1, 1).getValues()
      .map((r) => String(r[0]).trim())
      .filter(Boolean);
    const perUnit = units.reduce((acc, u) => (acc[u] = (acc[u] || 0) + 1, acc), {});
    const baris = Object.keys(perUnit).map((u) => [u, perUnit[u]]);
    if (baris.length > 0) rekapSheet.getRange(4, 4, baris.length, 2).setValues(baris);
  }

  rekapSheet.getRange('A3:B3').setFontWeight('bold').setBackground('#ddebf7');
  rekapSheet.getRange('D3:E3').setFontWeight('bold').setBackground('#ddebf7');
  rekapSheet.autoResizeColumns(1, 5);
  ss.setActiveSheet(rekapSheet);
}

/**
 * Mengelompokkan arsip per box dan menghitung data untuk label.
 * Fungsi murni (tidak menyentuh Sheets) agar mudah diuji.
 * @param {Array<Array>} rows Baris data dari sheet Daftar Arsip (tanpa header).
 * @return {Array<Object>} Satu objek per box, urut berdasarkan nama box.
 */
function kelompokkanPerBox(rows) {
  const C = CONFIG.COL_ARSIP;
  const groups = {};

  rows.forEach((r) => {
    const box = String(r[C.BOX]).trim();
    if (!box) return;
    if (!groups[box]) groups[box] = [];
    groups[box].push(r);
  });

  return Object.keys(groups).sort().map((box) => {
    const items = groups[box];
    const tahun = items.map((r) => Number(r[C.TAHUN])).filter((t) => !isNaN(t));
    // Urutkan menurut nomor urut di belakang kode (ARS-<tahun>-<nomor>)
    const nomorUrut = (k) => Number(String(k).split('-').pop()) || 0;
    const kode = items.map((r) => String(r[C.KODE])).sort((a, b) => nomorUrut(a) - nomorUrut(b));
    const kategori = [...new Set(items.map((r) => String(r[C.KATEGORI]).trim()).filter(Boolean))];

    const minT = Math.min(...tahun);
    const maxT = Math.max(...tahun);

    return {
      box: box,
      kategori: kategori.join(', '),
      rentangTahun: tahun.length === 0 ? '-' : (minT === maxT ? String(minT) : `${minT} - ${maxT}`),
      jumlah: items.length,
      rentangKode: kode.length === 1 ? kode[0] : `${kode[0]} s.d. ${kode[kode.length - 1]}`,
    };
  });
}

/**
 * Membuat sheet "Label Box" berisi label siap cetak (dua kolom per baris)
 * dari data pada sheet Daftar Arsip. Cetak lewat File > Cetak.
 */
function buatLabelBox() {
  const ss = SpreadsheetApp.getActive();
  const arsipSheet = ss.getSheetByName(CONFIG.SHEETS.ARSIP);
  if (!arsipSheet || arsipSheet.getLastRow() < 2) {
    ss.toast('Daftar Arsip masih kosong.', 'Label box', 5);
    return;
  }

  const rows = arsipSheet.getRange(2, 1, arsipSheet.getLastRow() - 1, 6).getValues();
  const labels = kelompokkanPerBox(rows);
  if (labels.length === 0) {
    ss.toast('Belum ada arsip yang memiliki Lokasi Box.', 'Label box', 5);
    return;
  }

  const sheet = ss.getSheetByName(CONFIG.SHEETS.LABEL) || ss.insertSheet(CONFIG.SHEETS.LABEL);
  sheet.clear();
  sheet.clearFormats();

  // Kolom: A-B label kiri, C jarak, D-E label kanan
  sheet.setColumnWidth(1, 130);
  sheet.setColumnWidth(2, 230);
  sheet.setColumnWidth(3, 30);
  sheet.setColumnWidth(4, 130);
  sheet.setColumnWidth(5, 230);

  const BLOCK_ROWS = 5;   // judul + 4 baris isi
  const GAP_ROWS = 1;

  labels.forEach((label, i) => {
    const startRow = 1 + Math.floor(i / 2) * (BLOCK_ROWS + GAP_ROWS);
    const startCol = (i % 2 === 0) ? 1 : 4;

    // Judul label (nomor box)
    sheet.getRange(startRow, startCol, 1, 2).merge()
      .setValue(label.box)
      .setFontSize(18).setFontWeight('bold').setFontColor('#ffffff')
      .setBackground('#1f4e79')
      .setHorizontalAlignment('center').setVerticalAlignment('middle');
    sheet.setRowHeight(startRow, 36);

    // Isi label
    const isi = [
      ['Kategori', label.kategori],
      ['Tahun', label.rentangTahun],
      ['Jumlah arsip', label.jumlah],
      ['Kode arsip', label.rentangKode],
    ];
    const body = sheet.getRange(startRow + 1, startCol, isi.length, 2);
    body.setValues(isi).setVerticalAlignment('middle').setWrap(true);
    sheet.getRange(startRow + 1, startCol, isi.length, 1)
      .setFontWeight('bold').setFontColor('#5f5e5a');
    sheet.getRange(startRow + 1, startCol + 1, isi.length, 1).setHorizontalAlignment('left');

    // Bingkai seluruh label
    sheet.getRange(startRow, startCol, BLOCK_ROWS, 2)
      .setBorder(true, true, true, true, false, false, '#1f4e79', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  });

  ss.setActiveSheet(sheet);
  ss.toast(`${labels.length} label box dibuat. Cetak lewat File > Cetak.`, 'Label box', 8);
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
