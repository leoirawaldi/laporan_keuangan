//id spreadsheet anda
const SPREADSHEET_ID = '';

function getTargetSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
}

const BULAN_ID = [
  'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
  'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
];

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Input Laporan Keuangan Bulanan')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function parseTanggal(tanggalInput) {
  if (tanggalInput instanceof Date && !isNaN(tanggalInput.getTime())) {
    return new Date(tanggalInput.getFullYear(), tanggalInput.getMonth(), tanggalInput.getDate());
  }
  if (typeof tanggalInput === 'string') {
    const trimmed = tanggalInput.trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) {
      const [y, m, d] = trimmed.split('-').map(Number);
      return new Date(y, m - 1, d);
    }
    if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(trimmed)) {
      const [d, m, y] = trimmed.split('/').map(Number);
      return new Date(y, m - 1, d);
    }
  }
  const now = new Date();
  return new Date(now.getFullYear(), now.getMonth(), now.getDate());
}

function getNamaSheetDariTanggal(tanggalInput) {
  const d = parseTanggal(tanggalInput);
  return `${BULAN_ID[d.getMonth()]} ${d.getFullYear()}`;
}

function getNamaSheetBulanSebelumnya(tanggalInput) {
  const d = parseTanggal(tanggalInput);
  const prev = new Date(d.getFullYear(), d.getMonth() - 1, 1);
  return `${BULAN_ID[prev.getMonth()]} ${prev.getFullYear()}`;
}

function cariBarisTotal(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const colA = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = colA.length - 1; i >= 0; i--) {
    if (String(colA[i][0]).trim().toLowerCase() === 'total') {
      return i + 2;
    }
  }
  return -1;
}

function ambilSaldoAkhirSheet(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const totalRow = cariBarisTotal(sheet);
  const targetRow = totalRow > 2 ? totalRow - 1 : sheet.getLastRow();
  const val = sheet.getRange(targetRow, 8).getValue();
  return Number(val) || 0;
}

function perbaruiBarisTotalDanSaldo(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  let totalRow = cariBarisTotal(sheet);
  const dataEndRow = totalRow > 0 ? totalRow - 1 : lastRow;

  // BARU: kalau semua data sudah dihapus, buang juga baris Total
  if (dataEndRow < 2) {
    if (totalRow > 0) sheet.deleteRow(totalRow);
    return;
  }

  // Hitung ulang nomor urut & saldo berjalan untuk baris data (bukan Saldo Awal)
  let nomor = 0;
  for (let r = 2; r <= dataEndRow; r++) {
    const labelA = String(sheet.getRange(r, 1).getValue()).trim();
    const ketD = String(sheet.getRange(r, 4).getValue()).trim();
    const isSaldoAwal = labelA === '-' && ketD.toLowerCase() === 'saldo awal';

    if (!isSaldoAwal) {
      nomor += 1;
      sheet.getRange(r, 1).setValue(nomor);
    }

    if (r === 2) {
      sheet.getRange(r, 8).setFormula('=E2-F2');
    } else {
      sheet.getRange(r, 8).setFormula(`=H${r - 1}+E${r}-F${r}`);
    }
  }

  if (totalRow === -1) {
    totalRow = dataEndRow + 1;
  }

  sheet.getRange(totalRow, 1).setValue('Total');
  sheet.getRange(totalRow, 2, 1, 3).clearContent();
  sheet.getRange(totalRow, 5).setFormula(`=SUM(E2:E${dataEndRow})`);
  sheet.getRange(totalRow, 6).setFormula(`=SUM(F2:F${dataEndRow})`);
  sheet.getRange(totalRow, 7).clearContent();
  sheet.getRange(totalRow, 8).setFormula(`=H${dataEndRow}`);

  sheet.getRange(totalRow, 1, 1, 8)
    .setFontWeight('bold')
    .setBackground('#e9ecef');
  sheet.getRange(2, 5, totalRow - 1, 2).setNumberFormat('#,##0');
  sheet.getRange(2, 8, totalRow - 1, 1).setNumberFormat('#,##0');
}

function getAtauBuatSheetBulanan(ss, tanggalInput, buatJikaBelumAda = true) {
  const namaSheet = getNamaSheetDariTanggal(tanggalInput);
  let sheet = ss.getSheetByName(namaSheet);
  if (!sheet && buatJikaBelumAda) {
    sheet = ss.insertSheet(namaSheet);
    sheet.appendRow(['NO', 'TANGGAL', 'JENIS USAHA', 'KETERANGAN', 'PEMASUKAN', 'PENGELUARAN', 'METODE', 'SALDO']);
    sheet.getRange('A1:H1').setFontWeight('bold').setBackground('#f3f4f6');

    const prevName = getNamaSheetBulanSebelumnya(tanggalInput);
    const prevSheet = ss.getSheetByName(prevName);
    const saldoAwal = prevSheet ? ambilSaldoAkhirSheet(prevSheet) : 0;

    if (saldoAwal !== 0) {
      const tglAwal = Utilities.formatDate(
        new Date(parseTanggal(tanggalInput).getFullYear(), parseTanggal(tanggalInput).getMonth(), 1),
        Session.getScriptTimeZone(),
        'dd/MM/yyyy'
      );
      sheet.appendRow(['-', tglAwal, 'Saldo Bulan Lalu', 'Saldo Awal', saldoAwal > 0 ? saldoAwal : 0, saldoAwal < 0 ? Math.abs(saldoAwal) : 0, '-', saldoAwal]);
      sheet.getRange(2, 1, 1, 8).setBackground('#fff8e1').setFontStyle('italic');
    }

    perbaruiBarisTotalDanSaldo(sheet);
  }
  return sheet;
}

function tambahTransaksi(data) {
  const ss = getTargetSpreadsheet_();
  const d = parseTanggal(data.tanggal);
  const tglFormatted = Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  const sheet = getAtauBuatSheetBulanan(ss, d, true);

  const pemasukan = Number(data.pemasukan) || 0;
  const pengeluaran = Number(data.pengeluaran) || 0;

  let totalRow = cariBarisTotal(sheet);
  const barisInsert = totalRow > 0 ? totalRow : sheet.getLastRow() + 1;

  if (totalRow > 0) {
    sheet.insertRowBefore(totalRow);
  }

  sheet.getRange(barisInsert, 1, 1, 8).setValues([[
    '',
    tglFormatted,
    data.jenisUsaha,
    data.keterangan,
    pemasukan,
    pengeluaran,
    data.metode,
    0
  ]]);
  sheet.getRange(barisInsert, 1, 1, 8).setBackground(null).setFontStyle('normal').setFontWeight('normal');

  perbaruiBarisTotalDanSaldo(sheet);

  const nomorBaru = cariBarisTotal(sheet) > 2 ? sheet.getRange(cariBarisTotal(sheet) - 1, 1).getValue() : '-';
  return {
    status: 'sukses',
    sheet: sheet.getName(),
    pesan: `Transaksi #${nomorBaru} (${data.keterangan}) tersimpan di sheet "${sheet.getName()}"!`
  };
}

/**
 * BARU: Hapus satu transaksi.
 * payload = { namaSheet, row, ket }
 * "ket" dipakai untuk memastikan baris yang dihapus memang yang dimaksud
 * (jaga-jaga kalau data berubah dari perangkat lain).
 */
function hapusTransaksi(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = getTargetSpreadsheet_();
    const sheet = ss.getSheetByName(payload.namaSheet);
    if (!sheet) throw new Error('Sheet "' + payload.namaSheet + '" tidak ditemukan.');

    const row = Number(payload.row);
    const totalRow = cariBarisTotal(sheet);
    const dataEndRow = totalRow > 0 ? totalRow - 1 : sheet.getLastRow();

    if (!row || row < 2 || row > dataEndRow) {
      throw new Error('Baris tidak valid. Muat ulang data lalu coba lagi.');
    }

    const ketSheet = String(sheet.getRange(row, 4).getValue()).trim();
    if (ketSheet !== String(payload.ket || '').trim()) {
      throw new Error('Data sudah berubah. Muat ulang data lalu coba lagi.');
    }

    sheet.deleteRow(row);
    perbaruiBarisTotalDanSaldo(sheet);
    SpreadsheetApp.flush();

    return { status: 'sukses', pesan: 'Transaksi "' + ketSheet + '" berhasil dihapus.' };
  } finally {
    lock.releaseLock();
  }
}

/**
 * BARU: Ekspor ke Excel (.xlsx).
 * semua = false -> hanya sheet bulan dari tanggalRef
 * semua = true  -> seluruh sheet (semua bulan)
 * Mengembalikan { filename, base64 } untuk diunduh di browser.
 */
function eksporExcel(tanggalRef, semua) {
  const ss = getTargetSpreadsheet_();
  const baseUrl = 'https://docs.google.com/spreadsheets/d/';
  let fileId = ss.getId();
  let tmpId = null;
  let namaFile;

  if (semua) {
    namaFile = 'Laporan Keuangan - Semua Bulan.xlsx';
  } else {
    const namaSheet = getNamaSheetDariTanggal(tanggalRef || new Date());
    const sheet = ss.getSheetByName(namaSheet);
    if (!sheet) throw new Error('Sheet "' + namaSheet + '" belum ada, belum ada data untuk diekspor.');

    // Salin sheet bulan itu ke spreadsheet sementara agar hasil xlsx hanya berisi 1 sheet
    const tmp = SpreadsheetApp.create('tmp-export-' + Date.now());
    tmpId = tmp.getId();
    const salinan = sheet.copyTo(tmp);
    salinan.setName(namaSheet);
    tmp.deleteSheet(tmp.getSheets()[0]); // hapus "Sheet1" bawaan
    SpreadsheetApp.flush();

    fileId = tmpId;
    namaFile = 'Laporan Keuangan - ' + namaSheet + '.xlsx';
  }

  try {
    const resp = UrlFetchApp.fetch(baseUrl + fileId + '/export?format=xlsx', {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) {
      throw new Error('Gagal membuat file Excel (kode ' + resp.getResponseCode() + ').');
    }
    return {
      filename: namaFile,
      base64: Utilities.base64Encode(resp.getContent())
    };
  } finally {
    if (tmpId) {
        try {
          DriveApp.getFileById(tmpId).setTrashed(true);
        } catch (e) {
          console.error('Gagal hapus file sementara: ' + e);
        }
      }
  }
}

function tesEkspor() {
  const hasil = eksporExcel('2026-12-12', false);
  console.log('Berhasil: ' + hasil.filename);
}

function tesIzin() {
  DriveApp.getRootFolder();
}

function imporDataAwalDariFoto() {
  const dataFoto = [
    ['01/12/2026', 'Rukaji Teknologi', 'LCD Mr. Putri (Advan)', 1400000, 0, 'TF'],
    ['01/12/2026', 'Rukaji Teknologi', 'Instal ulang & servis PC (2)', 400000, 0, 'TF'],
    ['01/12/2026', 'Rukaji Teknologi', 'Service Laptop Buk Tika', 550000, 0, 'TF'],
    ['03/12/2026', 'Rukaji Akademi', 'Pelunasan Kursus Tika', 300000, 0, 'Cash'],
    ['05/12/2026', 'Rukaji Akademi', 'Pelunasan les Rayya', 100000, 0, 'Cash'],
    ['05/12/2026', 'Rukaji Teknologi', 'Instal ulang 2 laptop cendrawasih', 140000, 0, 'TF'],
    ['05/12/2026', 'Rukaji Teknologi', 'Ganti batre laptop', 450000, 0, 'TF'],
    ['05/12/2026', 'Lainnya', 'Ojek Aek Loba', 0, 35000, 'Cash'],
    ['07/12/2026', 'Rukaji Akademi', 'Pembayaran Kursus Sidham', 200000, 0, 'Cash'],
    ['07/12/2026', 'Rukaji Teknologi', 'Perbaikan Laptop Sakti', 70000, 0, 'Cash'],
    ['08/12/2026', 'Rukaji Teknologi', 'DP Perbaikan Laptop Putri', 350000, 0, 'TF'],
    ['08/12/2026', 'Rukaji Teknologi', '3 unit Printer ke SMP Muh 24', 7200000, 0, 'TF'],
    ['08/12/2026', 'Rukaji Teknologi', 'Ongkir Printer', 0, 75000, 'TF'],
    ['08/12/2026', 'Rukaji Teknologi', 'Ojek Aek Loba', 0, 25000, 'TF'],
    ['09/12/2026', 'Rukaji Teknologi', 'Penjualan Laptop Acer Aspire', 2500000, 0, 'Cash'],
    ['09/12/2026', 'Rukaji Teknologi', 'Paket', 0, 25000, 'TF'],
    ['10/12/2026', 'Rukaji Teknologi', 'Pelunasan Perb. Laptop Putri', 570000, 0, 'TF'],
    ['10/12/2026', 'Rukaji Teknologi', 'Perbaikan Laptop Kak Hils', 400000, 0, 'Cash']
  ];

  dataFoto.forEach(item => {
    tambahTransaksi({
      tanggal: item[0],
      jenisUsaha: item[1],
      keterangan: item[2],
      pemasukan: item[3],
      pengeluaran: item[4],
      metode: item[5]
    });
  });

  return `Berhasil mengimpor ${dataFoto.length} transaksi ke sheet sesuai bulannya!`;
}

function getRingkasan(tanggalRef) {
  const ss = getTargetSpreadsheet_();
  const namaSheet = getNamaSheetDariTanggal(tanggalRef || new Date());
  const sheet = ss.getSheetByName(namaSheet);

  if (!sheet || sheet.getLastRow() <= 1) {
    return {
      namaSheet: namaSheet,
      totalMasuk: 0,
      totalKeluar: 0,
      saldoAkhir: 0,
      riwayat: []
    };
  }

  const totalRow = cariBarisTotal(sheet);
  const dataEndRow = totalRow > 1 ? totalRow - 1 : sheet.getLastRow();
  if (dataEndRow < 2) {
    return { namaSheet, totalMasuk: 0, totalKeluar: 0, saldoAkhir: 0, riwayat: [] };
  }

  const rows = sheet.getRange(2, 1, dataEndRow - 1, 8).getValues();
  let totalMasuk = 0;
  let totalKeluar = 0;

  rows.forEach(r => {
    totalMasuk += Number(r[4]) || 0;
    totalKeluar += Number(r[5]) || 0;
  });

  const saldoAkhir = ambilSaldoAkhirSheet(sheet);

  // Sekarang mengirim SEMUA transaksi (terbaru di atas) + nomor baris sheet,
  // supaya bisa dihapus. Pembatasan "5 terakhir" dilakukan di sisi tampilan.
  const riwayat = rows.map((r, i) => ({
    row: i + 2,
    no: r[0],
    tanggal: r[1] instanceof Date ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'dd/MM/yyyy') : r[1],
    usaha: r[2],
    ket: r[3],
    masuk: Number(r[4]) || 0,
    keluar: Number(r[5]) || 0,
    metode: r[6]
  })).reverse();

  return { namaSheet, totalMasuk, totalKeluar, saldoAkhir, riwayat };
}

function eksporPdfHarian(tanggalRef) {
  const ss = getTargetSpreadsheet_();
  const tz = Session.getScriptTimeZone();
  const tgl = parseTanggal(tanggalRef || new Date());
  const tglStr = Utilities.formatDate(tgl, tz, 'dd/MM/yyyy');
  const namaSheet = getNamaSheetDariTanggal(tgl);
  const sheet = ss.getSheetByName(namaSheet);
  if (!sheet) return { kosong: true };

  const totalRow = cariBarisTotal(sheet);
  const dataEndRow = totalRow > 0 ? totalRow - 1 : sheet.getLastRow();
  if (dataEndRow < 2) return { kosong: true };

  const rows = sheet.getRange(2, 1, dataEndRow - 1, 8).getValues();
  const harian = rows.filter(r => {
    if (String(r[3]).trim().toLowerCase() === 'saldo awal') return false;
    const t = r[1] instanceof Date
      ? Utilities.formatDate(r[1], tz, 'dd/MM/yyyy')
      : String(r[1]).trim();
    return t === tglStr;
  });
  if (harian.length === 0) return { kosong: true };

  const rp = n => 'Rp ' + String(Math.round(Number(n) || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  const esc = s => String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

  let totMasuk = 0, totKeluar = 0;
  const baris = harian.map((r, i) => {
    const masuk = Number(r[4]) || 0;
    const keluar = Number(r[5]) || 0;
    totMasuk += masuk;
    totKeluar += keluar;
    return '<tr>' +
      '<td style="text-align:center">' + (i + 1) + '</td>' +
      '<td>' + esc(r[2]) + '</td>' +
      '<td>' + esc(r[3]) + '</td>' +
      '<td style="text-align:right">' + (masuk ? rp(masuk) : '-') + '</td>' +
      '<td style="text-align:right">' + (keluar ? rp(keluar) : '-') + '</td>' +
      '<td style="text-align:center">' + esc(r[6]) + '</td>' +
      '</tr>';
  }).join('');

  const html =
    '<html><head><meta charset="UTF-8"><style>' +
    'body{font-family:Arial,sans-serif;font-size:11px;color:#111}' +
    'h2{margin:0 0 2px}p{margin:0 0 10px;color:#555}' +
    'table{width:100%;border-collapse:collapse}' +
    'th,td{border:1px solid #999;padding:5px 6px}' +
    'th{background:#e9ecef}' +
    'tr.total td{font-weight:bold;background:#f3f4f6}' +
    '</style></head><body>' +
    '<h2>Laporan Keuangan Harian</h2>' +
    '<p>Tanggal: ' + tglStr + '</p>' +
    '<table><tr><th>No</th><th>Jenis Usaha</th><th>Keterangan</th>' +
    '<th>Pemasukan</th><th>Pengeluaran</th><th>Metode</th></tr>' +
    baris +
    '<tr class="total"><td colspan="3" style="text-align:right">Total</td>' +
    '<td style="text-align:right">' + rp(totMasuk) + '</td>' +
    '<td style="text-align:right">' + rp(totKeluar) + '</td><td></td></tr>' +
    '<tr class="total"><td colspan="3" style="text-align:right">Saldo hari ini</td>' +
    '<td colspan="3" style="text-align:right">' + rp(totMasuk - totKeluar) + '</td></tr>' +
    '</table></body></html>';

  const nama = 'Laporan Harian - ' + Utilities.formatDate(tgl, tz, 'dd-MM-yyyy') + '.pdf';
  const pdf = Utilities.newBlob(html, 'text/html', 'laporan.html').getAs('application/pdf');
  return { filename: nama, base64: Utilities.base64Encode(pdf.getBytes()) };
}

function tesPdf() {
  const hasil = eksporPdfHarian('2026-12-10');
  console.log('Berhasil: ' + hasil.filename);
}