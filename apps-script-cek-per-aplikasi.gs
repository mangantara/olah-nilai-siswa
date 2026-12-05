/**
 * Cek akses per aplikasi untuk katrol-nilai dan olah-nilai-siswa.
 *
 * Cara pakai:
 * 1. Di sheet pembeli, tambahkan satu kolom berjudul "aplikasi".
 *    Isinya: katrol-nilai  atau  olah-nilai-siswa.
 *    Baris pembeli lama yang kolom aplikasinya kosong dianggap katrol-nilai.
 *    Email yang membeli dua aplikasi ditulis dua baris.
 * 2. Ganti bagian pengecekan email di doGet Anda dengan memanggil cekAkses_(email, app).
 *    Jangan hapus fungsi lain (misalnya doPost untuk Lynk) yang sudah ada.
 * 3. Deploy > Manage deployments > Edit > Version: New version.
 *    Pakai deployment yang sama supaya URL /exec tidak berubah.
 */

var NAMA_SHEET = 'Pembeli';        // ganti dengan nama tab sheet pembeli Anda
var KOLOM_EMAIL = 'email';         // judul kolom email di baris pertama
var KOLOM_APLIKASI = 'aplikasi';   // judul kolom aplikasi di baris pertama
var APLIKASI_BAWAAN = 'katrol-nilai';

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.aksi === 'cek') {
    var app = String(p.app || APLIKASI_BAWAAN).trim().toLowerCase();
    return json_({ ok: cekAkses_(p.email, app) });
  }
  return json_({ ok: false, error: 'aksi tidak dikenal' });
}

function cekAkses_(email, app) {
  email = String(email || '').trim().toLowerCase();
  if (!email) return false;
  var sh = SpreadsheetApp.getActive().getSheetByName(NAMA_SHEET);
  if (!sh) return false;
  var data = sh.getDataRange().getValues();
  if (data.length < 2) return false;
  var head = data[0].map(function (h) { return String(h).trim().toLowerCase(); });
  var iEmail = head.indexOf(KOLOM_EMAIL);
  var iApp = head.indexOf(KOLOM_APLIKASI);
  if (iEmail < 0) return false;
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][iEmail]).trim().toLowerCase() !== email) continue;
    var a = iApp < 0 ? '' : String(data[r][iApp]).trim().toLowerCase();
    if ((a || APLIKASI_BAWAAN) === app) return true;
  }
  return false;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
