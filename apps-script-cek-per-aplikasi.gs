/**
 * CEK LOGIN PER APLIKASI (katrol-nilai, olah-nilai-siswa, dan aplikasi berikutnya)
 *
 * Email hanya bisa masuk ke aplikasi yang dia beli, dilihat dari kolom "Produk" di sheet.
 *
 * CARA PASANG:
 * 1. Buka Apps Script yang dipakai katrol-nilai.
 * 2. Cari fungsi yang diawali "function doGet(" lalu hapus fungsi itu sampai kurung kurawal penutupnya.
 *    Fungsi lain (misalnya doPost untuk Lynk) JANGAN dihapus.
 * 3. Tempel seluruh isi file ini di bagian paling bawah, lalu klik Simpan.
 * 4. Klik Terapkan (Deploy) > Kelola penerapan (Manage deployments) > ikon pensil >
 *    Versi: Versi baru (New version) > Terapkan. URL /exec tetap sama.
 */

// Aplikasi lama yang tidak mengirim nama produk (katrol-nilai) dianggap produk ini:
var PRODUK_BAWAAN = 'Aplikasi Katrol Nilai';

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.aksi === 'cek') {
    var produk = String(p.produk || PRODUK_BAWAAN);
    return jsonOut_({ ok: sudahBeli_(p.email, produk) });
  }
  return jsonOut_({ ok: false, error: 'aksi tidak dikenal' });
}

function sudahBeli_(email, produk) {
  email = normal_(email);
  produk = normal_(produk);
  if (!email || !produk) return false;
  var sheets = SpreadsheetApp.getActive().getSheets();
  for (var s = 0; s < sheets.length; s++) {
    var data = sheets[s].getDataRange().getValues();
    if (data.length < 2) continue;
    var head = data[0].map(normal_);
    var iEmail = head.indexOf('email');
    var iProduk = head.indexOf('produk');
    if (iEmail < 0 || iProduk < 0) continue;
    for (var r = 1; r < data.length; r++) {
      if (normal_(data[r][iEmail]) !== email) continue;
      if (normal_(data[r][iProduk]).indexOf(produk) >= 0) return true;
    }
  }
  return false;
}

function normal_(x) {
  return String(x == null ? '' : x).trim().toLowerCase().replace(/\s+/g, ' ');
}

function jsonOut_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
