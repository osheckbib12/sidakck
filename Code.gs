// SIDAK 2026 - penerima data untuk Google Sheets
// 1) GANTI kode di bawah dengan kode rahasia tim Anda (sama dengan yang diketik di aplikasi)
const TOKEN = "GANTI-DENGAN-KODE-RAHASIA";
const SHEET = "Data";
const ZONA  = "Asia/Jakarta";
const HEAD  = ["id","tanggal","minggu","form","jenis","nama","sn","perusahaan","shift","lokasi","unit","jenis_kerja","kode_spi","catatan","hasil","butir_tidak_patuh","ans","dibuat"];

function sh_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.getRange("A:R").setNumberFormat("@");   // semua kolom teks agar SN/tanggal tidak berubah format
    s.appendRow(HEAD);
    s.setFrozenRows(1);
    s.getRange("A1:R1").setFontWeight("bold").setBackground("#f2b01e");
  }
  return s;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function tgl_(v) {
  return v instanceof Date ? Utilities.formatDate(v, ZONA, "yyyy-MM-dd") : String(v);
}

function doGet(e) {
  if (!e.parameter || e.parameter.token !== TOKEN) return out_({ok:false, error:"kode tim salah"});
  const s = sh_();
  const v = s.getDataRange().getValues();
  v.shift();
  const recs = v.filter(r => r[0] !== "").map(r => ({
    id: Number(r[0]), tgl: tgl_(r[1]), form: String(r[3]), jenis: String(r[4]),
    nama: String(r[5]), sn: String(r[6]), perusahaan: String(r[7]), shift: String(r[8]),
    lokasi: String(r[9]), unit: String(r[10]), jenis_kerja: String(r[11]), kode_spi: String(r[12]),
    cat: String(r[13]), ans: JSON.parse(r[16] || "{}")
  }));
  return out_({ok:true, recs: recs});
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ok:false, error:"data rusak"}); }
  if (b.token !== TOKEN) return out_({ok:false, error:"kode tim salah"});
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sh_();
    const n = s.getLastRow();
    const ids = n > 1 ? s.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0])) : [];
    if (b.action === "add") {
      const r = b.rec;
      if (ids.indexOf(String(r.id)) < 0) {     // cegah data ganda saat kirim ulang
        s.appendRow([r.id, r.tgl, "W-" + r.minggu, r.form, r.jenis || "", r.nama, r.sn, r.perusahaan || "",
          r.shift, r.lokasi || "", r.unit || "", r.jenis_kerja || "", r.kode_spi || "", r.cat || "",
          r.hasil || "", r.butir || "", JSON.stringify(r.ans || {}), Utilities.formatDate(new Date(), ZONA, "yyyy-MM-dd HH:mm:ss")]);
      }
    } else if (b.action === "delete") {
      const i = ids.indexOf(String(b.id));
      if (i >= 0) s.deleteRow(i + 2);
    }
    return out_({ok:true});
  } finally {
    lock.releaseLock();
  }
}
