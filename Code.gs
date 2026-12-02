// Google Apps Script: penampung hasil ujian + pengirim email nilai
// Dipasang pada Google Sheet milik guru (Extensions > Apps Script)
const ADMIN_KEY = 'GANTI-DENGAN-KUNCI-RAHASIA'; // kunci untuk membuka menu Admin
const KKM = 60;
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
function sheet(name, header) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); if (header) { s.appendRow(header); s.getRange('C:C').setNumberFormat('@'); } }
  return s;
}
function doGet(e) {
  const p = e.parameter;
  if (p.cfg) { // soal dan durasi untuk siswa
    const s = sheet('Config'), n = s.getLastRow();
    const t = n ? s.getRange(1, 1, n, 1).getValues().flat().join('') : '';
    return out({ ok: true, cfg: t ? JSON.parse(t) : null });
  }
  if (p.key !== ADMIN_KEY) return out({ ok: false });
  const v = sheet('Hasil', ['id','nama','nis','rombel','email','ke','waktu','durasi','benar','total','nilai']).getDataRange().getValues();
  const rows = v.slice(1).map(r => ({ id: r[0], nama: r[1], nis: String(r[2]), rombel: r[3], email: r[4], ke: r[5], waktu: String(r[6]), durasi: r[7], benar: r[8], total: r[9], nilai: r[10] }));
  return out({ ok: true, rows });
}
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  if (d.act === 'cfg') { // simpan soal dari menu Kelola Soal
    if (d.key !== ADMIN_KEY) return out({ ok: false });
    const s = sheet('Config'); s.clear();
    const t = JSON.stringify(d.cfg), c = [];
    for (let i = 0; i < t.length; i += 40000) c.push([t.slice(i, i + 40000)]);
    s.getRange(1, 1, c.length, 1).setValues(c);
    return out({ ok: true });
  }
  const r = d.rec;
  if (!/^[^\s@]+@smkwikrama\.sch\.id$/i.test(r.email)) return out({ ok: false });
  sheet('Hasil', ['id','nama','nis','rombel','email','ke','waktu','durasi','benar','total','nilai'])
    .appendRow([r.id, r.nama, r.nis, r.rombel, r.email, r.ke, r.waktu, r.durasi, r.benar, r.total, r.nilai]);
  try {
    const ok = r.nilai >= KKM;
    MailApp.sendEmail({ to: r.email, subject: 'Hasil Ujian Teori - SMK Wikrama Bogor',
      body: 'Yth. ' + r.nama + ' (' + r.rombel + '),\n\nNilai ujian teori Anda: ' + r.nilai + ' (benar ' + r.benar + ' dari ' + r.total + ')\nStatus: ' + (ok ? 'TUNTAS' : 'REMEDIAL') + '\n\n' +
        (ok ? 'Selamat, Anda mencapai KKM ' + KKM + '.' : 'Nilai Anda di bawah KKM ' + KKM + '. Silakan remedial dengan mengerjakan soal yang sama melalui aplikasi ujian.') + '\n\nSMK Wikrama Bogor' });
  } catch (err) {}
  return out({ ok: true });
}
