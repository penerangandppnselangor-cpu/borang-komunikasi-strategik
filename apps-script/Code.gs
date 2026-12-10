/**
 * Penerima data Borang Laporan Kawasan – Sektor Komunikasi Strategik
 * Dipasang pada Google Sheet "Laporan Kawasan – Sektor Komunikasi Strategik"
 * (Extensions > Apps Script, projek "Penerima Borang Laporan Kawasan").
 * Deploy sebagai Web app: Execute as Me, Who has access: Anyone.
 */
const NAMA_TAB = 'Laporan';
const LAJUR = ['_cap_masa','kawasan','nama_pelapor','jawatan','bil_petugas','bil_murabitun','nama_murabitun','petugas_menonjol','status_war_room',
'tarikh_mula','influencer','podcast','kekerapan_podcast','fb_bil','fb_nama','tiktok_bil','tiktok_nama','threads_bil','threads_nama','youtube_bil',
'youtube_nama','instagram_bil','instagram_nama','x_bil','x_nama','peruntukan','butiran_peruntukan','ai','kegunaan_ai','catatan'];
const NOMBOR = ['bil_petugas','bil_murabitun','fb_bil','tiktok_bil','threads_bil','youtube_bil','instagram_bil','x_bil'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const p = (e && e.parameter) || {};
    if (p.laman_web) return balas_({ ok: true });
    if (!p.kawasan || !p.nama_pelapor) return balas_({ ok: false, error: 'Maklumat wajib tidak lengkap' });
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NAMA_TAB);
    const baris = LAJUR.map(k => {
      if (k === '_cap_masa') return new Date();
      let v = p[k] == null ? '' : String(p[k]).slice(0, 5000).trim();
      if (NOMBOR.includes(k) && v !== '' && !isNaN(v)) return Number(v);
      if (k === 'tarikh_mula' && /^\d{4}-\d{2}-\d{2}$/.test(v)) return Utilities.parseDate(v, 'Asia/Kuala_Lumpur', 'yyyy-MM-dd');
      if (/^[=+\-@]/.test(v)) v = "'" + v;
      return v;
    });
    sh.appendRow(baris);
    return balas_({ ok: true });
  } catch (err) {
    return balas_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return balas_({ ok: true, info: 'Borang Laporan Kawasan aktif' });
}

function balas_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
