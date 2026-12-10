/**
 * Penerima data Borang Laporan Kawasan – Sektor Komunikasi Strategik
 *
 * Cara pasang:
 * 1. Buka Google Sheet > Extensions > Apps Script.
 * 2. Padam kod asal, tampal semua kod ini, Save.
 * 3. Jalankan fungsi `setup` sekali (beri kebenaran) untuk cipta tajuk lajur.
 * 4. Deploy > New deployment > Web app
 *      Execute as: Me
 *      Who has access: Anyone
 * 5. Salin URL /exec dan letak dalam config.js (SCRIPT_URL).
 */

const NAMA_TAB = 'Laporan';

// [kunci dari borang, tajuk lajur di Sheet] – susunan = susunan lajur
const LAJUR = [
  ['_cap_masa',        'Cap Masa'],
  ['kawasan',          'Kawasan Parlimen'],
  ['nama_pelapor',     'Nama Pelapor'],
  ['jawatan',          'Jawatan'],
  ['bil_petugas',      'Bil. Petugas'],
  ['bil_murabitun',    'Bil. Murabitun'],
  ['nama_murabitun',   'Nama Murabitun'],
  ['petugas_menonjol', 'Petugas Menonjol & Kepakaran'],
  ['status_war_room',  'Status War Room'],
  ['tarikh_mula',      'Tarikh Mula'],
  ['influencer',       'Influencer'],
  ['podcast',          'Podcast'],
  ['kekerapan_podcast','Kekerapan Podcast'],
  ['fb_bil',           'Facebook (Bil.)'],
  ['fb_nama',          'Facebook (Nama Akaun)'],
  ['tiktok_bil',       'TikTok (Bil.)'],
  ['tiktok_nama',      'TikTok (Nama Akaun)'],
  ['threads_bil',      'Threads (Bil.)'],
  ['threads_nama',     'Threads (Nama Akaun)'],
  ['youtube_bil',      'YouTube (Bil.)'],
  ['youtube_nama',     'YouTube (Nama Akaun)'],
  ['instagram_bil',    'Instagram (Bil.)'],
  ['instagram_nama',   'Instagram (Nama Akaun)'],
  ['x_bil',            'X / Twitter (Bil.)'],
  ['x_nama',           'X / Twitter (Nama Akaun)'],
  ['peruntukan',       'Peruntukan Kewangan'],
  ['butiran_peruntukan','Butiran Peruntukan'],
  ['ai',               'Penggunaan AI'],
  ['kegunaan_ai',      'Kegunaan AI'],
  ['catatan',          'Catatan Tambahan']
];

const NOMBOR = ['bil_petugas','bil_murabitun','fb_bil','tiktok_bil','threads_bil','youtube_bil','instagram_bil','x_bil'];

function setup() {
  const sh = dapatkanTab_();
  sh.getRange(1, 1, 1, LAJUR.length).setValues([LAJUR.map(l => l[1])])
    .setFontWeight('bold').setBackground('#0f6b2f').setFontColor('#ffffff').setWrap(true);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(2);
  sh.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm');
  sh.getRange('J:J').setNumberFormat('dd/MM/yyyy');
}

function dapatkanTab_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(NAMA_TAB) || ss.insertSheet(NAMA_TAB);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const p = (e && e.parameter) || {};

    // Honeypot: bot isi medan tersembunyi -> abaikan senyap
    if (p.laman_web) return balas_({ ok: true });

    if (!p.kawasan || !p.nama_pelapor) {
      return balas_({ ok: false, error: 'Maklumat wajib tidak lengkap' });
    }

    const sh = dapatkanTab_();
    if (sh.getLastRow() === 0) setup();

    const baris = LAJUR.map(([k]) => {
      if (k === '_cap_masa') return new Date();
      let v = p[k] == null ? '' : String(p[k]).slice(0, 5000);
      if (NOMBOR.includes(k) && v !== '' && !isNaN(v)) return Number(v);
      if (k === 'tarikh_mula' && /^\d{4}-\d{2}-\d{2}$/.test(v)) {
        const [y, m, d] = v.split('-').map(Number);
        return new Date(y, m - 1, d);
      }
      // Elak formula injection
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
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
