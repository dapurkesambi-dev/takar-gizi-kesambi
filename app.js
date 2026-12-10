/* TakarGizi (dulu: Kalkulator Gizi Harian SPPG)
 * Logika hitung mengikuti template Excel "Kalkulator AG Versi AKG only":
 *   I (BDD)          = BDD TKPI / 100 (bahan di luar TKPI dianggap 100%)
 *   H (berat bersih) = tergantung dasar hitung (lihat beratBersih())
 *   J (berat kotor)  = H / I
 *   L (kebutuhan kg) = J × PM / 1000
 *   N (+ buffer kg)  = L × (1 + buffer)
 *   Gizi per porsi   = nilai TKPI per 100 g × H / 100
 */
(function () {
  'use strict';

  const STORE_KEY = 'kalkulator-gizi-sppg-v1';
  const APP_VERSION = '1.0';
  const CREDIT = `TakarGizi v${APP_VERSION} · © 2026 anton_tubagus`;
  const LOGO_BAWAAN = 'logo-bgn.png'; // logo kop bawaan (BGN); pengguna bisa mengganti atau menghapusnya
  const DISCLAIMER = 'TakarGizi adalah alat bantu hitung. Ketepatan data dan keputusan gizi tetap menjadi tanggung jawab ahli gizi penyusun.';
  const ACUAN = 'Juknis Tata Kelola MBG TA 2026 (SK Kepala BGN No. 401.1/2025); Juknis Pembiayaan Bahan Baku (SK Kepala BGN No. 63551 Tahun 2026); TKPI 2020; AKG Permenkes No. 28/2019';
  const NUTR = [
    { key: 'energi', label: 'Energi', unit: 'kkal', dec: 0 },
    { key: 'protein', label: 'Protein', unit: 'g', dec: 1 },
    { key: 'lemak', label: 'Lemak', unit: 'g', dec: 1 },
    { key: 'karbo', label: 'Karbohidrat', unit: 'g', dec: 1 },
    { key: 'serat', label: 'Serat', unit: 'g', dec: 1 },
  ];
  const MODES = [
    { v: 'gram', label: 'Gramasi bersih per porsi', unit: 'g' },
    { v: 'pcs', label: 'Jumlah pcs per porsi', unit: 'pcs', needPcs: true },
    { v: 'kg', label: 'Total kebutuhan berat kotor', unit: 'kg' },
    { v: 'kgbuf', label: 'Total kebutuhan + buffer', unit: 'kg' },
    { v: 'pcstot', label: 'Total kebutuhan (pcs)', unit: 'pcs', needPcs: true },
  ];
  const PORSI = { besar: 'Porsi besar', kecil: 'Porsi kecil' };

  /* ---------- data referensi (Google Sheets, cadangan: data.js) ---------- */
  const CFG = window.GIZI_CONFIG || {};
  const TABS = Object.assign({ tkpi: 'REF_TKPI', akg: 'REF_AKG_SASARAN', std: 'REF_STANDAR_PORSI' }, CFG.tabs || {});
  const RANGES = Object.assign({ tkpi: 'A4:T5000', akg: 'A4:R200', std: 'A4:K200' }, CFG.ranges || {});
  const REF_CACHE = 'kalkulator-gizi-sppg-ref-v2';
  let TKPI = [], TKPI_BY_NAME = new Map(), AKG = [], STD = [];
  let refInfo = { source: 'bawaan', at: null, tkpi: 0, tambahan: 0, akg: 0, error: '' };

  const mkBahan = (r, asal) => {
    const nama = String(r[1] == null ? '' : r[1]).trim();
    return { kode: String(r[0] == null ? '' : r[0]).trim(), nama, bdd: r[2], gizi: [r[3], r[4], r[5], r[6], r[7]], mikro: r.slice(8, 20), key: nama.toUpperCase(), asal };
  };
  function setRef(d, info) {
    const map = new Map();
    d.tkpi.forEach(r => { const b = mkBahan(r, 'TKPI'); if (b.nama) map.set(b.key, b); });
    (d.tambahan || []).forEach(r => { const b = mkBahan(r, 'Tambahan'); if (b.nama) map.set(b.key, b); });
    TKPI = [...map.values()];
    TKPI_BY_NAME = map;
    AKG = d.akg;
    STD = mkStd(d.std && d.std.length ? d.std : (window.STD_PORSI || []));
    refInfo = Object.assign({ tkpi: d.tkpi.length, tambahan: (d.tambahan || []).length, akg: d.akg.length, std: STD.length, error: '' }, info);
  }
  // Standar porsi Juknis (tab REF_STANDAR_PORSI): [kelompok pangan, contoh bahan, kata kunci, 7 kolom gram/SP]
  const KEL_DARI_LABEL = l => {
    const x = String(l || '').toLowerCase();
    return /karbo/.test(x) ? 'karbo' : /hewani/.test(x) ? 'hewani' : /nabati/.test(x) ? 'nabati' : /sayur/.test(x) ? 'sayur'
      : /buah/.test(x) ? 'buah' : /lemak|minyak/.test(x) ? 'lemak' : /susu/.test(x) ? 'susu' : '';
  };
  function mkStd(rows) {
    return rows.map(r => ({
      kel: KEL_DARI_LABEL(r[0]), label: String(r[0] || '').trim(), nama: String(r[1] || '').trim(),
      keys: String(r[2] || '').toUpperCase().split('|').map(k => k.trim()).filter(Boolean),
      g: r.slice(3, 10).map(v => numRef(v) || 0),
      sp1: numRef(r[10]) || 0,
    })).filter(x => x.kel && x.keys.length);
  }
  const findTkpi = nama => TKPI_BY_NAME.get(String(nama || '').trim().toUpperCase()) || null;
  const findAkgRaw = nama => AKG.find(a => a.nama === nama) || null;
  // Acuan "tertimbang PM": rata-rata target tiap kelompok sasaran di porsi itu, dibobot jumlah PM
  const TERTIMBANG = { besar: 'Tertimbang jumlah PM – porsi besar', kecil: 'Tertimbang jumlah PM – porsi kecil' };
  const RATA_LAMA = { besar: 'Rata-rata Porsi Besar', kecil: 'Rata-rata Porsi Kecil' };
  function findAkg(nama) {
    const g = nama === TERTIMBANG.besar ? 'besar' : nama === TERTIMBANG.kecil ? 'kecil' : null;
    if (!g) return findAkgRaw(nama);
    const parts = [];
    (state.sasaran || []).forEach(s => {
      const n = num(s.jumlah); const a = findAkgRaw(sasaranAkg(s));
      if (s.porsi === g && n > 0 && a) parts.push([n, a]);
    });
    const W = parts.reduce((t, [n]) => t + n, 0);
    if (!W) return findAkgRaw(RATA_LAMA[g]);
    const avg = key => [0, 1, 2, 3, 4].map(i => parts.reduce((t, [n, a]) => t + n * (a[key][i] || 0), 0) / W);
    const ref = [0, 1, 2, 3, 4].map(i => parts.reduce((t, [n, a]) => t + n * (refHarian(a)[i] || 0), 0) / W);
    return { nama, min: avg('min'), max: avg('max'), sehari: avg('sehari'), ref, virtual: true };
  }
  // Tebak acuan AKG (Tabel 2 Juknis) dari nama kelompok sasaran
  function guessAkg(nama) {
    const n = String(nama || '').toLowerCase();
    const pick = re => (AKG.find(a => re.test(a.nama.toLowerCase())) || {}).nama || '';
    if (/hamil|bumil/.test(n)) return pick(/hamil/);
    if (/menyusui|busui/.test(n)) return pick(/menyusui/);
    if (/tendik|tenaga kependidikan/.test(n)) return pick(/tenaga kependidikan/);
    if (/guru|pendidik/.test(n)) return pick(/^pendidik/);
    if (/6\s*-\s*11 ?bulan|bayi/.test(n)) return pick(/6-11 bulan/);
    if (/13\s*-\s*59/.test(n)) return pick(/13-59/);
    if (/balita/.test(n)) return pick(/^anak balita$/);
    if (/\b(tk|paud|ra|kb)\b/.test(n)) return pick(/tk\/paud/);
    if (/sd|mi\b/.test(n) && /1\s*-\s*3/.test(n)) return pick(/kelas 1-3/);
    if (/sd|mi\b/.test(n)) return pick(/kelas 4-6/);
    if (/smp|mts/.test(n)) return pick(/smp/);
    if (/sma|smk|\bma\b/.test(n)) return pick(/sma\//);
    return '';
  }
  // AKG acuan Tabel 2: batas bawah target ÷ 20% (makan pagi) atau 30% (makan siang)
  const bandBawah = nama => (/tk\/paud|kelas 1-3|13-59|porsi kecil/i.test(nama || '') ? 0.2 : 0.3);
  function refHarian(a) {
    if (!a) return null;
    if (a.ref) return a.ref;
    const b = bandBawah(a.nama);
    return a.min.map((m, i) => (m ? m / b : (a.sehari && a.sehari[i]) || 0));
  }
  const sasaranAkg = s => (s.akg && findAkgRaw(s.akg) ? s.akg : guessAkg(s.nama));
  // Waktu makan menurut Tabel 2 Juknis: pagi 20–25% AKG, siang 30–35% AKG
  const waktuMakan = akgNama => (/tk\/paud|kelas 1-3|13-59/i.test(akgNama || '') ? 'pagi' : 'siang');

  /* Standar porsi berat bersih Juknis MBG 2026 (Gambar 11–17), dalam satuan penukar (SP) */
  const CONTOH_SP = { karbo: ['beras', 50], hewani: ['ayam', 40], nabati: ['tempe', 50], sayur: ['sayur', 100], buah: ['jeruk', 110], lemak: ['minyak', 5], susu: ['susu', 200] };
  const KEL_PANGAN = [
    ['karbo', 'Sumber karbohidrat'], ['hewani', 'Protein hewani'], ['nabati', 'Protein nabati'],
    ['sayur', 'Sayur'], ['buah', 'Buah'], ['lemak', 'Sumber lemak'], ['susu', 'Susu'],
  ];
  const STD_SP = {
    bumil:  { karbo: 2.5, hewani: 2, nabati: 1, sayur: 1, buah: 1, lemak: 2, susu: 0 },
    balita: { karbo: 1, hewani: 1, nabati: 0.25, sayur: 0.5, buah: 1, lemak: 1, susu: 0.625 },
    tk:     { karbo: 1.25, hewani: 1, nabati: 0.5, sayur: 0.5, buah: 1, lemak: 1, susu: 0 },
    sd13:   { karbo: 1.25, hewani: 1, nabati: 0.5, sayur: 0.5, buah: 1, lemak: 1, susu: 0 },
    sd46:   { karbo: 1.5, hewani: 1, nabati: 0.5, sayur: 0.5, buah: 1, lemak: 1, susu: 0.625 },
    smp:    { karbo: 1.75, hewani: 1, nabati: 0.5, sayur: 0.5, buah: 1, lemak: 1, susu: 1 },
    sma:    { karbo: 2, hewani: 1.5, nabati: 0.5, sayur: 1, buah: 1, lemak: 1, susu: 1 },
  };
  const STD_COL = { bumil: 0, balita: 1, tk: 2, sd13: 3, sd46: 4, smp: 5, sma: 6 };
  const spRow = kel => STD.find(x => x.kel === kel && x.keys.includes('SP'));
  const stdSP = (key, kel) => { const r = spRow(kel); return r ? r.g[STD_COL[key]] : STD_SP[key][kel]; };
  // baris standar untuk satu bahan: cocokkan kata kunci ke nama TKPI (kata utuh), kalau tidak ada pakai SP kelompok pangannya
  function stdRowFor(t, nama) {
    const n = String((t && t.nama) || nama || '').toUpperCase();
    const words = n.split(/[^A-Z0-9]+/).filter(Boolean);
    const hit = STD.find(x => !x.keys.includes('SP') && x.keys.some(k => { const kw = k.split(/\s+/); return kw.every(w => words.includes(w)); }));
    if (hit) return { row: hit, sp: false };
    const kel = kelPangan(t, nama);
    const r = kel && spRow(kel);
    return r ? { row: r, sp: true } : null;
  }
  // r otomatis = standar porsi kecil ÷ standar porsi besar (rata-rata tertimbang PM), per bahan
  function rasioStd(t, nama, kelompok) {
    const m = stdRowFor(t, nama);
    if (!m) return null;
    const avg = g => {
      const ks = kelompok.filter(k => k.porsi === g);
      const W = ks.reduce((a, k) => a + k.pm, 0);
      return W ? ks.reduce((a, k) => a + k.pm * m.row.g[STD_COL[stdKey(k.akg)]], 0) / W : 0;
    };
    const b = avg('besar'), k = avg('kecil');
    if (!b || !k) return null;
    return { r: Math.round(k / b * 100) / 100, b, k, ref: m.row.nama, sp: m.sp, label: m.row.label };
  }
  function stdKey(akgNama) {
    const n = String(akgNama || '').toLowerCase();
    if (/hamil|menyusui/.test(n)) return 'bumil';
    if (/balita/.test(n)) return 'balita';
    if (/tk\/paud/.test(n)) return 'tk';
    if (/kelas 1-3/.test(n)) return 'sd13';
    if (/kelas 4-6/.test(n)) return 'sd46';
    if (/smp/.test(n)) return 'smp';
    return 'sma'; // SMA, pendidik, tenaga kependidikan
  }
  // berat bersih (g) untuk 1 SP, dari contoh bahan di tabel Juknis
  const SP_GRAM = [
    [/^NASI/, 100], [/BERAS|TEPUNG|JAGUNG|MIE|BIHUN|SOHUN|MAKARONI|SPAGETI/, 50], [/KENTANG/, 210], [/ROTI/, 70], [/UBI|SINGKONG|TALAS|KETELA/, 135],
    [/TELUR/, 55], [/SAPI|KAMBING|DAGING/, 35], [/AYAM|BEBEK|IKAN|UDANG|CUMI|LELE|BANDENG|TONGKOL|TUNA/, 40],
    [/TEMPE/, 50], [/TAHU/, 110], [/ONCOM/, 40],
    [/PISANG/, 50], [/SEMANGKA/, 180], [/MELON/, 190], [/JERUK|PEPAYA/, 110],
    [/SANTAN/, 40], [/MINYAK|MENTEGA|MARGARIN/, 5], [/SUSU/, 200],
  ];
  const BUMBU = /BAWANG|CABAI|CABE|JAHE|KUNYIT|LENGKUAS|SERAI|SEREH|SALAM|DAUN JERUK|KEMIRI|MERICA|LADA|KETUMBAR|GULA|GARAM|KECAP|SAUS|TERASI|MICIN|PENYEDAP|ASAM|PALA|KAYU MANIS|CENGKEH|KAPULAGA|PETERSELI|SELEDRI|DAUN BAWANG|KALDU/;
  /* Penambahan stok (buffer) menurut SK Kepala BGN No. 63551 Tahun 2026, Bab III A.5:
     tidak diberlakukan untuk susu & bumbu basah; maks 2,5% untuk karbohidrat (beras & non-beras),
     sayur & buah, ayam/ikan/daging/olahan hewani & nabati, dan telur. Minyak/tepung/BTP dibeli sesuai kebutuhan. */
  function bufferSE(t, nama) {
    const k = kelPangan(t, nama);
    if (!k || k === 'susu' || k === 'lemak') return 0;
    return 2.5;
  }
  const BUF_SE_KET = 'SK Kepala BGN No. 63551/2026';
  function kelPangan(t, nama) {
    const n = String((t && t.nama) || nama || '').toUpperCase();
    if (BUMBU.test(n)) return null;
    if (/MINYAK|MENTEGA|MARGARIN|SANTAN/.test(n)) return 'lemak';
    if (/TAHU|TEMPE|ONCOM/.test(n)) return 'nabati';
    if (/SUSU/.test(n)) return 'susu';
    if (/\b(AYAM|DAGING|SAPI|KAMBING|IKAN|TELUR|TELOR|UDANG|CUMI|KERANG|HATI|BEBEK|ITIK|BANDENG|LELE|TONGKOL|TERI|NILA|PATIN|KEMBUNG|SARDEN|BAKSO|SOSIS|NUGGET)\b/.test(n)) return 'hewani';
    const k = String((t && t.kode) || '').charAt(0);
    return { A: 'karbo', B: 'karbo', C: 'nabati', D: 'sayur', E: 'buah', F: 'hewani', G: 'hewani', H: 'hewani', J: 'susu', K: 'lemak' }[k]
      || (/BERAS|NASI/.test(n) ? 'karbo' : /AYAM|DAGING|IKAN|TELUR/.test(n) ? 'hewani' : null);
  }
  function spGram(kel, t, nama) {
    const m = stdRowFor(t, nama), spr = spRow(kel);
    if (m && !m.sp && m.row.kel === kel && m.row.sp1 > 0) return m.row.sp1;
    if (m && !m.sp && spr && m.row.kel === kel) {
      const i = m.row.g.findIndex((v, j) => v > 0 && spr.g[j] > 0);
      if (i >= 0) return m.row.g[i] / spr.g[i];
    }
    const n = String((t && t.nama) || nama || '').toUpperCase();
    const hit = SP_GRAM.find(([re]) => re.test(n));
    if (hit) return hit[1];
    return { karbo: 50, hewani: 40, nabati: 50, sayur: 100, buah: 100, lemak: 5, susu: 200 }[kel];
  }
  const isMinyakGoreng = t => !!t && /^MINYAK/.test(t.key || '');

  function parseCsv(text) {
    const rows = []; let row = [], f = '', q = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) {
        if (ch === '"') { if (text[i + 1] === '"') { f += '"'; i++; } else q = false; }
        else f += ch;
      } else if (ch === '"') q = true;
      else if (ch === ',') { row.push(f); f = ''; }
      else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && text[i + 1] === '\n') i++;
        row.push(f); rows.push(row); row = []; f = '';
      } else f += ch;
    }
    if (f !== '' || row.length) { row.push(f); rows.push(row); }
    return rows;
  }
  async function fetchTab(tab, range) {
    const url = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(CFG.sheetId)}/gviz/tq?tqx=out:csv&headers=0&sheet=${encodeURIComponent(tab)}&range=${encodeURIComponent(range)}`;
    const res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) throw new Error(`tab ${tab} tidak bisa dibuka (HTTP ${res.status})`);
    const text = await res.text();
    if (/^\s*</.test(text)) throw new Error(`tab ${tab} tidak bisa dibaca. Pastikan spreadsheet dibagikan "Siapa saja yang memiliki link"`);
    return parseCsv(text).filter(r => r.some(c => String(c).trim() !== ''));
  }
  async function fetchTabRaw(tab, range) {
    const url = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(CFG.sheetId)}/gviz/tq?tqx=out:json&headers=0&sheet=${encodeURIComponent(tab)}&range=${encodeURIComponent(range)}`;
    const res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) throw new Error(`tab ${tab} tidak bisa dibuka (HTTP ${res.status})`);
    const text = await res.text();
    const j = JSON.parse(text.slice(text.indexOf('{'), text.lastIndexOf('}') + 1));
    if (j.status === 'error') throw new Error(`tab ${tab} tidak ditemukan`);
    return (j.table.rows || []).map(r => (r.c || []).map(c => (c == null ? '' : c.v == null ? '' : c.v)));
  }
  // angka dari Google Sheets (CSV/JSON gviz memakai titik desimal, tanpa pemisah ribuan)
  const numRef = v => {
    if (typeof v === 'number') return Number.isFinite(v) ? v : NaN;
    const t = String(v == null ? '' : v).trim();
    if (!t) return NaN;
    const n = Number(t.includes(',') && !t.includes('.') ? t.replace(',', '.') : t);
    return Number.isFinite(n) ? n : NaN;
  };
  const n0 = v => { const x = numRef(v); return Number.isNaN(x) ? null : x; };
  const bahanRow = r => [r[0] || '', (r[1] || '').trim(), ...Array.from({ length: 18 }, (_, i) => n0(r[i + 2]))];
  const akgRow = r => {
    const v = r.map(n0);
    return { nama: String(r[0] || '').trim(), min: [v[1], v[3], v[5], v[7], v[9]].map(x => x || 0), max: [v[2], v[4], v[6], v[8], v[10]].map(x => x || 0), sehari: [v[13], v[14], v[15], v[16], v[17]], ok: v[1] != null || v[2] != null };
  };

  async function loadRemote(manual) {
    if (window.GIZI_PREVIEW) { if (manual) toast('Di halaman pratinjau data diambil dari salinan bawaan. Setelah dipasang di Netlify, data dibaca langsung dari Google Sheets.'); return; }
    if (!CFG.sheetId) { if (manual) toast('Belum ada spreadsheet di config.js. Aplikasi memakai data bawaan.'); return; }
    setRefStatus('Memuat data referensi…');
    try {
      const [t, a, sd] = await Promise.all([fetchTab(TABS.tkpi, RANGES.tkpi), fetchTab(TABS.akg, RANGES.akg),
        fetchTabRaw(TABS.std, RANGES.std).catch(() => [])]);
      const tkpi = t.map(bahanRow).filter(r => r[1]);
      const akg = a.map(akgRow).filter(x => x.nama && x.ok);
      const tambahan = [];
      if (tkpi.length < 10) throw new Error(`tab ${TABS.tkpi} hanya berisi ${tkpi.length} bahan. Cek judul kolom di baris pertama`);
      if (!akg.length) throw new Error(`tab ${TABS.akg} kosong`);
      const std = sd.filter(r => r[0] && r[2]);
      const d = { tkpi, akg, tambahan, std };
      const at = new Date().toISOString();
      setRef(d, { source: 'sheets', at });
      try { localStorage.setItem(REF_CACHE, JSON.stringify({ d, at })); } catch (e) { /* abaikan */ }
      refreshAfterRef();
      if (manual) toast('Data referensi diperbarui dari Google Sheets');
    } catch (e) {
      refInfo.error = e.message || String(e);
      setRefStatus();
      if (manual) toast('Gagal memuat Google Sheets: ' + refInfo.error);
    }
  }
  function initRef() {
    try {
      const c = JSON.parse(localStorage.getItem(REF_CACHE) || 'null');
      if (c && c.d && c.d.tkpi && c.d.tkpi.length >= 10) { setRef(c.d, { source: 'cache', at: c.at }); return; }
    } catch (e) { /* abaikan */ }
    setRef({ tkpi: window.TKPI || [], akg: window.AKG_SASARAN || [], tambahan: [] }, { source: 'bawaan', at: null });
  }
  function refreshAfterRef() {
    $('#verifBesar').innerHTML = ''; $('#verifKecil').innerHTML = '';
    update();
    setRefStatus();
  }
  function setRefStatus(loading) {
    const el = $('#refStatus'); if (!el) return;
    const jam = refInfo.at ? new Intl.DateTimeFormat('id-ID', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' }).format(new Date(refInfo.at)) : '';
    const src = { sheets: `Google Sheets, dimuat ${jam}`, cache: `salinan terakhir dari Google Sheets (${jam})`, bawaan: 'data bawaan aplikasi' }[refInfo.source];
    const counts = `${fmt(refInfo.tkpi, 0)} bahan (REF_TKPI), ${fmt(refInfo.akg, 0)} kelompok sasaran (REF_AKG_SASARAN), ${fmt(refInfo.std || 0, 0)} baris standar porsi (REF_STANDAR_PORSI)`;
    el.innerHTML = loading ? esc(loading)
      : `<b>Sumber: ${esc(src)}</b><br>${counts}${refInfo.error ? `<br><span class="warn">Gagal memuat terbaru: ${esc(refInfo.error)}</span>` : ''}`;
    const chip = $('#saveState');
    if (chip && refInfo.error && refInfo.source !== 'sheets') chip.textContent = 'Data referensi: memakai salinan offline';
  }

  /* ---------- state ---------- */
  const uid = () => Math.random().toString(36).slice(2, 9);
  const porsiInput = (mode, nilai, buffer = 2) => ({ mode, nilai: nilai == null ? '' : String(nilai), pcs: '', buffer: String(buffer) });

  const localIso = d => new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
  const todayIso = () => localIso(new Date());
  const SASARAN_BAKU = [
    ['SMA', 'besar'], ['SMP', 'besar'], ['SD KELAS 4-6', 'besar'], ['BUMIL', 'besar'], ['GURU SD & SMA Sederajat', 'besar'], ['BUSUI', 'besar'],
    ['SD KELAS 1-3', 'kecil'], ['TK/PAUD/RA', 'kecil'], ['BALITA', 'kecil'], ['GURU TK Sederajat', 'kecil'],
  ];
  const dokBaku = () => ({
    kop1: 'BADAN GIZI NASIONAL - SATUAN PELAYANAN PEMENUHAN GIZI (SPPG)',
    kop2: '',
    judul: 'PERHITUNGAN BAHAN BAKU DAN NILAI GIZI PER PORSI',
    tempat: '',
    nomor: '',
    logo: LOGO_BAWAAN,
    ttd: [
      { judul: 'Disusun oleh,', jabatan: 'Ahli Gizi', nama: '', str: '' },
      { judul: 'Diajukan oleh,', jabatan: '', nama: '' },
      { judul: 'Mengetahui,', jabatan: 'Kepala SPPG', nama: '' },
    ],
  });
  // lembar baru untuk pembeli: kosong, tanpa data SPPG mana pun
  function contohState() {
    if (window.GIZI_PREVIEW) return demoState();
    return {
      identitas: { tanggal: todayIso(), menu: '', pic: '' },
      sasaran: SASARAN_BAKU.map(([nama, porsi]) => ({ id: uid(), nama, porsi, jumlah: '' })),
      acuan: { besar: 'Tertimbang jumlah PM – porsi besar', kecil: 'Tertimbang jumlah PM – porsi kecil' },
      bahan: [{ id: uid(), nama: '', besar: porsiInput('gram', ''), kecil: porsiInput('gram', '') }],
      catatan: '',
      dok: dokBaku(),
    };
  }
  // data contoh, hanya untuk pratinjau
  function demoState() {
    const jml = [1473, 0, 315, 30, 129, 65, 344, 304, 190, 34];
    return {
      identitas: { tanggal: '2026-07-13', menu: 'NASI PUTIH, CEPLOK BALADO, CAPCAY SAYUR, SUSU, MELON', pic: 'NAMA AHLI GIZI, S.GZ' },
      sasaran: SASARAN_BAKU.map(([nama, porsi], i) => ({ id: uid(), nama, porsi, jumlah: String(jml[i]) })),
      acuan: { besar: 'Tertimbang jumlah PM – porsi besar', kecil: 'Tertimbang jumlah PM – porsi kecil' },
      bahan: [
        ['BERAS', '48,7', '112,4'], ['AYAM, DAGING, SEGAR', '34,5', '32,6'], ['MELON, SEGAR', '63,1', '19,6'],
        ['LABU AIR, SEGAR', '9', '27'], ['TEMPE BONGKREK', '206,1', '1,1'],
      ].map(([nama, b, k]) => ({ id: uid(), nama, besar: porsiInput('gram', b), kecil: porsiInput('gram', k) })),
      catatan: '',
      dok: { ...dokBaku(), kop2: 'SPPG CONTOH WILAYAH - ID SPPG', logo: '' },
    };
  }
  // lengkapi kolom baru pada data lama/cadangan
  function lengkapiState(s) {
    const base = dokBaku();
    s.dok = { ...base, ...(s.dok || {}) };
    if (!Array.isArray(s.dok.ttd)) s.dok.ttd = base.ttd;
    base.ttd.forEach((t, i) => { s.dok.ttd[i] = { ...t, ...(s.dok.ttd[i] || {}) }; });
    s.identitas = { tanggal: '', menu: '', pic: '', ...(s.identitas || {}) };
    return s;
  }

  // perbaiki & lengkapi data tersimpan (versi lama, cadangan, atau data rusak sebagian)
  function migrasi(s) {
    if (!s || typeof s !== 'object' || !Array.isArray(s.bahan) || !Array.isArray(s.sasaran)) return null;
    const t3 = s.dok && s.dok.ttd && s.dok.ttd[2];
    if (t3 && t3.judul === 'Mengetahui / Menyetujui,') t3.judul = 'Mengetahui,';
    if (s.dok && s.dok.tempat === 'Indramayu') s.dok.tempat = ''; // bawaan lama dikosongkan
    if (s.identitas) ['pic', 'menu'].forEach(k => { if (s.identitas[k]) s.identitas[k] = String(s.identitas[k]).toUpperCase(); });
    if (s.dok && ['PERENCANAAN KEBUTUHAN BAHAN BAKU & NILAI GIZI HARIAN', 'PERHITUNGAN KEBUTUHAN BAHAN BAKU & NILAI GIZI HARIAN'].includes(s.dok.judul)) s.dok.judul = 'PERHITUNGAN BAHAN BAKU DAN NILAI GIZI PER PORSI';
    if (s.acuan && s.acuan.besar === 'Rata-rata Porsi Besar') s.acuan.besar = 'Tertimbang jumlah PM – porsi besar';
    if (s.acuan && s.acuan.kecil === 'Rata-rata Porsi Kecil') s.acuan.kecil = 'Tertimbang jumlah PM – porsi kecil';
    const str = v => (v == null ? '' : String(v));
    const porsi = p => ({ ...porsiInput('gram', ''), ...(p && typeof p === 'object' ? p : {}) });
    s.sasaran = s.sasaran.filter(x => x && typeof x === 'object').map(x => ({ ...x, id: str(x.id) || uid(), nama: str(x.nama), porsi: x.porsi === 'kecil' ? 'kecil' : 'besar', jumlah: str(x.jumlah) }));
    s.bahan = s.bahan.filter(x => x && typeof x === 'object').map(x => ({ ...x, id: str(x.id) || uid(), nama: str(x.nama), besar: porsi(x.besar), kecil: porsi(x.kecil), cara: x.cara === 'total' ? 'total' : 'porsi' }));
    if (!s.bahan.length) s.bahan = [{ id: uid(), nama: '', besar: porsiInput('gram', ''), kecil: porsiInput('gram', '') }];
    if (!s.acuan || typeof s.acuan !== 'object') s.acuan = { besar: 'Tertimbang jumlah PM – porsi besar', kecil: 'Tertimbang jumlah PM – porsi kecil' };
    s.catatan = str(s.catatan);
    s = lengkapiState(s);
    s.dok.logo = logoAman(s.dok.logo);
    return s;
  }
  // logo hanya boleh logo bawaan atau gambar data URL (cegah isian berbahaya dari file cadangan)
  function logoAman(v) {
    if (v === LOGO_BAWAAN || v === '') return v;
    return typeof v === 'string' && /^data:image\/(png|jpe?g|webp|gif);base64,[A-Za-z0-9+/=]+$/.test(v) ? v : (v == null ? LOGO_BAWAAN : '');
  }
  function loadState() {
    try {
      const raw = localStorage.getItem(STORE_KEY);
      if (raw) { const s = migrasi(JSON.parse(raw)); if (s) return s; }
    } catch (e) { /* penyimpanan tidak tersedia atau rusak: mulai lembar baru */ }
    return contohState();
  }
  let state = loadState();
  let saveTimer = null, saveWarned = false;
  function saveNow() {
    clearTimeout(saveTimer); saveTimer = null;
    try { localStorage.setItem(STORE_KEY, JSON.stringify(state)); return true; } catch (e) { return false; }
  }
  // simpan segera saat tab ditutup / aplikasi dipindah ke latar (HP), supaya ketikan terakhir tidak hilang
  window.addEventListener('pagehide', () => { if (saveTimer) saveNow(); });
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden' && saveTimer) saveNow(); });
  function save() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => {
      saveTimer = null;
      try {
        localStorage.setItem(STORE_KEY, JSON.stringify(state));
        $('#saveState').textContent = 'Tersimpan di perangkat ini';
      } catch (e) {
        $('#saveState').textContent = 'Tidak bisa menyimpan otomatis di browser ini';
        if (!saveWarned) { saveWarned = true; toast('Browser ini tidak mengizinkan penyimpanan (mungkin mode penyamaran atau memori penuh). Isian akan hilang saat halaman ditutup — unduh cadangan atau buka di browser biasa.'); }
      }
    }, 300);
  }

  /* ---------- util ---------- */
  const $ = s => document.querySelector(s);
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  function num(v) {
    if (v === null || v === undefined) return NaN;
    if (typeof v === 'number') return Number.isFinite(v) && v >= 0 ? v : NaN;
    let s = String(v).trim().replace(/\s/g, '');
    if (!s) return NaN;
    if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.');
    else if (/^[1-9]\d{0,2}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, ''); // "1.000" = seribu (format Indonesia)
    const n = Number(s);
    return Number.isFinite(n) && n >= 0 ? n : NaN; // jumlah, gramasi, buffer tidak pernah negatif
  }
  const fmtCache = {};
  function fmt(n, dec = 2) {
    if (n === null || n === undefined || Number.isNaN(n)) return '';
    const f = fmtCache[dec] || (fmtCache[dec] = new Intl.NumberFormat('id-ID', { minimumFractionDigits: dec, maximumFractionDigits: dec }));
    return f.format(n);
  }
  const fmtDash = (n, dec) => (n === 0 ? '–' : fmt(n, dec));
  // persen tanpa pembulatan paksa: 2 → "2", 2,5 → "2,5", 2,25 → "2,25"
  const pctFmt = new Intl.NumberFormat('id-ID', { minimumFractionDigits: 0, maximumFractionDigits: 2 });
  const fmtPct = frac => (frac == null || Number.isNaN(frac) ? '' : pctFmt.format(Math.round(frac * 10000) / 100));
  const xlPct = frac => (Math.abs(frac * 100 - Math.round(frac * 100)) < 1e-9 ? '0%' : '0.0#%');
  function tanggalPanjang(iso) {
    if (!iso) return '';
    const d = new Date(iso + 'T00:00:00');
    if (Number.isNaN(d.getTime())) return '';
    return new Intl.DateTimeFormat('id-ID', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' }).format(d);
  }
  function tanggalTtd(iso) {
    if (!iso) return '';
    const d = new Date(iso + 'T00:00:00');
    if (Number.isNaN(d.getTime())) return '';
    return new Intl.DateTimeFormat('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }).format(d);
  }
  function toast(msg) {
    const t = $('#toast');
    t.textContent = msg;
    t.classList.add('show');
    clearTimeout(t._h);
    t._h = setTimeout(() => t.classList.remove('show'), 2600);
  }

  /* ---------- perhitungan ---------- */
  function beratBersih(p, K, I) {
    const F = num(p.nilai), G = num(p.pcs), M = (num(p.buffer) || 0) / 100;
    if (Number.isNaN(F)) return null;
    switch (p.mode) {
      case 'pcs': return Number.isNaN(G) ? null : F * G;
      case 'pcstot': return (Number.isNaN(G) || !K) ? null : (F / K) * G;
      case 'kgbuf': return K ? F * 1000 * I / (K * (1 + M)) : null;
      case 'kg': return K ? F * 1000 * I / K : null;
      default: return F;
    }
  }

  // Rasio otomatis gramasi porsi kecil terhadap porsi besar = rasio titik tengah target energi
  // (Tabel 2 Juknis) acuan porsi kecil dibanding acuan porsi besar.
  function rasioAuto() {
    const B = findAkg(state.acuan.besar), Kc = findAkg(state.acuan.kecil);
    const mid = a => (a && a.min && a.max) ? (a.min[0] + a.max[0]) / 2 : 0;
    const r = mid(B) ? mid(Kc) / mid(B) : 0;
    return r > 0 ? Math.round(r * 100) / 100 : 0.5;
  }
  const totalInput = () => ({ nilai: '', satuan: 'kg', buffer: '0', rasio: '', pcs: '', konv: '', kgl: '', label: '' });
  const SATUAN_LABEL = t => t.satuan === 'pcs' ? 'pcs' : t.satuan === 'liter' ? 'liter' : t.satuan === 'lain' ? (t.label || 'satuan') : 'kg';
  // berat 1 liter (kg) bawaan menurut jenis bahan; bisa diubah pengguna
  function kgPerLiter(nama) {
    const n = String(nama || '').toUpperCase();
    if (/MINYAK|MARGARIN|MENTEGA/.test(n)) return 0.9;
    if (/SUSU/.test(n)) return 1.03;
    if (/KECAP|MADU|SIRUP/.test(n)) return 1.25;
    return 1;
  }
  // ruang kanan kolom angka mengikuti panjang satuan supaya angka tidak tertimpa
  const padUnit = (input, label) => { if (input) input.style.paddingRight = `${Math.min(10, 1.6 + String(label || '').length * 0.55)}em`; };
  function minyakNote(c) {
    const xs = c.rows.filter(r => r.nama && (r.besar.serap || r.kecil.serap));
    if (!xs.length) return '';
    return 'Minyak goreng: nilai gizi dihitung dari minyak yang terserap (Juknis: 5 g/porsi), bukan total minyak yang dipakai menggoreng — '
      + xs.map(r => `${r.nama} ${fmt(r.besar.Hg || 0, 1)} g porsi besar, ${fmt(r.kecil.Hg || 0, 1)} g porsi kecil`).join('; ') + '.';
  }
  function basisText(sp) {
    if (sp.basis === 'manual') return 'perbandingan ditetapkan ahli gizi';
    if (sp.basis === 'pcs') return 'dihitung per potong, tiap orang dapat jumlah potong yang sama';
    if (sp.basis === 'standar') return sp.rs.sp
      ? `bahan ini tidak ada di daftar standar porsi, jadi memakai aturan satuan penukar ${sp.rs.label.toLowerCase()} dari Juknis`
      : `mengikuti standar porsi Juknis untuk ${sp.rs.ref.toLowerCase()}: porsi kecil ${fmt(sp.rs.k, 1)} g, porsi besar ${fmt(sp.rs.b, 1)} g`;
    return 'bahan ini tidak punya standar porsi, jadi memakai perbandingan target energi porsi kecil dan porsi besar di Tabel 2';
  }
  // cara pembagian total bahan → porsi besar & kecil (bahasa sederhana untuk auditor)
  function metodeNote() {
    const c = lastCalc || calc();
    if (!c.rows.some(r => r.nama && r.split)) return [];
    return [
      'Cara menghitung bahan bertanda *:',
      '1. Total bahan dikurangi cadangan (buffer), lalu dikurangi bagian yang tidak dimakan seperti kulit atau tulang (persen BDD dari TKPI). Hasilnya berat bersih yang dimasak.',
      `2. Berat bersih dibagi ke semua penerima manfaat (${fmt(c.pm.besar, 0)} porsi besar dan ${fmt(c.pm.kecil, 0)} porsi kecil). Satu porsi kecil mendapat sekian persen dari porsi besar, sesuai persentase di atas. `
        + `Rumusnya: gram porsi besar = berat bersih ÷ (${fmt(c.pm.besar, 0)} + persentase × ${fmt(c.pm.kecil, 0)}); gram porsi kecil = gram porsi besar × persentase.`,
      '3. Persentase diambil dari standar porsi Juknis MBG 2026 (Gambar 11–17), dirata-rata sesuai jumlah penerima manfaat tiap kelompok usia. Ahli gizi boleh menetapkannya sendiri bila perlu.',
      '4. Cek balik: total porsi besar + porsi kecil (ditambah buffer) sama dengan total bahan yang diisi.',
    ];
  }
  const fmtQ = v => fmt(v, Math.abs(v - Math.round(v)) < 0.005 ? 0 : 2);
  // tampilan catatan pembagian di dokumen: paragraf, butir, judul tebal, daftar bernomor
  function splitNoteHtml() {
    const sn = splitNote(), mn = metodeNote();
    if (!sn.length) return '';
    const row = (mk, t) => `<div class="sn-row"><span class="sn-mk">${mk}</span><span class="sn-tx">${esc(t)}</span></div>`;
    return `<div class="doc-split"><p class="sn-p">${esc(sn[0])}</p>`
      + sn.slice(1).map(t => row('•', t.replace(/^•\s*/, ''))).join('')
      + (mn.length ? `<p class="sn-h">${esc(mn[0])}</p>` + mn.slice(1).map(t => { const m = t.match(/^(\d+)\.\s*/); return row(m ? m[1] + '.' : '', m ? t.slice(m[0].length) : t); }).join('') : '')
      + '</div>';
  }
  // catatan dokumen untuk bahan yang diisi dari total bahan
  function splitNote() {
    const xs = (lastCalc || calc()).rows.filter(r => r.nama && r.split && !Number.isNaN(r.split.T));
    if (!xs.length) return [];
    return ['* Bahan bertanda * diisi dari total bahan yang benar-benar dimasak dan disajikan, lalu dibagi ke porsi besar dan porsi kecil:']
      .concat(xs.map(r => {
        const sp = r.split;
        const chef = r.namaChef && r.namaChef.toUpperCase() !== r.nama.toUpperCase() ? ` ("${r.namaChef}")` : '';
        const qty = sp.satuan === 'pcs' ? `${fmt(sp.T, 0)} potong @ ${fmt(sp.pcsW, 1)} g`
          : sp.satuan === 'lain' ? `${fmtQ(sp.T)} ${sp.unit} @ ${fmtQ(sp.konv)} kg` : sp.satuan === 'liter' ? `${fmtQ(sp.T)} liter (≈ ${fmtQ(sp.T * sp.kgl)} kg, 1 liter = ${fmt(sp.kgl, 2)} kg)` : `${fmtQ(sp.T)} kg`;
        const pct = Math.abs(sp.r - 1) < 0.005 ? 'porsi kecil sama dengan porsi besar' : `1 porsi kecil = ${fmt(sp.r * 100, 0)}% porsi besar`;
        return `• ${r.nama}${chef} ${qty}: ${pct} (${basisText(sp)}).`;
      }));
  }

  /* ---------- MENU KHUSUS: B3 & ALERGI (tombol pembeda) ---------- */
  const B3_RE = /balita|bumil|busui|ibu hamil|ibu menyusui/i;
  const MENU_NAMA = { utama: 'Menu utama', b3: 'Menu B3', alergi: 'Menu alergi', kurang: 'Kurangan menu' };
  const KHUSUS = ['b3', 'alergi', 'kurang'];
  const adaKhusus = M => KHUSUS.some(k => M[k] && M[k].on);
  function mk() {
    if (!state.menuKhusus || typeof state.menuKhusus !== 'object') state.menuKhusus = {};
    const M = state.menuKhusus;
    if (!M.aktif) M.aktif = 'utama';
    M.utama = M.utama || { bahan: null };
    M.b3 = M.b3 || { on: false, bahan: null, menu: '' };
    M.alergi = M.alergi || { on: false, bahan: null, menu: '', jenis: '', besar: '', kecil: '' };
    M.kurang = M.kurang || { on: false, bahan: null, menu: '', rinci: [] };
    if (!Array.isArray(M.kurang.rinci)) M.kurang.rinci = [];
    if (M.aktif !== 'utama' && !M[M.aktif].on) M.aktif = 'utama';
    return M;
  }
  const nMK = v => { const x = num(v); return Number.isNaN(x) ? 0 : x; };
  function sasaranMenu(m) {
    const M = mk(), S = state.sasaran || [];
    if (m === 'b3') return S.filter(s => B3_RE.test(s.nama));
    if (m === 'alergi') {
      const ref = g => { const c = S.filter(s => s.porsi === g && nMK(s.jumlah) > 0 && !B3_RE.test(s.nama)).sort((a, b) => nMK(b.jumlah) - nMK(a.jumlah))[0]; return c ? sasaranAkg(c) : undefined; };
      if (Array.isArray(M.alergi.rinci) && M.alergi.rinci.length) {
        const out = [];
        M.alergi.rinci.forEach((a, i) => ['besar', 'kecil'].forEach(g => { if (a[g] > 0) out.push({ id: `al-${i}-${g}`, nama: `${a.sekolah} — alergi ${a.jenis.toLowerCase()}`, porsi: g, jumlah: String(a[g]), akg: ref(g) }); }));
        return out;
      }
      return ['besar', 'kecil'].map(g => ({ id: 'al-' + g, nama: `Alergi ${M.alergi.jenis || ''} (porsi ${g})`.replace(/\s+/g, ' '), porsi: g, jumlah: String(nMK(M.alergi[g])), akg: ref(g) })).filter(x => nMK(x.jumlah) > 0);
    }
    const baris = (state.mpm && state.mpm.baris) || [];
    const labelSek = (sek, g) => { const c = baris.filter(x => x.sekolah === sek && x.porsi === g && !B3_RE.test(x.label)).sort((a, b) => b.jumlah - a.jumlah); return c.map(x => x.label); };
    const refSek = (sek, g) => { const lb = labelSek(sek, g)[0]; if (lb) { const t = S.find(s => s.porsi === g && s.nama.replace(/ \(porsi kecil\)$/, '') === lb); if (t) return sasaranAkg(t); return guessAkg(lb); } const c = S.filter(s => s.porsi === g && nMK(s.jumlah) > 0 && !B3_RE.test(s.nama)).sort((a, b) => nMK(b.jumlah) - nMK(a.jumlah))[0]; return c ? sasaranAkg(c) : undefined; };
    if (m === 'kurang') {
      const out = [];
      M.kurang.rinci.forEach((a, i) => ['besar', 'kecil'].forEach(g => { const n = nMK(a[g]); if (n > 0 && a.sekolah) out.push({ id: `ku-${i}-${g}`, nama: `${a.sekolah}${a.ket ? ' — ' + a.ket.toLowerCase() : ''}`, porsi: g, jumlah: String(n), akg: refSek(a.sekolah, g) }); }));
      return out;
    }
    let L = S.map(s => ({ ...s }));
    if (M.b3.on) L = L.filter(s => !B3_RE.test(s.nama));
    const kurangi = (g, n, sek) => {
      let sisa = n; if (sisa <= 0) return;
      const pref = sek ? labelSek(sek, g) : [];
      const urut = L.filter(s => s.porsi === g).sort((a, b) => { const pa = pref.indexOf(a.nama.replace(/ \(porsi kecil\)$/, '')), pb = pref.indexOf(b.nama.replace(/ \(porsi kecil\)$/, '')); return (pa < 0 ? 99 : pa) - (pb < 0 ? 99 : pb) || nMK(b.jumlah) - nMK(a.jumlah); });
      urut.forEach(s => { if (sisa <= 0) return; const v = nMK(s.jumlah), k = Math.min(v, sisa); s.jumlah = String(v - k); sisa -= k; });
    };
    if (M.alergi.on) {
      if (Array.isArray(M.alergi.rinci) && M.alergi.rinci.length) M.alergi.rinci.forEach(a => ['besar', 'kecil'].forEach(g => kurangi(g, a[g], a.sekolah)));
      else ['besar', 'kecil'].forEach(g => kurangi(g, nMK(M.alergi[g])));
    }
    if (M.kurang.on) M.kurang.rinci.forEach(a => ['besar', 'kecil'].forEach(g => kurangi(g, nMK(a[g]), a.sekolah)));
    return L;
  }
  function calc() {
    const M = mk();
    if (M._kunci || (M.aktif === 'utama' && !adaKhusus(M))) return calcInti();
    const real = state.sasaran; state.sasaran = sasaranMenu(M.aktif);
    try { return calcInti(); } finally { state.sasaran = real; }
  }
  function denganMenu(m, fn) {
    const M = mk(), asal = M.aktif, bahanAsal = state.bahan, menuAsal = state.identitas.menu;
    const bm = m === asal ? state.bahan : (M[m].bahan || []);
    M.aktif = m; state.bahan = bm.length ? bm : [{ id: 'kosong', nama: '', besar: porsiInput('gram', ''), kecil: porsiInput('gram', '') }];
    if (m !== 'utama') state.identitas.menu = M[m].menu || '';
    const sasAsal = state.sasaran, kunciAsal = M._kunci;
    if (!kunciAsal) { state.sasaran = sasaranMenu(m).filter(x => nMK(x.jumlah) > 0); M._kunci = true; }
    try { return fn(); } finally { M.aktif = asal; state.bahan = bahanAsal; state.identitas.menu = menuAsal; state.sasaran = sasAsal; M._kunci = kunciAsal; }
  }
  function gantiMenu(m) {
    const M = mk(); if (M.aktif === m) return;
    M[M.aktif].bahan = state.bahan;
    if (M.aktif !== 'utama') M[M.aktif].menu = M[M.aktif].menu || '';
    M.aktif = m;
    let b = M[m].bahan; if (!b || !b.length) b = [{ id: uid(), nama: '', besar: porsiInput('gram', ''), kecil: porsiInput('gram', '') }];
    state.bahan = b; M[m].bahan = null;
    renderBahan(); renderMenuBar(); update(); save();
  }
  function salinUtama() {
    const M = mk(); if (M.aktif === 'utama') return;
    const src = M.utama.bahan || [];
    state.bahan = JSON.parse(JSON.stringify(src)).map(b => ({ ...b, id: uid(), saranSig: undefined }));
    if (!state.bahan.length) state.bahan = [{ id: uid(), nama: '', besar: porsiInput('gram', ''), kecil: porsiInput('gram', '') }];
    renderBahan(); update(); save(); toast('Bahan menu utama disalin. Ganti bahan yang perlu dibedakan.');
  }
  function renderMenuBar() {
    const box = document.getElementById('menuBar'); if (!box) return;
    const M = mk(), a = M.aktif;
    const pmB3 = (state.sasaran || []).filter(s => B3_RE.test(s.nama)).reduce((t, s) => t + nMK(s.jumlah), 0);
    const pmAl = nMK(M.alergi.besar) + nMK(M.alergi.kecil);
    const tab = (k, lbl) => `<button type="button" class="mb-tab${a === k ? ' on' : ''}" data-mb="${k}">${lbl}</button>`;
    const pmKu = M.kurang.rinci.reduce((t, x) => t + nMK(x.besar) + nMK(x.kecil), 0);
    const daftarSek = state.mpm && state.mpm.rinci && state.mpm.rinci.length ? state.mpm.rinci.map(x => ({ nama: x.nama, besar: +x.besar || 0, kecil: +x.kecil || 0 })) : (state.sasaran || []).filter(x => nMK(x.jumlah) > 0).map(x => ({ nama: x.nama, besar: x.porsi === 'besar' ? nMK(x.jumlah) : 0, kecil: x.porsi === 'kecil' ? nMK(x.jumlah) : 0 }));
    box.innerHTML = `<div class="mb-tog">
        <label><input type="checkbox" data-on="b3"${M.b3.on ? ' checked' : ''}> Bedakan menu B3</label>
        <label><input type="checkbox" data-on="alergi"${M.alergi.on ? ' checked' : ''}> Bedakan menu alergi</label>
        <label><input type="checkbox" data-on="kurang"${M.kurang.on ? ' checked' : ''}> Kurangan menu</label></div>
      ${adaKhusus(M) ? `<div class="mb-tabs">${tab('utama', 'Menu utama')}${M.b3.on ? tab('b3', `B3 · ${fmt(pmB3, 0)} PM`) : ''}${M.alergi.on ? tab('alergi', `Alergi · ${fmt(pmAl, 0)} PM`) : ''}${M.kurang.on ? tab('kurang', `Kurangan · ${fmt(pmKu, 0)} porsi`) : ''}</div>` : ''}
      ${a === 'kurang' ? `<div class="mb-set"><b style="font-size:13px">Sekolah yang dapat menu pengganti</b>
        <table class="mb-al mb-ku"><thead><tr><th>Sekolah / pos</th><th>Keterangan</th><th>Besar</th><th>Kecil</th><th></th></tr></thead><tbody>${M.kurang.rinci.map((x, i) => { const sk = daftarSek.find(d => d.nama === x.sekolah); return `<tr data-i="${i}">
          <td><select data-kf="sekolah"><option value="">— pilih —</option>${daftarSek.map(d => `<option${d.nama === x.sekolah ? ' selected' : ''}>${esc(d.nama)}</option>`).join('')}</select>${sk ? `<small>ada ${fmt(sk.besar, 0)} besar · ${fmt(sk.kecil, 0)} kecil</small>` : ''}</td>
          <td><input type="text" data-kf="ket" value="${esc(x.ket || '')}" placeholder="mis. kurang ayam"></td>
          <td><input type="number" inputmode="numeric" min="0" data-kf="besar" value="${esc(x.besar || '')}"></td>
          <td><input type="number" inputmode="numeric" min="0" data-kf="kecil" value="${esc(x.kecil || '')}"></td>
          <td><button type="button" class="icon-btn" data-kdel aria-label="Hapus baris">${ICON_X}</button></td></tr>`; }).join('')}</tbody></table>
        <button type="button" class="btn ghost" data-kadd>+ Tambah sekolah</button>
        <label>Nama menu pengganti<input type="text" data-mf="menu" value="${esc(M.kurang.menu || '')}" placeholder="Contoh: nasi, telur balado, sayur sop"></label>
        <p class="mb-note">Porsi yang diisi dipindah dari menu utama ke menu pengganti, sesuai sekolah dan porsinya. Bahan menu utama otomatis dihitung ulang.</p>
        <button type="button" class="btn ghost" data-salin>Salin bahan dari menu utama</button></div>` : ''}
      ${a === 'b3' ? `<div class="mb-set"><label>Nama menu B3<input type="text" data-mf="menu" value="${esc(M.b3.menu || '')}" placeholder="Contoh: bubur ayam, sayur bayam"></label>
        <p class="mb-note">PM B3 (balita, ibu hamil, ibu menyusui) diambil otomatis dari kelompok sasaran dan dikeluarkan dari menu utama.</p>
        <button type="button" class="btn ghost" data-salin>Salin bahan dari menu utama</button></div>` : ''}
      ${a === 'alergi' && Array.isArray(M.alergi.rinci) && M.alergi.rinci.length ? `<div class="mb-set"><b style="font-size:13px">Data alergi dari PDF MPM</b>
        <table class="mb-al"><thead><tr><th>Sekolah</th><th>Alergi</th><th>Besar</th><th>Kecil</th></tr></thead><tbody>${M.alergi.rinci.map(x => `<tr><td>${esc(x.sekolah)}</td><td>${esc(x.jenis.toLowerCase())}</td><td>${x.besar || ''}</td><td>${x.kecil || ''}</td></tr>`).join('')}</tbody></table>
        <label>Nama menu alergi<input type="text" data-mf="menu" value="${esc(M.alergi.menu || '')}" placeholder="Contoh: nasi, ayam goreng (tanpa telur)"></label>
        <p class="mb-note">Jumlah PM alergi dikurangi dari menu utama sesuai porsinya.</p>
        <button type="button" class="btn ghost" data-salin>Salin bahan dari menu utama</button></div>` : ''}
      ${a === 'alergi' && !(Array.isArray(M.alergi.rinci) && M.alergi.rinci.length) ? `<div class="mb-set"><label>Jenis alergi<input type="text" data-mf="jenis" value="${esc(M.alergi.jenis || '')}" placeholder="Contoh: telur, udang"></label>
        <div class="mb-2"><label>PM porsi besar<input type="number" inputmode="numeric" min="0" data-mf="besar" value="${esc(M.alergi.besar || '')}"></label>
        <label>PM porsi kecil<input type="number" inputmode="numeric" min="0" data-mf="kecil" value="${esc(M.alergi.kecil || '')}"></label></div>
        <label>Nama menu alergi<input type="text" data-mf="menu" value="${esc(M.alergi.menu || '')}" placeholder="Contoh: nasi, ayam goreng (tanpa telur)"></label>
        <p class="mb-note">Jumlah PM alergi dikurangi dari menu utama sesuai porsinya.</p>
        <button type="button" class="btn ghost" data-salin>Salin bahan dari menu utama</button></div>` : ''}`;
    box.querySelectorAll('[data-on]').forEach(cb => cb.addEventListener('change', () => {
      const k = cb.dataset.on; M[k].on = cb.checked;
      if (!cb.checked && M.aktif === k) gantiMenu('utama');
      renderMenuBar(); update(); save();
      if (k === 'kurang' && cb.checked && !M.kurang.rinci.length) M.kurang.rinci.push({ sekolah: '', ket: '', besar: '', kecil: '' });
      if (cb.checked) toast(k === 'b3' ? 'Menu B3 aktif. Pilih tab B3 untuk mengisi bahannya.' : k === 'kurang' ? 'Kurangan menu aktif. Pilih tab Kurangan, lalu pilih sekolah dan jumlah porsinya.' : 'Menu alergi aktif. Pilih tab Alergi, isi jenis alergi dan jumlah PM-nya.');
      if (cb.checked && k === 'kurang') renderMenuBar();
    }));
    box.querySelectorAll('[data-mb]').forEach(b => b.addEventListener('click', () => gantiMenu(b.dataset.mb)));
    box.querySelectorAll('[data-mf]').forEach(inp => inp.addEventListener('input', () => {
      const f = inp.dataset.mf, t = M[a]; t[f] = f === 'menu' || f === 'jenis' ? inp.value.toUpperCase() : inp.value;
      update(); save();
      const tb = box.querySelector('.mb-tab[data-mb="alergi"]'); if (tb) tb.textContent = `Alergi · ${fmt(nMK(M.alergi.besar) + nMK(M.alergi.kecil), 0)} PM`;
    }));
    const sb = box.querySelector('[data-salin]'); if (sb) sb.addEventListener('click', salinUtama);
    const tabKu = () => { const tb = box.querySelector('.mb-tab[data-mb="kurang"]'); if (tb) tb.textContent = `Kurangan · ${fmt(M.kurang.rinci.reduce((t, x) => t + nMK(x.besar) + nMK(x.kecil), 0), 0)} porsi`; };
    box.querySelectorAll('[data-kf]').forEach(inp => inp.addEventListener(inp.tagName === 'SELECT' ? 'change' : 'input', () => {
      const i = +inp.closest('tr').dataset.i, f = inp.dataset.kf, r = M.kurang.rinci[i]; if (!r) return;
      r[f] = f === 'ket' ? inp.value.toUpperCase() : inp.value;
      if (f === 'besar' || f === 'kecil') { const sk = daftarSek.find(d => d.nama === r.sekolah); if (sk && nMK(r[f]) > sk[f]) toast(`${r.sekolah} hanya punya ${fmt(sk[f], 0)} porsi ${f}.`); }
      update(); save(); tabKu(); if (f === 'sekolah') renderMenuBar();
    }));
    box.querySelectorAll('[data-kdel]').forEach(b => b.addEventListener('click', () => { M.kurang.rinci.splice(+b.closest('tr').dataset.i, 1); renderMenuBar(); update(); save(); }));
    const ka = box.querySelector('[data-kadd]'); if (ka) ka.addEventListener('click', () => { M.kurang.rinci.push({ sekolah: '', ket: '', besar: '', kecil: '' }); renderMenuBar(); });
  }
  window.TG_renderMenuBar = renderMenuBar;

  function calcInti() {
    const pm = { besar: 0, kecil: 0 };
    state.sasaran.forEach(s => { const n = num(s.jumlah); if (!Number.isNaN(n)) pm[s.porsi] += n; });
    const total = pm.besar + pm.kecil;
    const rAuto = rasioAuto();
    const kelBase = state.sasaran.filter(s => num(s.jumlah) > 0).map(s => ({ porsi: s.porsi, pm: num(s.jumlah), akg: sasaranAkg(s) }));

    const rows = state.bahan.map(b => {
      const t = findTkpi(b.nama);
      const I = t && t.bdd ? t.bdd / 100 : 1;
      const out = { id: b.id, nama: (b.nama || '').trim(), namaChef: b.namaChef || '', kode: t ? t.kode : '', tkpi: t, I };
      // Isi total dari chef: total belanja (kg, termasuk buffer) dibagi ke porsi besar & kecil
      let split = null;
      if (b.cara === 'total') {
        const tt = { ...totalInput(), ...(b.total || {}) };
        const T = num(tt.nilai), Mt = (num(tt.buffer) || 0) / 100;
        const rIn = num(tt.rasio);
        const isPcs = tt.satuan === 'pcs';
        // pcs: bawaan 1 pcs per PM di kedua porsi (100%); kg/satuan lain: perbandingan target energi AKG
        const rs = isPcs ? null : rasioStd(t, b.nama, kelBase);
        const r = !Number.isNaN(rIn) && rIn > 0 ? rIn / 100 : (isPcs ? 1 : rs ? rs.r : rAuto);
        const basis = !Number.isNaN(rIn) && rIn > 0 ? 'manual' : isPcs ? 'pcs' : rs ? 'standar' : 'energi';
        const denom = pm.besar + r * pm.kecil;
        let gB = null, pcsB = null;
        const kgl = num(tt.kgl) > 0 ? num(tt.kgl) : kgPerLiter(b.nama);
        if (!Number.isNaN(T) && denom) {
          if (isPcs) {
            pcsB = T / (1 + Mt) / denom;
            const w = num(tt.pcs);
            gB = Number.isNaN(w) ? null : pcsB * w * I; // berat 1 pcs = berat beli (kotor), bagian dimakan = × BDD
          } else {
            const kg = tt.satuan === 'lain' ? T * num(tt.konv) : tt.satuan === 'liter' ? T * kgl : T;
            gB = Number.isNaN(kg) ? null : (kg * 1000 / (1 + Mt)) * I / denom;
          }
        }
        split = {
          T, M: Mt, r, rs, basis, auto: Number.isNaN(rIn) || rIn <= 0, satuan: tt.satuan, unit: SATUAN_LABEL(tt),
          pcsW: num(tt.pcs), konv: num(tt.konv), kgl, pcsPer: pcsB == null ? null : { besar: pcsB, kecil: pcsB * r },
          H: { besar: gB, kecil: gB == null ? null : gB * r },
        };
        out.split = split;
      }
      ['besar', 'kecil'].forEach(g => {
        const p = b[g], K = pm[g], M = split ? split.M : (num(p.buffer) || 0) / 100;
        const H = split ? (K ? split.H[g] : null) : beratBersih(p, K, I);
        const J = H == null ? null : H / I;
        const L = J == null ? null : J * K / 1000;
        const N = L == null ? null : L * (1 + M);
        // minyak goreng: nilai gizi dari minyak yang terserap (Juknis: 5 g/porsi), bukan total belanja
        const serap = isMinyakGoreng(t) && (!b.serap || b.serap.aktif !== false) ? num(((b.serap || {})[g]) ?? '5') : NaN;
        const Hg = H == null ? null : (!Number.isNaN(serap) ? Math.min(serap, H) : H);
        const gizi = t && Hg != null ? t.gizi.map(v => (v || 0) / 100 * Hg) : [0, 0, 0, 0, 0];
        const mikro = t && Hg != null ? Array.from({ length: 12 }, (_, i) => ((t.mikro && t.mikro[i]) || 0) / 100 * Hg) : new Array(12).fill(0);
        out[g] = { H, Hg, serap: Hg != null && Hg !== H, J, K, L, M, N, gizi, mikro, mode: p.mode, nilai: num(p.nilai), pcs: num(p.pcs) };
      });
      return out;
    });

    const verif = {};
    ['besar', 'kecil'].forEach(g => {
      const akg = findAkg(state.acuan[g]);
      const totals = [0, 0, 0, 0, 0];
      rows.forEach(r => { if (r.nama) r[g].gizi.forEach((v, i) => { totals[i] += v; }); });
      verif[g] = NUTR.map((n, i) => {
        const min = akg ? akg.min[i] : null, max = akg ? akg.max[i] : null, sehari = akg ? akg.sehari[i] : null;
        let status = 'NA';
        if (akg && !(min === 0 && max === 0)) status = totals[i] < min ? 'KURANG' : totals[i] > max ? 'LEBIH' : 'SESUAI';
        const ref = akg ? refHarian(akg)[i] : null;
        return { ...n, total: totals[i], min, max, sehari, ref, status };
      });
    });

    // verifikasi per kelompok sasaran (masing-masing dengan acuan Tabel 2-nya sendiri)
    const kelompok = state.sasaran.filter(s => num(s.jumlah) > 0).map(s => {
      const a = findAkgRaw(sasaranAkg(s));
      const tot = verif[s.porsi].map(v => v.total);
      const st = NUTR.map((n, i) => {
        if (!a || (a.min[i] === 0 && a.max[i] === 0)) return 'NA';
        return tot[i] < a.min[i] ? 'KURANG' : tot[i] > a.max[i] ? 'LEBIH' : 'SESUAI';
      });
      const rh = refHarian(a);
      const pct = NUTR.map((n, i) => (rh && rh[i] ? tot[i] / rh[i] * 100 : null));
      return { nama: s.nama, porsi: s.porsi, pm: num(s.jumlah), akg: a ? a.nama : '', waktu: waktuMakan(a && a.nama), st, pct, min: a && a.min, max: a && a.max, ref: rh, tot };
    });

    // standar porsi Juknis: satuan penukar aktual vs standar (tertimbang PM tiap porsi)
    const standar = {};
    ['besar', 'kecil'].forEach(g => {
      const akt = {}, std = {}, gram = {}, nama = {};
      KEL_PANGAN.forEach(([k]) => { akt[k] = 0; std[k] = 0; gram[k] = 0; nama[k] = []; });
      rows.forEach(r => {
        if (!r.nama || r[g].H == null) return;
        const k = kelPangan(r.tkpi, r.nama); if (!k) return;
        const w = r[g].Hg != null ? r[g].Hg : r[g].H;
        akt[k] += w / spGram(k, r.tkpi, r.nama);
        gram[k] += w;
        nama[k].push(r.nama.split(',')[0].toLowerCase());
      });
      const ks = kelompok.filter(x => x.porsi === g);
      const W = ks.reduce((t, x) => t + x.pm, 0);
      KEL_PANGAN.forEach(([k]) => { std[k] = W ? ks.reduce((t, x) => t + x.pm * stdSP(stdKey(x.akg), k), 0) / W : 0; });
      standar[g] = KEL_PANGAN.map(([k, label]) => {
        const a = akt[k], sd = std[k];
        const st = !sd ? (a ? 'TAMBAHAN' : 'NA') : a < sd * 0.9 ? 'KURANG' : a > sd * 1.1 ? 'LEBIH' : 'SESUAI';
        // dalam gram: standar SP × berat 1 SP bahan yang dipakai di menu (contoh bahan bila kelompok ini kosong)
        const gps = a > 0 ? gram[k] / a : CONTOH_SP[k][1];
        const bahan = nama[k].length ? [...new Set(nama[k])].join(', ') : `(contoh: ${CONTOH_SP[k][0]})`;
        return { k, label, akt: a, std: sd, st, g: gram[k], gStd: sd * gps, bahan };
      });
    });

    // rekap gabungan: bahan unik (urutan input), jumlahkan kebutuhan + buffer
    const rekapMap = new Map();
    rows.forEach(r => {
      if (!r.nama) return;
      const k = r.nama.toUpperCase();
      if (!rekapMap.has(k)) rekapMap.set(k, { nama: r.nama, kode: r.kode, besar: 0, kecil: 0 });
      const e = rekapMap.get(k);
      e.besar += r.besar.N || 0;
      e.kecil += r.kecil.N || 0;
    });
    const rekap = [...rekapMap.values()].map(e => ({ ...e, total: e.besar + e.kecil }));
    return { pm, total, rows, verif, rekap, kelompok, standar };
  }

  /* ---------- render: identitas & dokumen ---------- */
  function bindSimple(sel, get, set, upper) {
    const el = $(sel);
    el.value = upper ? String(get() || '').toUpperCase() : get() || '';
    const toUpper = () => {
      if (!upper || el.value === el.value.toUpperCase()) return;
      // ubah ke huruf kapital tanpa memindahkan posisi kursor
      const a = el.selectionStart, b = el.selectionEnd;
      el.value = el.value.toUpperCase();
      try { if (document.activeElement === el) el.setSelectionRange(a, b); } catch (e) {}
    };
    el.addEventListener('input', e => {
      if (!e.isComposing) toUpper(); // keyboard HP (Gboard) jangan diganggu saat masih menyusun kata
      set(upper ? el.value.toUpperCase() : el.value); update(); save();
    });
    if (upper) ['compositionend', 'blur'].forEach(ev => el.addEventListener(ev, toUpper));
  }
  function initStatic() {
    bindSimple('#fTanggal', () => state.identitas.tanggal, v => { state.identitas.tanggal = v; });
    bindSimple('#fPic', () => state.identitas.pic, v => { state.identitas.pic = v; renderTtd(true); }, true);
    bindSimple('#fMenu', () => state.identitas.menu, v => { state.identitas.menu = v; }, true);
    bindSimple('#fCatatan', () => state.catatan, v => { state.catatan = v; });
    bindSimple('#fKop1', () => state.dok.kop1, v => { state.dok.kop1 = v; });
    bindSimple('#fKop2', () => state.dok.kop2, v => { state.dok.kop2 = v; });
    bindSimple('#fJudul', () => state.dok.judul, v => { state.dok.judul = v; });
    bindSimple('#fTempat', () => state.dok.tempat, v => { state.dok.tempat = v; });
    bindSimple('#fNomor', () => state.dok.nomor, v => { state.dok.nomor = v; });
    bindLogo();
    bindBackup();
  }
  function renderStaticValues() {
    $('#fTanggal').value = state.identitas.tanggal || '';
    $('#fPic').value = (state.identitas.pic || '').toUpperCase();
    $('#fMenu').value = (state.identitas.menu || '').toUpperCase();
    $('#fCatatan').value = state.catatan || '';
    $('#fKop1').value = state.dok.kop1 || '';
    $('#fKop2').value = state.dok.kop2 || '';
    $('#fJudul').value = state.dok.judul || '';
    $('#fTempat').value = state.dok.tempat || '';
    $('#fNomor').value = state.dok.nomor || '';
    renderLogo();
  }

  function renderTtd(onlyPlaceholder) {
    const grid = $('#ttdGrid');
    if (onlyPlaceholder) {
      const n = grid.querySelector('[data-ttd="0"][data-f="nama"]');
      if (n) n.placeholder = state.identitas.pic || 'Kosongkan untuk ditulis tangan';
      return;
    }
    grid.innerHTML = state.dok.ttd.slice(0, 1).map((t, i) => `
      <div class="ttd">
        <h3>Penyusun (penanggung jawab dokumen)</h3>
        <label class="field"><span>Judul</span><input type="text" data-ttd="${i}" data-f="judul" value="${esc(t.judul)}"></label>
        <label class="field"><span>Jabatan</span><input type="text" data-ttd="${i}" data-f="jabatan" value="${esc(t.jabatan)}" placeholder="Contoh: Akuntan"></label>
        <label class="field"><span>Nama</span><input type="text" data-ttd="${i}" data-f="nama" value="${esc(t.nama)}"
          placeholder="${i === 0 ? esc(state.identitas.pic || 'Kosongkan untuk ditulis tangan') : 'Kosongkan untuk ditulis tangan'}"></label>
        ${i === 0 ? `<label class="field"><span>Nomor STR (opsional)</span><input type="text" data-ttd="0" data-f="str" value="${esc(t.str || '')}" placeholder="Nomor STR"></label>` : ''}
      </div>`).join('');
    grid.querySelectorAll('input').forEach(el => el.addEventListener('input', () => {
      state.dok.ttd[+el.dataset.ttd][el.dataset.f] = el.value; save();
      if (el.dataset.f === 'nama' && lastCalc) updateSteps(lastCalc);
    }));
    if (lastCalc) updateSteps(lastCalc);
  }

  /* ---------- identitas dokumen: nomor, waktu cetak ---------- */
  function kodeIsi() {
    // sidik jari isi lembar: berubah bila PM, bahan, atau gramasi berubah
    const src = JSON.stringify([state.identitas, state.sasaran.map(x => [x.nama, x.porsi, x.jumlah]), state.bahan.map(b => b.cara === 'total' ? [b.nama, 'total', b.total] : [b.nama, 'porsi', b.besar, b.kecil])]);
    let h = 2166136261;
    for (let i = 0; i < src.length; i++) { h ^= src.charCodeAt(i); h = Math.imul(h, 16777619); }
    return (h >>> 0).toString(36).toUpperCase().padStart(6, '0').slice(-6);
  }
  function nomorDok() {
    if (String(state.dok.nomor || '').trim()) return state.dok.nomor.trim();
    const t = String(state.identitas.tanggal || todayIso()).replace(/-/g, '');
    return `TG-${t}-${kodeIsi()}`;
  }
  function waktuCetak() {
    const d = new Date();
    return `${tanggalPanjang(localIso(d)).replace(/^[^,]+,\s*/, '')}, pukul ${String(d.getHours()).padStart(2, '0')}.${String(d.getMinutes()).padStart(2, '0')}`;
  }

  /* ---------- logo kop (unggah sendiri) ---------- */
  function renderLogo() {
    const box = $('#logoPrev'); if (!box) return;
    box.innerHTML = state.dok.logo ? `<img src="${esc(logoAman(state.dok.logo))}" alt="Logo kop" onerror="this.replaceWith(Object.assign(document.createElement('span'), { textContent: 'Logo tidak tersedia' }))">` : '<span>Belum ada logo</span>';
    $('#btnLogoDel').hidden = !state.dok.logo;
    $('#btnLogoDef').hidden = state.dok.logo === LOGO_BAWAAN;
  }
  function bindLogo() {
    const inp = $('#fLogo'); if (!inp) return;
    inp.addEventListener('change', () => {
      const f = inp.files && inp.files[0]; inp.value = '';
      if (!f) return;
      if (!/^image\//.test(f.type)) { toast('Pilih file gambar (PNG atau JPG).'); return; }
      const img = new Image(), url = URL.createObjectURL(f);
      img.onload = () => {
        const k = Math.min(1, 360 / Math.max(img.width, img.height));
        const cv = document.createElement('canvas');
        cv.width = Math.max(1, Math.round(img.width * k)); cv.height = Math.max(1, Math.round(img.height * k));
        cv.getContext('2d').drawImage(img, 0, 0, cv.width, cv.height);
        URL.revokeObjectURL(url);
        state.dok.logo = cv.toDataURL('image/png');
        renderLogo(); save(); toast('Logo kop dipasang. Lihat hasilnya di pratinjau A4.');
      };
      img.onerror = () => { URL.revokeObjectURL(url); toast('Gambar tidak bisa dibaca. Coba file PNG atau JPG lain.'); };
      img.src = url;
    });
    $('#btnLogoDel').addEventListener('click', () => { state.dok.logo = ''; renderLogo(); save(); toast('Logo kop dihapus.'); });
    $('#btnLogoDef').addEventListener('click', () => { state.dok.logo = LOGO_BAWAAN; renderLogo(); save(); toast('Logo BGN dipasang kembali.'); });
  }

  // ExcelJS butuh data base64: ubah logo berupa alamat file (logo bawaan) menjadi data URL
  let logoDataUrl = '';
  async function siapkanLogoExcel() {
    logoDataUrl = '';
    const src = state.dok.logo;
    if (!src || /^data:/.test(src)) return;
    try {
      const blob = await (await fetch(src)).blob();
      logoDataUrl = await new Promise((ok, no) => { const r = new FileReader(); r.onload = () => ok(r.result); r.onerror = no; r.readAsDataURL(blob); });
    } catch (e) { logoDataUrl = ''; }
  }

  /* ---------- cadangan data (ekspor / impor) ---------- */
  let pendingBackup = null;
  function bindBackup() {
    $('#btnBackup').addEventListener('click', () => {
      if (window.GIZI_PREVIEW) { toast('Unduh cadangan aktif setelah aplikasi dipasang di Netlify.'); return; }
      const data = { app: 'TakarGizi', versi: APP_VERSION, dibuat: new Date().toISOString(), lembar: state, dataPm: pmSets() };
      const blob = new Blob([JSON.stringify(data, null, 1)], { type: 'application/json' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = `TakarGizi_cadangan_${todayIso()}.json`;
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 4000);
      toast('Cadangan diunduh. Simpan file-nya di tempat aman (Drive, WA, atau email).');
    });
    const inp = $('#fRestore'), box = $('#restoreAsk');
    inp.addEventListener('change', () => {
      const f = inp.files && inp.files[0]; inp.value = '';
      if (!f) return;
      const rd = new FileReader();
      rd.onload = () => {
        try {
          const d = JSON.parse(rd.result);
          const s = d && d.lembar;
          if (!d || d.app !== 'TakarGizi' || !migrasi(JSON.parse(JSON.stringify(s)))) throw new Error('bukan cadangan');
          pendingBackup = d;
          const tgl = d.dibuat && !Number.isNaN(new Date(d.dibuat).getTime()) ? tanggalPanjang(localIso(new Date(d.dibuat))).replace(/^[^,]+,\s*/, '') : 'tanpa tanggal';
          box.querySelector('p').textContent = `Ganti semua isian sekarang dengan cadangan ${tgl} (${s.bahan.filter(b => b.nama).length} bahan, menu: ${s.identitas && s.identitas.menu || '-'})? Data PM tersimpan di cadangan ikut digabungkan.`;
          box.hidden = false;
        } catch (e) { toast('File ini bukan cadangan TakarGizi.'); }
      };
      rd.readAsText(f);
    });
    $('#restoreNo').addEventListener('click', () => { pendingBackup = null; box.hidden = true; });
    $('#restoreYes').addEventListener('click', () => {
      const d = pendingBackup; if (!d) return;
      const s = migrasi(JSON.parse(JSON.stringify(d.lembar)));
      if (!s) { toast('Isi cadangan tidak lengkap, data tidak diubah.'); return; }
      state = s;
      if (Array.isArray(d.dataPm) && d.dataPm.length) {
        const sets = pmSets();
        d.dataPm.forEach(p => { if (!p || typeof p.nama !== 'string' || !Array.isArray(p.sasaran)) return; const i = sets.findIndex(x => x.nama.toLowerCase() === String(p.nama).toLowerCase()); if (i >= 0) sets[i] = p; else sets.push(p); });
        pmSetsSave(sets);
      }
      pendingBackup = null; box.hidden = true;
      renderAll(); save(); toast('Cadangan dipulihkan.');
    });
  }

  /* ---------- render: penerima manfaat ---------- */
  function renderPm() {
    const box = $('#pmTable');
    const akgOpts = cur => `<option value="">Pilih acuan…</option>` + AKG.filter(a => !/^rata-rata/i.test(a.nama))
      .map(a => `<option${a.nama === cur ? ' selected' : ''}>${esc(a.nama)}</option>`).join('');
    box.innerHTML = `<div class="pm-row pm-head" role="row"><span>Kelompok sasaran</span><span>Acuan AKG (Tabel 2 Juknis)</span><span>Kelompok porsi</span><span class="num">Jumlah</span><span></span></div>` +
      state.sasaran.map(s => `
      <div class="pm-row" role="row" data-id="${s.id}">
        <input type="text" data-f="nama" value="${esc(s.nama)}" aria-label="Kelompok sasaran" placeholder="Nama sasaran">
        <select class="akg-sel" data-akg aria-label="Acuan AKG ${esc(s.nama)}">${akgOpts(sasaranAkg(s))}</select>
        <div class="seg" role="group" aria-label="Kelompok porsi">
          <button type="button" data-porsi="besar" aria-pressed="${s.porsi === 'besar'}">Besar</button>
          <button type="button" data-porsi="kecil" aria-pressed="${s.porsi === 'kecil'}">Kecil</button>
        </div>
        <input type="text" inputmode="numeric" class="num" data-f="jumlah" value="${esc(s.jumlah)}" aria-label="Jumlah ${esc(s.nama)}" placeholder="0">
        <button type="button" class="icon-btn" data-del aria-label="Hapus ${esc(s.nama || 'sasaran')}">${ICON_X}</button>
      </div>`).join('');
    box.querySelectorAll('.pm-row[data-id]').forEach(row => {
      const s = state.sasaran.find(x => x.id === row.dataset.id);
      row.querySelectorAll('input').forEach(el => el.addEventListener('input', () => {
        s[el.dataset.f] = el.value;
        if (el.dataset.f === 'nama' && !s.akg) row.querySelector('[data-akg]').value = guessAkg(s.nama);
        update(); save();
      }));
      row.querySelector('[data-akg]').addEventListener('change', e => { s.akg = e.target.value; update(); save(); });
      row.querySelectorAll('[data-porsi]').forEach(btn => btn.addEventListener('click', () => {
        s.porsi = btn.dataset.porsi;
        row.querySelectorAll('[data-porsi]').forEach(b => b.setAttribute('aria-pressed', String(b === btn)));
        update(); save();
      }));
      row.querySelector('[data-del]').addEventListener('click', () => {
        state.sasaran = state.sasaran.filter(x => x !== s); renderPm(); update(); save();
      });
    });    renderPmSaved();
  }

  /* ---------- data PM tersimpan (dipakai ulang tanpa input manual) ---------- */
  const PM_KEY = 'kalkulator-gizi-pm-v1';
  const pmSets = () => { try { const v = JSON.parse(localStorage.getItem(PM_KEY) || '[]'); return Array.isArray(v) ? v : []; } catch (e) { return []; } };
  const pmSetsSave = v => { try { localStorage.setItem(PM_KEY, JSON.stringify(v)); return true; } catch (e) { return false; } };
  const pmPick = s => ({ nama: String(s.nama || '').trim(), porsi: s.porsi === 'kecil' ? 'kecil' : 'besar', jumlah: String(s.jumlah || '').trim(), akg: s.akg || '' });
  const pmSig = list => JSON.stringify(list.map(pmPick).filter(x => x.nama || x.jumlah));
  const pmTotal = list => list.reduce((a, s) => a + (num(s.jumlah) || 0), 0);
  let pmDelArmed = -1;
  function renderPmSaved() {
    const box = $('#pmChips'); if (!box) return;
    const sets = pmSets(), now = pmSig(state.sasaran);
    box.innerHTML = sets.length ? sets.map((p, i) => {
      const on = pmSig(p.sasaran) === now;
      return `<span class="pm-chip${on ? ' on' : ''}"><button type="button" data-use="${i}" aria-pressed="${on}"><b>${esc(p.nama)}</b><span>${fmt(pmTotal(p.sasaran), 0)} PM · ${p.sasaran.length} kelompok</span></button>`
        + `<button type="button" class="pm-chip-x${pmDelArmed === i ? ' armed' : ''}" data-delset="${i}" aria-label="Hapus data ${esc(p.nama)}">${pmDelArmed === i ? 'Hapus?' : ICON_X}</button></span>`;
    }).join('') : '<p class="pm-saved-empty">Belum ada. Isi tabel di bawah sekali, lalu tekan <b>Simpan data PM ini</b>. Berikutnya cukup pilih datanya.</p>';
    box.querySelectorAll('[data-use]').forEach(b => b.addEventListener('click', () => {
      const p = pmSets()[+b.dataset.use]; if (!p) return;
      state.sasaran = p.sasaran.map(x => ({ id: uid(), ...pmPick(x) }));
      pmDelArmed = -1; renderPm(); update(); save();
      toast(`Data PM "${p.nama}" dipakai: ${fmt(pmTotal(p.sasaran), 0)} penerima manfaat.`);
    }));
    box.querySelectorAll('[data-delset]').forEach(b => b.addEventListener('click', () => {
      const i = +b.dataset.delset;
      if (pmDelArmed !== i) { pmDelArmed = i; renderPmSaved(); setTimeout(() => { if (pmDelArmed === i) { pmDelArmed = -1; renderPmSaved(); } }, 4000); return; }
      const sets = pmSets(); const [gone] = sets.splice(i, 1); pmSetsSave(sets); pmDelArmed = -1; renderPmSaved();
      if (gone) toast(`Data PM "${gone.nama}" dihapus.`);
    }));
  }
  /* ---------- isi PM otomatis dari PDF MPM Kesambi (paket data tersembunyi) ---------- */
  function bacaPaketMpm(buf) {
    const u = new Uint8Array(buf); let t = '';
    for (let i = 0; i < u.length; i += 0x8000) t += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000));
    const m = t.match(/SPPGDATA:([A-Za-z0-9+\/=]+):SPPGEND/) || t.match(/MPMDATA:([A-Za-z0-9+\/=]+):MPMEND/);
    if (!m) return null;
    const o = JSON.parse(decodeURIComponent(escape(atob(m[1]))));
    return o && o.data && !o.hari ? Object.assign({}, o, o.data) : o;
  }
  function labelMpm(kat, nama) {
    const n = String(nama || '').trim(), k = String(kat || '').toUpperCase(), nl = n.toLowerCase();
    const kls = (nl.match(/kelas\s*(\d+)/) || [])[1];
    if (/guru|pendidik/.test(nl)) return 'Guru';
    if (/tendik|tenaga kependidikan/.test(nl)) return 'Tenaga kependidikan';
    if (/balita/.test(nl)) return 'Balita';
    if (/busui|menyusui/.test(nl)) return 'Ibu menyusui';
    if (/bumil|hamil/.test(nl)) return 'Ibu hamil';
    if (kls) { const c = +kls; if (c <= 3) return 'SD Kelas 1-3'; if (c <= 6) return 'SD Kelas 4-6'; if (c <= 9) return 'SMP'; return 'SMA'; }
    if (k === 'TK') return 'TK/PAUD';
    if (k === 'UJI') return 'Uji organoleptik ' + n;
    return (k ? k + ' ' : '') + n;
  }
  function terapkanMpm(P, h) {
    const grup = {}, rinci = [], baris = [];
    for (const s of h.sekolah || []) {
      if (s.libur || s.nonaktif) continue;
      let tot = 0, nB = 0, nK = 0;
      const perSek = {};
      for (const k of s.kelompok || []) {
        const j = k.masuk === false ? 0 : (+k.jumlah || 0); if (!j) continue;
        const lb = labelMpm(s.kategori, k.nama), po = k.porsi === 'kecil' ? 'kecil' : 'besar', key = lb + '|' + po;
        (grup[key] = grup[key] || { nama: lb, porsi: po, jumlah: 0, sek: [] }).jumlah += j;
        grup[key].sek.push(s.nama + ' ' + j); tot += j; if (po === 'kecil') nK += j; else nB += j;
        (perSek[key] = perSek[key] || { sekolah: s.nama, label: lb, porsi: po, jumlah: 0 }).jumlah += j;
      }
      if (tot) rinci.push({ nama: s.nama, kategori: s.kategori, total: tot, besar: nB, kecil: nK });
      baris.push(...Object.values(perSek));
    }
    const list = Object.values(grup);
    if (!list.length) { toast('PDF MPM tidak berisi penerima manfaat untuk hari ini.'); return; }
    // data alergi per sekolah dari paket MPM v2 (tanpa nama anak)
    const alergiRinci = [];
    for (const s of h.sekolah || []) {
      if (s.libur || s.nonaktif || !Array.isArray(s.alergi)) continue;
      s.alergi.forEach(a => { const b = +a.besar || 0, k = +a.kecil || 0; if (b + k > 0) alergiRinci.push({ sekolah: s.nama, jenis: String(a.jenis || '').toUpperCase(), besar: b, kecil: k }); });
    }
    { const MK = mk();
      if (alergiRinci.length) {
        MK.alergi.on = true; MK.alergi.rinci = alergiRinci;
        MK.alergi.jenis = [...new Set(alergiRinci.map(a => a.jenis))].join(', ');
        MK.alergi.besar = String(alergiRinci.reduce((t, a) => t + a.besar, 0)); MK.alergi.kecil = String(alergiRinci.reduce((t, a) => t + a.kecil, 0));
      } else if (MK.alergi.rinci) { MK.alergi.rinci = null; }
    }
    state.sasaran = list.map(g => ({ id: uid(), nama: g.porsi === 'kecil' && /^(Guru|SMA|SMP|Ibu)/.test(g.nama) ? g.nama + ' (porsi kecil)' : g.nama, akg: guessAkg(g.nama), porsi: g.porsi, jumlah: String(g.jumlah) }));
    state.mpm = { tanggal: h.tanggal, hari: h.hari, dibuat: P.dibuat, periode: P.periode, versi: P.versi, total: h.total, kecil: h.kecil, besar: h.besar, rinci, baris, grup: list.map(g => ({ nama: g.nama, porsi: g.porsi, jumlah: g.jumlah, sek: g.sek })) };
    if (h.tanggal) state.identitas.tanggal = h.tanggal;
    renderAll(); save(); renderMpmInfo();
    toast(`Data PM ${h.hari || ''} ${h.tanggal || ''} terisi: ${fmt(h.total, 0)} PM`);
  }
  // rincian per sekolah/pos mengikuti menu yang sedang dihitung (utama / B3 / alergi)
  function posMenu(Mm) {
    const K = mk(), menu = K.aktif;
    const base = Mm.rinci.map(x => ({ nama: x.nama, ket: x.kategori || '', besar: +x.besar || 0, kecil: +x.kecil || 0 }));
    if (!adaKhusus(K)) return base;
    const baris = Mm.baris || [];
    const b3Of = p => { const o = { besar: 0, kecil: 0 };
      if (baris.length) baris.filter(x => x.sekolah === p.nama && B3_RE.test(x.label)).forEach(x => { o[x.porsi] += +x.jumlah || 0; });
      else if (/^B3$/i.test(p.ket)) { o.besar = p.besar; o.kecil = p.kecil; }
      return o; };
    const alOf = p => { const o = { besar: 0, kecil: 0 }; (K.alergi.rinci || []).filter(a => a.sekolah === p.nama).forEach(a => { o.besar += a.besar; o.kecil += a.kecil; }); return o; };
    if (menu === 'b3') return base.map(p => ({ ...p, ...b3Of(p) })).filter(p => p.besar + p.kecil > 0);
    const kuOf = p => { const o = { besar: 0, kecil: 0 }; (K.kurang.rinci || []).filter(a => a.sekolah === p.nama).forEach(a => { o.besar += nMK(a.besar); o.kecil += nMK(a.kecil); }); return o; };
    if (menu === 'alergi') return base.map(p => ({ ...p, ...alOf(p) })).filter(p => p.besar + p.kecil > 0);
    if (menu === 'kurang') return base.map(p => ({ ...p, ...kuOf(p) })).filter(p => p.besar + p.kecil > 0);
    return base.map(p => { const q = { ...p };
      if (K.b3.on) { const b = b3Of(p); q.besar -= b.besar; q.kecil -= b.kecil; }
      if (K.alergi.on) { const a = alOf(p); q.besar -= a.besar; q.kecil -= a.kecil; }
      if (K.kurang.on) { const a = kuOf(p); q.besar -= a.besar; q.kecil -= a.kecil; }
      q.besar = Math.max(0, q.besar); q.kecil = Math.max(0, q.kecil); return q; }).filter(p => p.besar + p.kecil > 0);
  }
  // Kebutuhan bahan baku per sekolah/pos = jumlah porsi × berat kotor/porsi × (1 + buffer)
  function dataPerSekolah(c) {
    const bahan = c.rows.filter(r => r.nama && (r.besar.J != null || r.kecil.J != null));
    const M = state.mpm;
    let pos = [], dariMpm = false;
    if (M && M.rinci && M.rinci.length && M.rinci.every(x => x.besar != null)) {
      pos = posMenu(M); dariMpm = true;
    } else {
      pos = (state.sasaran || []).filter(x => num(x.jumlah) > 0).map(x => ({ nama: x.nama, ket: 'kelompok sasaran', besar: x.porsi === 'kecil' ? 0 : num(x.jumlah), kecil: x.porsi === 'kecil' ? num(x.jumlah) : 0 }));
    }
    const kg = (r, p) => {
      const b = r.besar, k = r.kecil;
      const vb = b.J != null ? b.J * p.besar * (1 + (b.M || 0)) : 0;
      const vk = k.J != null ? k.J * p.kecil * (1 + (k.M || 0)) : 0;
      return (vb + vk) / 1000;
    };
    const pcsOf = r => r.split && r.split.satuan === 'pcs' && r.split.pcsPer ? r.split.pcsPer : null;
    return { bahan, pos, kg, pcsOf, dariMpm, M };
  }
  // Lampiran PDF: kebutuhan bahan per sekolah/pos (A4 mendatar, maks 7 bahan per halaman)
  function lampiranSekolahHtml(c) {
    const D = dataPerSekolah(c);
    if (!D.bahan.length || !D.pos.length) return '';
    const id = state.identitas, per = 7, grup = [];
    for (let i = 0; i < D.bahan.length; i += per) grup.push(D.bahan.slice(i, i + per));
    const sB = D.pos.reduce((a, p) => a + p.besar, 0), sK = D.pos.reduce((a, p) => a + p.kecil, 0);
    const sumber = D.dariMpm ? `Sumber jumlah porsi: PDF MPM ${esc(D.M.hari || '')} ${esc(D.M.tanggal ? tanggalPanjang(D.M.tanggal) : '')}` : 'Per kelompok sasaran (belum ada rincian per sekolah dari PDF MPM)';
    return grup.map((bh, gi) => {
      const tot = bh.map(() => 0);
      const body = D.pos.map((p, i) => `<tr><td class="c">${i + 1}</td><td>${esc(p.nama)}${p.ket ? ` <span class="small">(${esc(p.ket)})</span>` : ''}</td><td class="c">${fmt(p.besar, 0)}</td><td class="c">${fmt(p.kecil, 0)}</td><td class="c b">${fmt(p.besar + p.kecil, 0)}</td>${bh.map((r, j) => {
        const v = D.kg(r, p); tot[j] += v; const pc = D.pcsOf(r);
        return `<td class="c">${fmt(v, 2)} <span class="small">kg</span>${pc ? ` <span class="small">· ${fmt(pc.besar * p.besar + pc.kecil * p.kecil, 0)} pcs</span>` : ''}</td>`; }).join('')}</tr>`).join('');
      return `<section class="page page-land"><div class="lamp-head"><div><b>LAMPIRAN: KEBUTUHAN BAHAN PER SEKOLAH/POS</b>${grup.length > 1 ? ` <span>(${gi + 1}/${grup.length})</span>` : ''}</div>
        <div class="lamp-meta">${esc(tanggalPanjang(id.tanggal))}&nbsp;&nbsp;|&nbsp;&nbsp;Menu: ${esc(id.menu || '-')}&nbsp;&nbsp;|&nbsp;&nbsp;Penyusun: ${esc(id.pic || '-')}</div></div>
        <table class="lamp lamp-sek"><colgroup><col style="width:7mm"><col style="width:58mm"><col style="width:16mm"><col style="width:16mm"><col style="width:16mm">${bh.map(() => '<col>').join('')}</colgroup>
        <thead><tr><th>NO</th><th>SEKOLAH / POS</th><th>PORSI BESAR<br>(PORSI)</th><th>PORSI KECIL<br>(PORSI)</th><th>TOTAL<br>(PORSI)</th>${bh.map(r => `<th>${esc(r.nama)}<br>(KG)</th>`).join('')}</tr></thead>
        <tbody>${body}<tr class="sub"><td colspan="2" class="c b">TOTAL</td><td class="c b">${fmt(sB, 0)}</td><td class="c b">${fmt(sK, 0)}</td><td class="c b">${fmt(sB + sK, 0)}</td>${tot.map(v => `<td class="c b">${fmt(v, 2)} kg</td>`).join('')}</tr></tbody></table>
        <div class="doc-note">${sumber}. Kebutuhan = (porsi besar × berat kotor/porsi besar + porsi kecil × berat kotor/porsi kecil) × (1 + buffer), dalam kg berat saat dibeli.</div></section>`;
    }).join('');
  }
  function renderPerSekolah(c) {
    const box = $('#perSekolah'); if (!box) return;
    const bahan = c.rows.filter(r => r.nama && (r.besar.J != null || r.kecil.J != null));
    const M = state.mpm;
    let pos = [], sumber = '';
    if (M && M.rinci && M.rinci.length && M.rinci.every(x => x.besar != null)) {
      pos = posMenu(M);
      sumber = `Dari PDF MPM ${esc(M.hari || '')} ${esc(M.tanggal ? tanggalPanjang(M.tanggal) : '')}`;
    } else {
      pos = (state.sasaran || []).filter(x => num(x.jumlah) > 0).map(x => ({ nama: x.nama, ket: 'kelompok sasaran', besar: x.porsi === 'kecil' ? 0 : num(x.jumlah), kecil: x.porsi === 'kecil' ? num(x.jumlah) : 0 }));
      sumber = M ? 'PDF MPM ini belum membawa rincian besar/kecil per sekolah. Masukkan ulang PDF MPM untuk melihat per sekolah; sementara ditampilkan per kelompok sasaran.' : 'Per kelompok sasaran. Masukkan PDF MPM untuk melihat per sekolah/pos.';
    }
    if (!bahan.length || !pos.length) { box.innerHTML = `<p class="hint">${!pos.length ? 'Isi jumlah penerima manfaat dulu.' : 'Isi bahan dan takarannya dulu.'}</p>`; return; }
    const kg = (r, p) => {
      const b = r.besar, k = r.kecil;
      const vb = b.J != null ? b.J * p.besar * (1 + (b.M || 0)) : 0;
      const vk = k.J != null ? k.J * p.kecil * (1 + (k.M || 0)) : 0;
      return (vb + vk) / 1000;
    };
    const tot = bahan.map(() => 0);
    const pcsOf = r => r.split && r.split.satuan === 'pcs' && r.split.pcsPer ? r.split.pcsPer : null;
    const body = pos.map(p => `<tr><td class="l"><b>${esc(p.nama)}</b>${p.ket ? `<small>${esc(p.ket)}</small>` : ''}</td><td>${fmt(p.besar, 0)}</td><td>${fmt(p.kecil, 0)}</td><td class="tp">${fmt(p.besar + p.kecil, 0)}</td>${bahan.map((r, i) => {
      const v = kg(r, p); tot[i] += v; const pc = pcsOf(r);
      return `<td>${fmt(v, 2)} <span class="u">kg</span>${pc ? `<small>${fmt(pc.besar * p.besar + pc.kecil * p.kecil, 0)} pcs</small>` : ''}</td>`; }).join('')}</tr>`).join('');
    const sB = pos.reduce((a, p) => a + p.besar, 0), sK = pos.reduce((a, p) => a + p.kecil, 0);
    box.innerHTML = `<p class="hint ps-src">${sumber}. Satuan kg berat kotor (saat dibeli) termasuk buffer.</p>
      <input type="search" class="ps-cari" placeholder="Cari sekolah/pos, misalnya: SMAN 1 ANJATAN" aria-label="Cari sekolah atau pos">
      <div class="dt-scroll"><table class="dt ps-t"><thead><tr><th class="l">Sekolah / pos</th><th class="gb">Porsi besar<small class="u-h">(porsi)</small></th><th class="gk">Porsi kecil<small class="u-h">(porsi)</small></th><th class="gt">Total porsi<small class="u-h">(porsi)</small></th>${bahan.map(r => `<th>${esc(r.nama)}<small class="u-h">(kg)</small></th>`).join('')}</tr></thead>
      <tbody>${body}</tbody>
      <tfoot><tr><td class="l"><b>Total</b></td><td>${fmt(sB, 0)}</td><td>${fmt(sK, 0)}</td><td class="tp">${fmt(sB + sK, 0)}</td>${tot.map(v => `<td><b>${fmt(v, 2)} kg</b></td>`).join('')}</tr></tfoot></table></div>`;
    const cari = box.querySelector('.ps-cari');
    cari.addEventListener('input', () => { const q = cari.value.trim().toLowerCase(); box.querySelectorAll('tbody tr').forEach(tr => { tr.hidden = q && !tr.cells[0].textContent.toLowerCase().includes(q); }); });
  }

  /* ================= ASISTEN PINTAR (rumus, tanpa internet) =================
     1) Bahan dari menu: teks menu → daftar bahan TKPI + gramasi awal dari standar porsi Juknis.
     2) Seimbangkan gizi: cari faktor pengali gramasi tiap bahan agar energi, protein, lemak,
        karbohidrat & serat mendekati tengah target AKG porsi besar & kecil sekaligus.
     Hasil selalu ditampilkan dulu untuk diperiksa ahli gizi, dan bisa diurungkan. */
  const MASAK = /\b(sayur|sayuran|bening|tumis|tumisan|cah|goreng|gorengan|bakar|panggang|rebus|kukus|semur|opor|balado|sambal|sop|sup|soto|pepes|saus|asam manis|kuah|gulai|kare|kari|rica|rica-rica|bumbu|kecap|krispi|crispy|geprek|penyet|orak arik|orak-arik|dadar|ceplok|pindang|mangut|garang asem|lodeh|asem|asam|potong|iris|fillet|filet|segar|putih|matang|dan|dengan|isi|campur|mix)\b/g;
  const MENU_KAMUS = [
    [/\bnasi\b|\bberas\b/, 'BERAS GILING, MENTAH'],
    [/\bmie\b|\bmi\b/, null], [/\bkentang\b/, null], [/\bjagung\b/, null], [/\bsingkong\b|\bubi\b/, null],
    [/\btelur\b|\btelor\b/, null], [/\bayam\b/, null], [/\bikan\b/, null], [/\bdaging\b|\bsapi\b/, null],
    [/\btempe\b/, null], [/\btahu\b/, null],
  ];
  function bahanDariMenu(teks) {
    const parts = String(teks || '').toLowerCase().split(/[,;+\n\/]|\bdan\b/).map(x => x.trim()).filter(Boolean);
    const out = [], gagal = [];
    let butuhMinyak = false;
    for (const p of parts) {
      if (/goreng|tumis|cah|orak|dadar|ceplok|krispi|crispy|geprek/.test(p)) butuhMinyak = true;
      const kamus = MENU_KAMUS.find(([re, nm]) => nm && re.test(p));
      let t = kamus ? findTkpi(kamus[1]) : null;
      if (!t) {
        const inti = p.replace(MASAK, ' ').replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ').trim();
        const m = inti ? matchChef(inti) : null;
        t = m && m.t;
      }
      if (t) { if (!out.some(x => x.t === t)) out.push({ t, dari: p }); } else gagal.push(p);
    }
    if (butuhMinyak && !out.some(x => kelPangan(x.t) === 'lemak')) {
      const mt = searchTkpi('MINYAK KELAPA SAWIT')[0] || searchTkpi('MINYAK')[0];
      if (mt) out.push({ t: mt, dari: 'untuk menggoreng/menumis' });
    }
    return { out, gagal };
  }
  const GRAM_CADANGAN = { karbo: [150, 100], hewani: [60, 40], nabati: [50, 35], sayur: [75, 50], buah: [100, 75], lemak: [5, 5], susu: [200, 150] };
  function gramasiAwal(list, c) {
    const perKel = {};
    list.forEach(x => { const k = kelPangan(x.t, x.t.nama); x.k = k; if (k) perKel[k] = (perKel[k] || 0) + 1; });
    return list.map(x => {
      const res = {};
      ['besar', 'kecil'].forEach((g, gi) => {
        if (!x.k) { res[g] = 5; return; }
        const st = (c.standar[g] || []).find(e => e.k === x.k);
        let gr = st && st.std > 0 ? st.std * spGram(x.k, x.t, x.t.nama) : GRAM_CADANGAN[x.k][gi];
        gr = gr / perKel[x.k];
        res[g] = Math.max(1, Math.round(gr));
      });
      return { ...x, ...res };
    });
  }

  function hitungSeimbang(c, hanyaId, stabil) {
    // variabel: pengali per bahan (mode total: 1 pengali untuk kedua porsi; mode per porsi: 1 per porsi)
    const W = [2, 1.5, 1, 1, 0.6];
    const target = {}, aktif = {};
    ['besar', 'kecil'].forEach(g => {
      const ada = c.pm[g] > 0 && c.verif[g].some(v => v.max > 0);
      aktif[g] = ada;
      target[g] = c.verif[g].map(v => (v.min != null && v.max > 0) ? (v.min + v.max) / 2 : null);
    });
    const vars = [], kontrib = []; // kontrib: {g, vi, coef[5]}
    const nKel = {}; c.rows.forEach(x => { if (x.nama && x.tkpi) { const kk = kelPangan(x.tkpi, x.nama); if (kk) nKel[kk] = (nKel[kk] || 0) + 1; } });
    const stdGram = (r, k, g) => { const st = (c.standar[g] || []).find(e => e.k === k); return st && st.std > 0 ? st.std * spGram(k, r.tkpi, r.nama) / (nKel[k] || 1) : null; };
    c.rows.forEach(r => {
      const b = state.bahan.find(x => x.id === r.id);
      if (!b || !r.nama || !r.tkpi || (hanyaId && r.id !== hanyaId)) return;
      const k = kelPangan(r.tkpi, r.nama);
      if (!k) return; // bumbu tidak diubah
      if (r.besar.serap || r.kecil.serap || isMinyakGoreng(r.tkpi)) return; // minyak goreng: gizinya dari minyak terserap, tidak diubah
      const per = g => (r[g].H > 0 ? r[g].gizi.map(v => v / r[g].H) : null);
      if (b.cara === 'total') {
        if (!(num(b.total && b.total.nilai) > 0) || !r.split) return;
        // dua pengali (besar & kecil); nanti diterjemahkan ke total baru + persen porsi kecil baru
        ['besar', 'kecil'].forEach(g => {
          const pc = per(g); if (!pc || !aktif[g]) return;
          const vi = vars.push({ id: r.id, cara: 'total', g, nama: r.nama, k, H: r[g].H, K: r[g].K || 0, r: r.split.r, std: stdGram(r, k, g) }) - 1;
          kontrib.push({ g, vi, base: r[g].H, coef: pc });
        });
      } else {
        ['besar', 'kecil'].forEach(g => {
          if (!aktif[g] || !(b[g] && b[g].mode === 'gram' && num(b[g].nilai) > 0)) return;
          const pc = per(g); if (!pc) return;
          const vi = vars.push({ id: r.id, cara: g, nama: r.nama, k, H: r[g].H, std: stdGram(r, k, g) }) - 1;
          kontrib.push({ g, vi, base: r[g].H, coef: pc });
        });
      }
    });
    if (!vars.length) return null;
    // total tetap (bahan yang tidak diubah)
    const tetap = { besar: [0, 0, 0, 0, 0], kecil: [0, 0, 0, 0, 0] };
    ['besar', 'kecil'].forEach(g => {
      for (let i = 0; i < 5; i++) tetap[g][i] = c.verif[g][i].total;
      kontrib.filter(x => x.g === g).forEach(x => { for (let i = 0; i < 5; i++) tetap[g][i] -= x.base * x.coef[i]; });
    });
    const m = vars.map(() => 1), LO = 0.4, HI = 1.8;
    // batas dikaitkan ke standar porsi Juknis (70%–150% standar), bukan ke takaran sekarang,
    // supaya menekan "Pakai" berulang kali tidak terus mengecilkan/membesarkan takaran
    // saran per kartu (hanyaId): batas mutlak 70%–150% standar Juknis dan tanpa tarikan ke angka sekarang,
    // sehingga saran yang keluar sama berapa pun angka yang sedang diketik
    const sendiri = !!hanyaId || !!stabil;
    const lo = vars.map(v => v.std && v.H ? (sendiri ? 0.7 * v.std / v.H : Math.min(1, 0.7 * v.std / v.H)) : 0.85);
    const hi = vars.map(v => v.std && v.H ? (sendiri ? 1.5 * v.std / v.H : Math.max(1, 1.5 * v.std / v.H)) : 1.2);
    const REG = sendiri ? 0 : 1;
    m.forEach((v, j) => { m[j] = Math.min(hi[j], Math.max(lo[j], v)); });
    const prediksi = mm => {
      const t = { besar: tetap.besar.slice(), kecil: tetap.kecil.slice() };
      kontrib.forEach(x => { for (let i = 0; i < 5; i++) t[x.g][i] += mm[x.vi] * x.base * x.coef[i]; });
      return t;
    };
    const loss = mm => {
      const t = prediksi(mm); let L = 0;
      ['besar', 'kecil'].forEach(g => { if (!aktif[g]) return; for (let i = 0; i < 5; i++) { const T = target[g][i]; if (!T) continue; const v = c.verif[g][i], x = t[g][i]; const luar = x < v.min ? (v.min - x) / T : x > v.max ? (x - v.max) / T : 0; const d = (x - T) / T; L += W[i] * (4 * luar * luar + 0.3 * d * d); } });
      mm.forEach(v => { L += REG * 0.02 * (v - 1) * (v - 1); });
      if (stabil) mm.forEach((v, j) => { const q = vars[j].std && vars[j].H ? v * vars[j].H / vars[j].std - 1 : 0; L += 0.01 * q * q; });
      return L;
    };
    // penurunan gradien sederhana dengan batas
    let lr = 0.05, L0 = loss(m);
    for (let it = 0; it < 4000; it++) {
      const t = prediksi(m), grad = m.map(() => 0);
      ['besar', 'kecil'].forEach(g => {
        if (!aktif[g]) return;
        for (let i = 0; i < 5; i++) {
          const T = target[g][i]; if (!T) continue;
          const v = c.verif[g][i], x = t[g][i];
          const luar = x < v.min ? (x - v.min) : x > v.max ? (x - v.max) : 0;
          const d = W[i] * (8 * luar + 0.6 * (x - T)) / (T * T);
          kontrib.forEach(x => { if (x.g === g) grad[x.vi] += d * x.base * x.coef[i]; });
        }
      });
      m.forEach((v, j) => { grad[j] += REG * 0.04 * (v - 1); if (stabil && vars[j].std && vars[j].H) grad[j] += 0.02 * (v * vars[j].H / vars[j].std - 1) * vars[j].H / vars[j].std; });
      const coba = m.map((v, j) => Math.min(hi[j], Math.max(lo[j], v - lr * grad[j])));
      const L1 = loss(coba);
      if (L1 <= L0) { coba.forEach((v, j) => { m[j] = v; }); L0 = L1; lr *= 1.1; } else lr *= 0.5;
      if (lr < 1e-7) break;
    }
    // bulatkan ke takaran yang akan benar-benar ditulis, lalu hitung ulang prediksinya
    vars.forEach((v, j) => {
      if (v.cara === 'total') return;
      const b = state.bahan.find(x => x.id === v.id);
      const lama = num(b[v.cara].nilai), baru = Math.max(1, Math.round(lama * m[j])); v.baru = baru; m[j] = lama ? baru / lama : 1;
    });
    // bahan mode total: total baru = jumlah (gramasi baru × PM), persen porsi kecil = rasio × mk/mb
    const totId = [...new Set(vars.filter(v => v.cara === 'total').map(v => v.id))];
    totId.forEach(id => {
      const b = state.bahan.find(x => x.id === id), js = vars.map((v, j) => j).filter(j => vars[j].id === id && vars[j].cara === 'total');
      const jb = js.find(j => vars[j].g === 'besar'), jk = js.find(j => vars[j].g === 'kecil');
      const mb = jb != null ? m[jb] : (jk != null ? m[jk] : 1), mk = jk != null ? m[jk] : mb;
      const vb = jb != null ? vars[jb] : null, vk = jk != null ? vars[jk] : null;
      const lamaW = (vb ? vb.H * vb.K : 0) + (vk ? vk.H * vk.K : 0), baruW = (vb ? mb * vb.H * vb.K : 0) + (vk ? mk * vk.H * vk.K : 0);
      const lama = num(b.total.nilai), pcs = b.total.satuan === 'pcs';
      let tot = lamaW ? lama * baruW / lamaW : lama; tot = pcs ? Math.round(tot) : Math.round(tot * 100) / 100;
      const r0 = (vb || vk).r, rasio = vb && vk && r0 ? Math.round(r0 * mk / mb * 100) : null;
      js.forEach(j => { vars[j].baru = tot; vars[j].rasioBaru = rasio; vars[j].lama = lama; vars[j].rasioLama = r0 ? Math.round(r0 * 100) : null; });
      // hitung ulang pengali sesuai angka yang dibulatkan
      const f = lama ? tot / lama : 1, rr = rasio && r0 ? (rasio / 100) / r0 : 1;
      const W0 = (vb ? vb.H * vb.K : 0) + (vk ? vk.H * vk.K * rr : 0) || 1;
      const sb = f * lamaW / W0;
      if (jb != null) m[jb] = sb; if (jk != null) m[jk] = sb * rr;
    });
    return { vars, m, sebelum: prediksi(vars.map(() => 1)), sesudah: prediksi(m), target, aktif };
  }

  let undoBahan = null;
  function simpanUndo(label) {
    undoBahan = JSON.stringify(state.bahan);
    const u = $('#btnUndoPintar'); if (u) { u.hidden = false; u.title = 'Urungkan: ' + label; }
  }
  function dlgPintar(html) {
    let d = $('#pintarDlg');
    if (!d) { d = document.createElement('dialog'); d.id = 'pintarDlg'; d.className = 'imp-dlg pintar-dlg'; document.body.appendChild(d); }
    d.innerHTML = html;
    if (d.showModal) d.showModal(); else d.setAttribute('open', '');
    d.querySelectorAll('[data-tutup]').forEach(b => b.addEventListener('click', () => { if (d.close) d.close(); else d.removeAttribute('open'); }));
    return d;
  }
  const tutupDlg = d => { if (d.close) d.close(); else d.removeAttribute('open'); };

  function bukaBahanDariMenu() {
    const menu = state.identitas.menu || '';
    const d = dlgPintar(`<h2>✨ Bahan dari menu</h2>
      <p class="hint" style="margin:0">Tulis menu dipisah koma. Aplikasi mencari bahan di TKPI dan mengisi gramasi bersih awal per porsi dari standar porsi Juknis (tertimbang jumlah PM). Periksa lalu ubah bila perlu.</p>
      <input type="text" id="pmMenu" class="caps" value="${esc(menu)}" placeholder="NASI PUTIH, AYAM BAKAR, TUMIS BAYAM, TEMPE GORENG, PISANG">
      <div id="pmHasil" class="imp-preview"></div>
      <label class="imp-check"><input type="checkbox" id="pmGanti"> Ganti semua bahan yang ada sekarang</label>
      <div class="imp-actions"><button class="btn ghost" data-tutup type="button">Batal</button><button class="btn secondary" id="pmBaca" type="button">Cari bahan</button><button class="btn primary" id="pmPakai" type="button" disabled>Masukkan bahan</button></div>`);
    let hasil = [];
    const baca = () => {
      const { out, gagal } = bahanDariMenu(d.querySelector('#pmMenu').value);
      hasil = gramasiAwal(out, lastCalc || calc());
      d.querySelector('#pmHasil').innerHTML = hasil.length ? `<table class="imp-table"><thead><tr><th>Dari menu</th><th>Bahan TKPI</th><th>Kelompok</th><th class="r">Besar (g)</th><th class="r">Kecil (g)</th></tr></thead><tbody>${hasil.map((x, i) => `<tr><td>${esc(x.dari)}</td><td><b>${esc(x.t.nama)}</b></td><td>${esc(x.k || 'bumbu')}</td><td class="r"><input class="num pm-g" data-i="${i}" data-g="besar" value="${x.besar}"></td><td class="r"><input class="num pm-g" data-i="${i}" data-g="kecil" value="${x.kecil}"></td></tr>`).join('')}</tbody></table>` : '<p class="hint">Belum ada bahan yang dikenali.</p>';
      if (gagal.length) d.querySelector('#pmHasil').insertAdjacentHTML('beforeend', `<p class="warn" style="margin:6px 0 0">Tidak dikenali: ${esc(gagal.join(', '))}. Tambahkan manual lewat “+ Tambah bahan”.</p>`);
      d.querySelectorAll('.pm-g').forEach(inp => inp.addEventListener('input', () => { hasil[+inp.dataset.i][inp.dataset.g] = num(inp.value); }));
      d.querySelector('#pmPakai').disabled = !hasil.length;
    };
    d.querySelector('#pmBaca').addEventListener('click', baca);
    d.querySelector('#pmMenu').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); baca(); } });
    if (menu) baca();
    d.querySelector('#pmPakai').addEventListener('click', () => {
      simpanUndo('bahan dari menu');
      const baru = hasil.map(x => ({ id: uid(), nama: x.t.nama, besar: porsiInput('gram', String(x.besar).replace('.', ',')), kecil: porsiInput('gram', String(x.kecil).replace('.', ',')) }));
      const ganti = d.querySelector('#pmGanti').checked;
      state.bahan = ganti ? baru : state.bahan.filter(b => b.nama).concat(baru);
      if (!state.identitas.menu) { state.identitas.menu = d.querySelector('#pmMenu').value.toUpperCase(); const f = $('#fMenu'); if (f) f.value = state.identitas.menu; }
      tutupDlg(d); renderBahan(); update(); save();
      toast(`${baru.length} bahan dimasukkan dari menu. Periksa gramasinya, lalu coba “Seimbangkan gizi”.`);
    });
  }

  function bukaSeimbang() {
    const c = lastCalc || calc();
    const R = hitungSeimbang(c);
    if (!R) { toast('Belum ada bahan dengan takaran yang bisa disesuaikan. Isi bahan & jumlah PM dulu.'); return; }
    const fmtN = (v, i) => fmt(v, NUTR[i].dec);
    const stt = (v, g, i) => { const x = c.verif[g][i]; if (!(x.max > 0)) return ''; return v < x.min ? 'KURANG' : v > x.max ? 'LEBIH' : 'SESUAI'; };
    const tabelGizi = g => `<table class="imp-table sg-t"><thead><tr><th>${PORSI[g]}</th>${NUTR.map(n => `<th class="r">${n.label}</th>`).join('')}</tr></thead><tbody>
      <tr><td>Target</td>${c.verif[g].map((v, i) => `<td class="r">${v.max > 0 ? `${fmtN(v.min, i)}–${fmtN(v.max, i)}` : '–'}</td>`).join('')}</tr>
      <tr><td>Sekarang</td>${R.sebelum[g].map((v, i) => `<td class="r st-${stt(v, g, i)}">${fmtN(v, i)}</td>`).join('')}</tr>
      <tr><td><b>Usulan</b></td>${R.sesudah[g].map((v, i) => `<td class="r st-${stt(v, g, i)}"><b>${fmtN(v, i)}</b></td>`).join('')}</tr></tbody></table>`;
    const sudah = new Set();
    const baris = R.vars.map((v, j) => {
      const b = state.bahan.find(x => x.id === v.id), f = R.m[j];
      if (v.cara === 'total') {
        if (sudah.has(v.id)) return null; sudah.add(v.id);
        const t = b.total, u = SATUAN_LABEL({ ...totalInput(), ...t }), dp = t.satuan === 'pcs' ? 0 : 2, ff = v.lama ? v.baru / v.lama : 1;
        const rs = v.rasioBaru != null && v.rasioBaru !== v.rasioLama ? `<br><small>kecil ${v.rasioLama}% → <b>${v.rasioBaru}%</b> besar</small>` : '';
        return { j, nama: v.nama, ket: 'total diolah', lama: `${fmt(v.lama, dp)} ${u}`, baru: `${fmt(v.baru, dp)} ${u}${rs}`, f: ff, beda: Math.abs(ff - 1) > 0.02 || !!rs };
      }
      const lama = num(b[v.cara].nilai);
      return { j, nama: v.nama, ket: `per porsi ${v.cara}`, lama: `${fmt(lama, 0)} g`, baru: `${fmt(v.baru, 0)} g`, f, beda: Math.abs(f - 1) > 0.02 };
    }).filter(Boolean);
    const d = dlgPintar(`<h2>⚖ Seimbangkan gizi</h2>
      <p class="hint" style="margin:0">Usulan pengubahan takaran agar gizi per porsi mendekati tengah target AKG. Perubahan dibatasi 40%–180% dari takaran sekarang; bumbu tidak diubah. Centang bahan yang mau diubah.</p>
      <div class="imp-preview">${tabelGizi('besar')}${tabelGizi('kecil')}
      <table class="imp-table"><thead><tr><th></th><th>Bahan</th><th>Takaran</th><th class="r">Sekarang</th><th class="r">Usulan</th><th class="r">Ubah</th></tr></thead><tbody>${baris.map(x => `<tr><td><input type="checkbox" data-j="${x.j}" ${x.beda ? 'checked' : ''}></td><td><b>${esc(x.nama)}</b></td><td>${x.ket}</td><td class="r">${x.lama}</td><td class="r"><b>${x.baru}</b></td><td class="r ${x.f > 1.02 ? 'up' : x.f < 0.98 ? 'down' : ''}">${x.f > 1 ? '+' : ''}${fmt((x.f - 1) * 100, 0)}%</td></tr>`).join('')}</tbody></table></div>
      <p class="mini-note">Usulan hitungan rumus, bukan keputusan akhir. Ahli gizi tetap memeriksa kepantasan porsi, selera, dan ketersediaan bahan.</p>
      <div class="imp-actions"><button class="btn ghost" data-tutup type="button">Batal</button><button class="btn primary" id="sgPakai" type="button">Terapkan yang dicentang</button></div>`);
    d.querySelector('#sgPakai').addEventListener('click', () => {
      simpanUndo('seimbangkan gizi');
      let n = 0;
      d.querySelectorAll('input[data-j]:checked').forEach(cb => {
        const j = +cb.dataset.j, v = R.vars[j], f = R.m[j], b = state.bahan.find(x => x.id === v.id); if (!b) return;
        if (v.cara === 'total') { b.total.nilai = String(v.baru).replace('.', ','); if (v.rasioBaru != null) b.total.rasio = String(v.rasioBaru); }
        else b[v.cara].nilai = String(v.baru);
        n++;
      });
      tutupDlg(d); renderBahan(); update(); save();
      toast(n ? `${n} takaran disesuaikan. Tekan “↶ Urungkan” bila ingin kembali.` : 'Tidak ada yang diubah.');
    });
  }

  /* ---------- saran takaran per kartu bahan ---------- */
  const sigTakaran = b => JSON.stringify(b.cara === 'total' ? ['t', b.total && b.total.nilai, b.total && b.total.rasio, b.total && b.total.satuan] : ['p', b.besar && b.besar.nilai, b.kecil && b.kecil.nilai]);
  function saranBahan(r, c) {
    const b = state.bahan.find(x => x.id === r.id);
    if (!b || !r.nama || !r.tkpi) return null;
    // saran yang sudah dipakai tidak dihitung ulang sampai takarannya diubah manual
    if (b.saranSig && b.saranSig === sigTakaran(b)) return { teks: '✓ Takaran sudah disesuaikan dengan saran', ok: true };
    const k = kelPangan(r.tkpi, r.nama);
    if (!k || isMinyakGoreng(r.tkpi)) return null;
    const total = b.cara === 'total';
    const terisi = total ? num(b.total && b.total.nilai) > 0 : ['besar', 'kecil'].some(g => num(b[g] && b[g].nilai) > 0);
    if (!terisi) {
      // belum ada takaran: pakai standar porsi Juknis kelompok pangannya, dibagi rata bila ada beberapa bahan sekelompok
      const n = c.rows.filter(x => x.nama && x.tkpi && kelPangan(x.tkpi, x.nama) === k).length || 1;
      const gr = {};
      ['besar', 'kecil'].forEach((g, gi) => {
        const st = (c.standar[g] || []).find(e => e.k === k);
        const v = st && st.std > 0 ? st.std * spGram(k, r.tkpi, r.nama) : GRAM_CADANGAN[k][gi];
        gr[g] = Math.max(1, Math.round(v / n));
      });
      if (total) {
        const t = { ...totalInput(), ...(b.total || {}) };
        if (t.satuan !== 'kg') return { teks: `Saran gramasi bersih: besar <b>${gr.besar} g</b> · kecil <b>${gr.kecil} g</b> per porsi`, sumber: 'standar Juknis' };
        const bdd = (r.tkpi.bdd || 100) / 100, buf = 1 + (num(t.buffer) || 0) / 100;
        const kg = Math.round((gr.besar * c.pm.besar + gr.kecil * c.pm.kecil) / bdd * buf / 10) / 100;
        const rasio = Math.round(gr.kecil / gr.besar * 100);
        return { teks: `Saran: total <b>${fmt(kg, 2)} kg</b> · kecil <b>${rasio}%</b> besar <small>(besar ${gr.besar} g, kecil ${gr.kecil} g bersih/porsi)</small>`, sumber: 'standar Juknis',
          pakai: () => { b.total = { ...t, nilai: String(kg).replace('.', ','), rasio: String(rasio) }; } };
      }
      return { teks: `Saran: besar <b>${gr.besar} g</b> · kecil <b>${gr.kecil} g</b> bersih/porsi`, sumber: 'standar Juknis',
        pakai: () => { b.besar = { ...porsiInput('gram', ''), ...b.besar, mode: 'gram', nilai: String(gr.besar) }; b.kecil = { ...porsiInput('gram', ''), ...b.kecil, mode: 'gram', nilai: String(gr.kecil) }; } };
    }
    // sudah ada takaran: sesuaikan bahan ini saja, tapi hanya bila semua bahan menu sudah terisi
    const isi = x => { const bb = state.bahan.find(y => y.id === x.id); if (!bb) return true; return bb.cara === 'total' ? num(bb.total && bb.total.nilai) > 0 : ['besar', 'kecil'].some(g => num(bb[g] && bb[g].nilai) > 0); };
    const belum = c.rows.filter(x => x.nama && x.tkpi && kelPangan(x.tkpi, x.nama) && !isi(x)).length;
    if (belum) return { teks: `Saran penyesuaian muncul setelah ${belum} bahan lain diisi takarannya`, ok: true, info: true };
    if (!c._seimbang) c._seimbang = hitungSeimbang(c, null, true) || { vars: [] };
    const R = { vars: c._seimbang.vars.filter(v => v.id === r.id) };
    if (!R.vars.length) return null;
    const v0 = R.vars[0];
    if (v0.cara === 'total') {
      const beda = Math.abs(v0.baru / (v0.lama || 1) - 1) > 0.03 || (v0.rasioBaru != null && Math.abs(v0.rasioBaru - (v0.rasioLama || 0)) > 3);
      if (!beda) return { teks: '✓ Takaran bahan ini sudah pas dengan target gizi', ok: true };
      const u = SATUAN_LABEL({ ...totalInput(), ...b.total }), dp = b.total.satuan === 'pcs' ? 0 : 2;
      return { teks: `Saran: total <b>${fmt(v0.baru, dp)} ${u}</b>${v0.rasioBaru != null ? ` · kecil <b>${v0.rasioBaru}%</b> besar` : ''} <small>(sekarang ${fmt(v0.lama, dp)} ${u}${v0.rasioLama != null ? `, ${v0.rasioLama}%` : ''})</small>`, sumber: 'seimbang gizi',
        pakai: () => { b.total.nilai = String(v0.baru).replace('.', ','); if (v0.rasioBaru != null) b.total.rasio = String(v0.rasioBaru); } };
    }
    const ubah = R.vars.filter(v => Math.abs(v.baru / (num(b[v.cara].nilai) || 1) - 1) > 0.03);
    if (!ubah.length) return { teks: '✓ Takaran bahan ini sudah pas dengan target gizi', ok: true };
    return { teks: 'Saran: ' + R.vars.map(v => `${v.cara} <b>${v.baru} g</b> <small>(sekarang ${num(b[v.cara].nilai)} g)</small>`).join(' · '), sumber: 'seimbang gizi',
      pakai: () => { R.vars.forEach(v => { b[v.cara].nilai = String(v.baru); }); } };
  }
  let saranT = 0;
  function renderSaran(c) {
    clearTimeout(saranT);
    saranT = setTimeout(() => {
      c.rows.forEach(r => {
        const card = document.querySelector(`.bahan[data-id="${r.id}"]`); if (!card) return;
        let el = card.querySelector('.saran');
        if (!el) { el = document.createElement('div'); el.className = 'saran'; const meta = card.querySelector('[data-meta]'); meta.after(el); }
        if (document.activeElement && card.contains(document.activeElement) && document.activeElement.matches('input[data-f="nama"]')) return;
        let S = null; try { S = saranBahan(r, c); } catch (e) { S = null; }
        if (!S) { el.hidden = true; el.innerHTML = ''; return; }
        el.hidden = false; el.classList.toggle('ok', !!S.ok && !S.info); el.classList.toggle('info', !!S.info);
        el.innerHTML = `<span>${S.teks}</span>${S.pakai ? ` <button type="button" class="saran-pakai" title="Isi takaran dengan saran ini (${S.sumber})">Pakai</button>` : ''}`;
        const btn = el.querySelector('.saran-pakai');
        if (btn) btn.addEventListener('click', () => { simpanUndo('saran ' + r.nama); const bb = state.bahan.find(x => x.id === r.id); const prev = bb ? JSON.stringify({ cara: bb.cara, total: bb.total, besar: bb.besar, kecil: bb.kecil }) : null; const modeLama = bb ? [bb.cara, bb.besar && bb.besar.mode, bb.kecil && bb.kecil.mode].join() : ''; S.pakai(); if (bb) bb.saranSig = sigTakaran(bb);
          // isi kotak di kartu ini saja (tanpa menggambar ulang semua kartu) supaya layar tidak berkedip
          if (bb && modeLama === [bb.cara, bb.besar && bb.besar.mode, bb.kecil && bb.kecil.mode].join()) {
            const set = (sel, v) => { const e = card.querySelector(sel); if (e && v != null) e.value = v; };
            if (bb.cara === 'total') { set('[data-t="nilai"]', bb.total.nilai); set('[data-t="rasio"]', bb.total.rasio); }
            else ['besar', 'kecil'].forEach(g => set(`.porsi[data-g="${g}"] [data-f="nilai"]`, bb[g].nilai));
            el.className = 'saran ok'; el.innerHTML = '<span>✓ Takaran sudah disesuaikan dengan saran</span>';
          } else renderBahan();
          update(); save(); toast(`Takaran ${r.nama} diisi dari saran.`); });
      });
    }, 350);
  }

  /* ---------- identitas pengisi wajib: nama penyusun + tanda tangan ---------- */
  function cekWajib() {
    const t = (state.dok.ttd || [])[0] || {};
    const ok = !!String(state.identitas.pic || '').trim() && !!t.sig;
    document.body.classList.toggle('wajib-belum', !ok);
    const n = $('#wajibNote'); if (n) n.hidden = ok;
    return ok;
  }
  function bindSig() {
    const cv = $('#sigPad'); if (!cv) return;
    const ctx = cv.getContext('2d');
    const t0 = () => { if (!state.dok.ttd[0]) state.dok.ttd[0] = { judul: 'Disusun oleh,', jabatan: '', nama: '' }; return state.dok.ttd[0]; };
    const gambarUlang = () => {
      ctx.clearRect(0, 0, cv.width, cv.height);
      const sig = (state.dok.ttd[0] || {}).sig;
      if (sig) { const im = new Image(); im.onload = () => ctx.drawImage(im, 0, 0, cv.width, cv.height); im.src = sig; }
      cv.classList.toggle('ada', !!sig);
    };
    let drawing = false, moved = false;
    const pos = e => { const r = cv.getBoundingClientRect(); return [(e.clientX - r.left) * cv.width / r.width, (e.clientY - r.top) * cv.height / r.height]; };
    cv.addEventListener('pointerdown', e => { drawing = true; moved = false; cv.setPointerCapture(e.pointerId); const [x, y] = pos(e); ctx.lineWidth = 2.6; ctx.lineCap = 'round'; ctx.lineJoin = 'round'; ctx.strokeStyle = '#14213d'; ctx.beginPath(); ctx.moveTo(x, y); e.preventDefault(); });
    cv.addEventListener('pointermove', e => { if (!drawing) return; const [x, y] = pos(e); ctx.lineTo(x, y); ctx.stroke(); moved = true; e.preventDefault(); });
    const selesai = () => { if (!drawing) return; drawing = false; if (moved) { t0().sig = cv.toDataURL('image/png'); cv.classList.add('ada'); save(); cekWajib(); } };
    cv.addEventListener('pointerup', selesai); cv.addEventListener('pointercancel', selesai); cv.addEventListener('pointerleave', selesai);
    $('#sigClear').addEventListener('click', () => { delete t0().sig; gambarUlang(); save(); cekWajib(); });
    const sf = $('#sigFile');
    if (sf) sf.addEventListener('change', () => {
      const file = sf.files && sf.files[0]; sf.value = ''; if (!file) return;
      const rd = new FileReader();
      rd.onload = () => { const im = new Image(); im.onload = () => {
        ctx.clearRect(0, 0, cv.width, cv.height); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height);
        const sc = Math.min(cv.width / im.width, cv.height / im.height), w = im.width * sc, h = im.height * sc;
        ctx.drawImage(im, (cv.width - w) / 2, (cv.height - h) / 2, w, h);
        t0().sig = cv.toDataURL('image/png'); cv.classList.add('ada'); save(); cekWajib(); toast('Tanda tangan diambil dari galeri.');
      }; im.onerror = () => toast('Gambar tidak bisa dibaca. Coba foto lain (JPG/PNG).'); im.src = rd.result; };
      rd.readAsDataURL(file);
    });
    gambarUlang();
    cv.style.touchAction = 'none';
  }
  function bindPintar() {
    const a = $('#btnDariMenu'), b = $('#btnSeimbang'), u = $('#btnUndoPintar');
    if (a) a.addEventListener('click', bukaBahanDariMenu);
    if (b) b.addEventListener('click', bukaSeimbang);
    if (u) u.addEventListener('click', () => {
      if (!undoBahan) return;
      state.bahan = JSON.parse(undoBahan); undoBahan = null; u.hidden = true;
      renderBahan(); update(); save(); toast('Perubahan terakhir diurungkan.');
    });
  }
  function renderMpmInfo(pilih) {
    const box = $('#mpmInfo'); if (!box) return;
    if (pilih) {
      const H = pilih.hari.filter(h => h.tanggal), td = todayIso();
      box.innerHTML = `<div class="mpm-box"><b>PDF mingguan MPM — pilih hari menu ini:</b><div class="mpm-days">${H.map(h => `<button type="button" class="btn ${h.tanggal === td ? 'primary' : 'secondary'}" data-mpmh="${pilih.hari.indexOf(h)}">${esc(h.hari)} ${esc(h.tanggal.slice(8))}/${esc(h.tanggal.slice(5, 7))}${h.tanggal === td ? ' (hari ini)' : ''} · ${fmt(h.total, 0)}</button>`).join('')}<button type="button" class="btn ghost" data-mpmx>Batal</button></div></div>`;
      box.querySelectorAll('[data-mpmh]').forEach(b => b.addEventListener('click', () => terapkanMpm(pilih, pilih.hari[+b.dataset.mpmh])));
      box.querySelector('[data-mpmx]').addEventListener('click', () => { box.innerHTML = ''; });
      return;
    }
    const M = state.mpm;
    if (!M) { box.innerHTML = ''; return; }
    const tgl = M.tanggal ? tanggalPanjang(M.tanggal) : '';
    box.innerHTML = `<details class="mpm-box"><summary>✓ Dari PDF MPM Kesambi · ${esc(M.hari || '')} ${esc(tgl)} · ${fmt(M.total, 0)} PM (kecil ${fmt(M.kecil, 0)}, besar ${fmt(M.besar, 0)}) · ${M.rinci.length} sekolah/pos</summary>
      <table class="mpm-tab"><thead><tr><th>Kelompok sasaran</th><th>Porsi</th><th class="num">Jumlah</th><th>Rincian per sekolah/pos</th></tr></thead><tbody>${M.grup.map(g => `<tr><td>${esc(g.nama)}</td><td>${esc(g.porsi)}</td><td class="num">${fmt(g.jumlah, 0)}</td><td class="mpm-sek">${esc(g.sek.join(' · '))}</td></tr>`).join('')}</tbody></table>
      <p class="hint">PDF dibuat ${esc(new Date(M.dibuat).toLocaleString('id-ID'))}. Kalau jumlah di tabel diubah manual, data ini tidak lagi sama dengan MPM.</p></details>`;
  }
  function bindMpm() {
    const inp = $('#mpmFile'); if (!inp) return;
    inp.addEventListener('change', async () => {
      const f = inp.files[0]; inp.value = ''; if (!f) return;
      try {
        const P = bacaPaketMpm(await f.arrayBuffer());
        if (!P) { toast('PDF ini tidak berisi data MPM. Unduh PDF harian/mingguan dari aplikasi MPM Kesambi versi terbaru.'); return; }
        if (P.format !== 'MPM-KESAMBI') { toast('PDF ini bukan dari MPM Kesambi.'); return; }
        if (+P.versi > 2) { toast('PDF MPM versi lebih baru — perbarui TakarGizi.'); return; }
        const H = (P.hari || []).filter(h => h.tanggal);
        if (!H.length) { toast('PDF berisi tab DATA BASE saja. Unduh PDF harian/mingguan.'); return; }
        if (H.length === 1) terapkanMpm(P, H[0]); else renderMpmInfo(P);
      } catch (e) { toast('Gagal membaca PDF: ' + e.message); }
    });
    renderMpmInfo();
  }

  function bindPmSaved() {
    const form = $('#pmSaveForm'), name = $('#pmSaveName');
    $('#btnPmSave').addEventListener('click', () => {
      if (!state.sasaran.some(s => num(s.jumlah) > 0)) { toast('Isi dulu jumlah penerima manfaat, lalu simpan.'); return; }
      const sets = pmSets(), now = pmSig(state.sasaran), same = sets.find(p => pmSig(p.sasaran) === now);
      if (same) { toast(`Data ini sudah tersimpan dengan nama "${same.nama}".`); return; }
      form.hidden = false; name.value = sets.length ? '' : 'Data PM utama'; name.focus(); name.select();
    });
    $('#pmSaveCancel').addEventListener('click', () => { form.hidden = true; });
    form.addEventListener('submit', e => {
      e.preventDefault();
      const nm = name.value.trim(); if (!nm) { name.focus(); return; }
      const sets = pmSets(), item = { nama: nm, at: Date.now(), sasaran: state.sasaran.map(pmPick).filter(x => x.nama || x.jumlah) };
      const i = sets.findIndex(p => p.nama.toLowerCase() === nm.toLowerCase());
      if (i >= 0) sets[i] = item; else sets.push(item);
      if (!pmSetsSave(sets)) { toast('Gagal menyimpan: penyimpanan perangkat penuh atau diblokir.'); return; }
      form.hidden = true; renderPmSaved();
      toast(i >= 0 ? `Data PM "${nm}" diperbarui.` : `Data PM "${nm}" tersimpan. Pilih kapan saja untuk dipakai lagi.`);
    });
  }

  /* ---------- render: bahan ---------- */
  const ICON_X = '<svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true"><path d="M4 4l8 8M12 4l-8 8" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>';

  function porsiBlock(b, g) {
    const p = b[g];
    const mode = MODES.find(m => m.v === p.mode) || MODES[0];
    return `
      <div class="porsi" data-g="${g}">
        <h3>${PORSI[g]} <small data-pm></small><small class="pp-note">* = per porsi</small></h3>
        <div class="porsi-inputs">
          <label class="field full"><span>Dasar hitung</span>
            <select data-f="mode">${MODES.map(m => `<option value="${m.v}"${m.v === p.mode ? ' selected' : ''}>${m.label}${m.label.includes('(' + m.unit + ')') ? '' : ` (${m.unit})`}</option>`).join('')}</select></label>
          <label class="field"><span>Nilai</span>
            <span class="unit-wrap"><input type="text" inputmode="decimal" class="num" data-f="nilai" value="${esc(p.nilai)}" placeholder="0"><span class="unit" data-unit>${mode.unit}</span></span></label>
          <label class="field"><span>Buffer</span>
            <span class="unit-wrap"><input type="text" inputmode="decimal" class="num" data-f="buffer" value="${esc(p.buffer)}" placeholder="0"><span class="unit">%</span></span></label>
          <label class="field full" data-pcswrap ${mode.needPcs ? '' : 'hidden'}><span>Berat bersih per pcs</span>
            <span class="unit-wrap"><input type="text" inputmode="decimal" class="num" data-f="pcs" value="${esc(p.pcs)}" placeholder="0"><span class="unit">g</span></span></label>
        </div>
        <dl class="porsi-out" data-out></dl>
      </div>`;
  }

  function totalInputsHtml(b) {
    const t = { ...totalInput(), ...(b.total || {}) };
    return `<div class="total-inputs">
            <label class="field t-nilai"><span>Total diolah (besar + kecil)</span>
              <span class="unit-wrap"><input type="text" inputmode="decimal" class="num" data-t="nilai" value="${esc(t.nilai)}" placeholder="0" style="padding-right:${Math.min(10, 1.6 + SATUAN_LABEL(t).length * 0.55)}em"><span class="unit" data-tunit>${esc(SATUAN_LABEL(t))}</span></span></label>
            <label class="field"><span>Satuan</span>
              <select data-t="satuan">${[['kg', 'kg'], ['liter', 'liter'], ['pcs', 'pcs / butir'], ['lain', 'dus / karung / lain']].map(([v, l]) => `<option value="${v}"${t.satuan === v ? ' selected' : ''}>${l}</option>`).join('')}</select></label>
            <label class="field"><span>Buffer</span>
              <span class="unit-wrap"><input type="text" inputmode="decimal" class="num" data-t="buffer" value="${esc(t.buffer)}" placeholder="0"><span class="unit">%</span></span></label>
            <label class="field" data-tshow="pcs" ${t.satuan === 'pcs' ? '' : 'hidden'}><span>Berat 1 pcs</span>
              <span class="unit-wrap"><input type="text" inputmode="decimal" class="num" data-t="pcs" value="${esc(t.pcs)}" placeholder="0"><span class="unit">g</span></span></label>
            <label class="field" data-tshow="liter" ${t.satuan === 'liter' ? '' : 'hidden'}><span>Berat 1 liter</span>
              <span class="unit-wrap"><input type="text" inputmode="decimal" class="num" data-t="kgl" value="${esc(t.kgl || '')}" placeholder="auto ${fmt(kgPerLiter(b.nama), 2)}"><span class="unit">kg</span></span></label>
            <label class="field" data-tshow="lain" ${t.satuan === 'lain' ? '' : 'hidden'}><span>Nama satuan</span>
              <input type="text" data-t="label" value="${esc(t.label)}" placeholder="Dus"></label>
            <label class="field" data-tshow="lain" ${t.satuan === 'lain' ? '' : 'hidden'}><span>Berat 1 satuan</span>
              <span class="unit-wrap"><input type="text" inputmode="decimal" class="num" data-t="konv" value="${esc(t.konv)}" placeholder="0"><span class="unit">kg</span></span></label>
            <label class="field"><span>Kecil = … % besar</span>
              <span class="unit-wrap"><input type="text" inputmode="decimal" class="num" data-t="rasio" value="${esc(t.rasio)}" placeholder=""><span class="unit">%</span></span></label>
          </div>`;
  }

  function renderBahan() {
    const list = $('#bahanList');
    list.innerHTML = state.bahan.map(b => `
      <article class="bahan" data-id="${b.id}">
        <div class="bahan-top">
          <span class="bahan-idx" aria-hidden="true"></span>
          <div class="combo">
            <input type="text" data-f="nama" value="${esc(b.nama)}" placeholder="Cari bahan, misalnya: beras, telur, bayam"
              role="combobox" aria-expanded="false" aria-autocomplete="list" aria-label="Bahan pangan" autocomplete="off">
            <ul class="combo-list" role="listbox" hidden></ul>
            <div class="combo-meta" data-meta></div>
          </div>
          <button type="button" class="icon-btn" data-del aria-label="Hapus bahan">${ICON_X}</button>
        </div>
        <div class="cara" role="group" aria-label="Cara mengisi takaran">
          <button type="button" data-cara="porsi" aria-pressed="${b.cara !== 'total'}">Isi per porsi</button>
          <button type="button" data-cara="total" aria-pressed="${b.cara === 'total'}">Isi total bahan</button>
        </div>
        <div class="total-panel" ${b.cara === 'total' ? '' : 'hidden'}>
${totalInputsHtml(b)}
          <p class="total-info" data-tinfo></p>
        </div>
        <div class="serap" data-serap hidden>
          <label class="imp-check"><input type="checkbox" data-s="aktif" ${(b.serap || {}).aktif === false ? '' : 'checked'}> Minyak goreng: nilai gizi dihitung dari minyak yang terserap</label>
          <label class="field"><span>Porsi besar</span><span class="unit-wrap"><input type="text" inputmode="decimal" class="num" data-s="besar" value="${esc((b.serap || {}).besar ?? '5')}"><span class="unit">g</span></span></label>
          <label class="field"><span>Porsi kecil</span><span class="unit-wrap"><input type="text" inputmode="decimal" class="num" data-s="kecil" value="${esc((b.serap || {}).kecil ?? '5')}"><span class="unit">g</span></span></label>
        </div>
        <div class="porsi-pair">${porsiBlock(b, 'besar')}${porsiBlock(b, 'kecil')}</div>
      </article>`).join('');

    list.querySelectorAll('.bahan').forEach(card => {
      const b = state.bahan.find(x => x.id === card.dataset.id);
      setupCombo(card, b);
      card.classList.toggle('cara-total', b.cara === 'total');
      card.querySelectorAll('[data-cara]').forEach(btn => btn.addEventListener('click', () => {
        b.cara = btn.dataset.cara;
        if (b.cara === 'total' && !b.total) b.total = totalInput();
        card.querySelectorAll('[data-cara]').forEach(x => x.setAttribute('aria-pressed', String(x === btn)));
        card.querySelector('.total-panel').hidden = b.cara !== 'total';
        card.classList.toggle('cara-total', b.cara === 'total');
        update(); save();
        if (b.cara === 'total') card.querySelector('[data-t="nilai"]').focus();
      }));
      card.querySelectorAll('[data-t]').forEach(el => el.addEventListener(el.tagName === 'SELECT' ? 'change' : 'input', () => {
        b.total = { ...totalInput(), ...(b.total || {}) };
        b.total[el.dataset.t] = el.value;
        if (el.dataset.t === 'satuan') card.querySelectorAll('[data-tshow]').forEach(f => { f.hidden = f.dataset.tshow !== el.value; });
        if (el.dataset.t === 'satuan' || el.dataset.t === 'label') { card.querySelector('[data-tunit]').textContent = SATUAN_LABEL(b.total); padUnit(card.querySelector('[data-t="nilai"]'), SATUAN_LABEL(b.total)); }
        update(); save();
      }));
      card.querySelector('[data-del]').addEventListener('click', () => {
        state.bahan = state.bahan.filter(x => x !== b); renderBahan(); update(); save();
      });
      card.querySelectorAll('[data-s]').forEach(el => el.addEventListener(el.type === 'checkbox' ? 'change' : 'input', () => {
        b.serap = { aktif: true, besar: '5', kecil: '5', ...(b.serap || {}) };
        b.serap[el.dataset.s] = el.type === 'checkbox' ? el.checked : el.value;
        update(); save();
      }));
      card.querySelectorAll('.porsi').forEach(block => {
        const g = block.dataset.g;
        block.querySelectorAll('[data-f]').forEach(el => {
          const ev = el.tagName === 'SELECT' ? 'change' : 'input';
          el.addEventListener(ev, () => {
            b[g][el.dataset.f] = el.value;
            if (el.dataset.f === 'mode') {
              const m = MODES.find(x => x.v === el.value);
              block.querySelector('[data-unit]').textContent = m.unit;
              block.querySelector('[data-pcswrap]').hidden = !m.needPcs;
            }
            update(); save();
          });
        });
      });
    });
  }

  /* ---------- tempel daftar belanja chef ---------- */
  // Nama sehari-hari di dapur → nama TKPI (yang pertama ada di referensi dipakai)
  const KAMUS_CHEF = [
    [/^beras( putih| medium| premium)?$/, ['BERAS', 'BERAS GILING, MENTAH']],
    [/^ayam\b/, ['AYAM, DAGING, SEGAR']],
    [/^(kol|kubis)( putih)?$/, ['DAUN KUBIS, SEGAR', 'KUBIS, SEGAR']],
    [/^gula( pasir| putih)?$/, ['GULA PUTIH', 'GULA PASIR']],
    [/^sawi hijau$/, ['SAWI, SEGAR']],
    [/^sawi putih$/, ['SAWI PUTIH/ PECAI, SEGAR']],
    [/^tomat (ijo|hijau)$/, ['TOMAT MUDA, SEGAR']],
    [/^tomat( merah)?$/, ['TOMAT MERAH, SEGAR']],
    [/^(cabe|cabai) rawit|^rawit\b/, ['CABAI RAWIT, SEGAR']],
    [/^(cabe|cabai) (ijo|hijau)/, ['CABAI HIJAU, SEGAR']],
    [/^(cabe|cabai)( merah)?( keriting| besar| tw)?$/, ['CABAI MERAH, SEGAR']],
    [/^minyak( goreng| sawit)?$/, ['MINYAK KELAPA SAWIT']],
    [/^tahu( pong| putih| kuning| cina)?$/, ['TAHU, MENTAH', 'TAHU']],
    [/^(telur|telor)( ayam)?( ras)?$/, ['TELUR AYAM RAS, SEGAR', 'TELUR AYAM, SEGAR']],
    [/^bawang merah\b/, ['BAWANG MERAH, SEGAR']],
    [/^bawang putih\b/, ['BAWANG PUTIH, SEGAR']],
  ];
  function searchTkpi(q) {
    const words = q.toUpperCase().split(/[\s,]+/).filter(Boolean);
    if (!words.length) return [];
    // cocokkan per kata utuh (supaya "KOL" tidak kena "JENGKOL")
    const res = TKPI.filter(t => { const ws = t.key.split(/[^A-Z0-9]+/); return words.every(w => ws.includes(w)); });
    const q0 = words.join(' ');
    const segar = t => /SEGAR|MENTAH/.test(t.key) ? 0 : 1;
    res.sort((a, z) => (z.key.startsWith(q0) - a.key.startsWith(q0)) || (segar(a) - segar(z)) || a.key.length - z.key.length);
    return res;
  }
  function matchChef(nama) {
    const q = nama.toLowerCase().replace(/[^a-z0-9\s]/g, ' ').replace(/\b(kupas|segar|fresh|parking|potong|fillet|filet)\b/g, ' ').replace(/\s+/g, ' ').trim();
    const exact = findTkpi(nama);
    if (exact) return { t: exact, pasti: true };
    const k = KAMUS_CHEF.find(([re]) => re.test(q));
    if (k) { const t = k[1].map(findTkpi).find(Boolean); if (t) return { t, pasti: true }; }
    const words = q.split(' ').filter(Boolean);
    for (let n = words.length; n > 0; n--) {
      const hit = searchTkpi(words.slice(0, n).join(' '))[0];
      if (hit) return { t: hit, pasti: n === words.length };
    }
    return { t: null, pasti: false };
  }
  function satuanChef(u, qty) {
    const s = String(u || '').trim().toLowerCase().replace(/\.$/, '');
    if (!s || /^(kg|kilo|kilogram)$/.test(s)) return { satuan: 'kg', nilai: qty };
    if (/^(g|gr|gram)$/.test(s)) return { satuan: 'kg', nilai: qty / 1000 };
    if (/^(ons)$/.test(s)) return { satuan: 'kg', nilai: qty / 10 };
    if (/^(pcs|pc|buah|butir|biji|bj|ekor|potong|ptg|porsi|bh)$/.test(s)) return { satuan: 'pcs', nilai: qty };
    if (/^(l|lt|ltr|liter|litre)$/.test(s)) return { satuan: 'liter', nilai: qty };
    if (/^(ml|mili|mililiter)$/.test(s)) return { satuan: 'liter', nilai: qty / 1000 };
    return { satuan: 'lain', nilai: qty, label: s.charAt(0).toUpperCase() + s.slice(1) };
  }
  function parseChefList(text) {
    const out = [];
    text.split(/\r?\n/).forEach(line => {
      if (!line.trim()) return;
      const cells = (line.includes('\t') ? line.split('\t') : line.split(/\s{2,}|;|\|/)).map(x => x.trim());
      let qi = -1;
      for (let i = 1; i < cells.length; i++) {
        if (/^rp/i.test(cells[i])) continue;
        if (!Number.isNaN(num(cells[i])) && cells.slice(0, i).some(c => /[a-z]/i.test(c))) { qi = i; break; }
      }
      if (qi < 0) {
        // satu kolom: "Beras 175 kg"
        const m = line.trim().match(/^(?:\d+[.)]?\s+)?(.*?[a-z].*?)\s+([\d.,]+)\s*([a-z]+)?\s*$/i);
        if (!m) return;
        out.push({ nama: m[1].trim(), qty: num(m[2]), unit: m[3] || '' });
        return;
      }
      const nama = cells.slice(0, qi).reverse().find(c => /[a-z]/i.test(c) && Number.isNaN(num(c)));
      if (!nama) return;
      out.push({ nama, qty: num(cells[qi]), unit: cells[qi + 1] && Number.isNaN(num(cells[qi + 1])) && !/^rp/i.test(cells[qi + 1]) ? cells[qi + 1] : '' });
    });
    return out.filter(x => x.qty > 0);
  }
  let importRows = [];
  function openImport() {
    const d = $('#importDlg');
    $('#importText').value = '';
    $('#importPreview').innerHTML = '';
    $('#importApply').disabled = true;
    importRows = [];
    if (d.showModal) d.showModal(); else d.setAttribute('open', '');
    $('#importText').focus();
  }
  function previewImport() {
    importRows = parseChefList($('#importText').value).map(x => {
      const m = matchChef(x.nama);
      return { ...x, ...satuanChef(x.unit, x.qty), tkpi: m.t, pasti: m.pasti };
    });
    $('#importApply').disabled = !importRows.length;
    $('#importPreview').innerHTML = importRows.length ? `<table class="imp-table"><thead><tr><th>Nama di daftar</th><th>Jumlah</th><th>Dicocokkan ke TKPI</th></tr></thead><tbody>${importRows.map(x => `
      <tr><td>${esc(x.nama)}</td><td class="r">${fmt(x.qty, 2)} ${esc(x.unit || 'kg')}</td>
      <td>${x.tkpi ? `${esc(x.tkpi.nama)}${x.pasti ? '' : ' <span class="warn">cek lagi</span>'}` : '<span class="warn">tidak ketemu, pilih manual</span>'}</td></tr>`).join('')}</tbody></table>
      <p class="hint" style="margin:8px 0 0">${importRows.length} bahan terbaca. Bahan bertanda "cek lagi" bisa diganti nanti lewat kolom nama bahan.</p>`
      : '<p class="hint" style="margin:0">Belum ada baris yang terbaca. Pastikan tiap baris berisi nama bahan, kuantitas, dan satuan.</p>';
  }
  function applyImport() {
    if (!importRows.length) return;
    const ganti = $('#importReplace').checked;
    const baru = importRows.map(x => ({
      id: uid(), nama: x.tkpi ? x.tkpi.nama : x.nama, namaChef: x.nama, cara: 'total',
      total: { ...totalInput(), nilai: String(x.nilai).replace('.', ','), satuan: x.satuan, label: x.label || '', buffer: String(bufferSE(x.tkpi, x.tkpi ? x.tkpi.nama : x.nama)).replace('.', ',') },
      besar: porsiInput('gram', ''), kecil: porsiInput('gram', ''),
    }));
    state.bahan = ganti ? baru : state.bahan.filter(b => b.nama || b.cara === 'total').concat(baru);
    const d = $('#importDlg'); if (d.close) d.close(); else d.removeAttribute('open');
    renderBahan(); update(); save();
    const perlu = importRows.filter(x => x.satuan !== 'kg').length;
    toast(`${baru.length} bahan dimasukkan.${perlu ? ` ${perlu} bahan ber-satuan pcs/dus perlu diisi beratnya.` : ''}`);
  }

  function setupCombo(card, b) {
    const input = card.querySelector('[data-f="nama"]');
    const list = card.querySelector('.combo-list');
    let items = [], active = -1;
    const close = () => { list.hidden = true; input.setAttribute('aria-expanded', 'false'); active = -1; };
    function search(q) {
      const words = q.toUpperCase().split(/\s+/).filter(Boolean);
      if (!words.length) return [];
      const res = [];
      for (const t of TKPI) {
        if (words.every(w => t.key.includes(w))) {
          res.push(t);
          if (res.length > 60) break;
        }
      }
      const q0 = words.join(' ');
      res.sort((a, z) => (z.key.startsWith(q0) - a.key.startsWith(q0)) || a.key.length - z.key.length);
      return res.slice(0, 12);
    }
    function open() {
      items = search(input.value);
      active = items.length ? 0 : -1;
      list.innerHTML = items.length
        ? items.map((t, i) => `<li role="option" id="${b.id}-o${i}" aria-selected="${i === active}" data-i="${i}"><span>${esc(t.nama)}</span><small>${t.asal === 'Tambahan' ? 'Tambahan' : esc(t.kode)} · BDD ${fmt(t.bdd || 100, 0)}%</small></li>`).join('')
        : `<li class="empty">Tidak ada di TKPI. Bahan tetap bisa dipakai, tapi nilai gizinya dihitung 0.</li>`;
      list.hidden = !input.value.trim();
      input.setAttribute('aria-expanded', String(!list.hidden));
    }
    function choose(i) {
      const t = items[i]; if (!t) return;
      input.value = t.nama; b.nama = t.nama;
      const bs = String(bufferSE(t, t.nama)).replace('.', ',');
      b.total = { ...totalInput(), ...(b.total || {}), buffer: bs };
      ['besar', 'kecil'].forEach(g => { b[g] = { ...porsiInput('gram', ''), ...(b[g] || {}), buffer: bs }; });
      card.querySelectorAll('[data-t="buffer"], .porsi [data-f="buffer"]').forEach(el => { el.value = bs; });
      close(); update(); save();
    }
    function highlight() {
      list.querySelectorAll('li[data-i]').forEach(li => li.setAttribute('aria-selected', String(+li.dataset.i === active)));
      const el = list.querySelector(`li[data-i="${active}"]`);
      if (el) { el.scrollIntoView({ block: 'nearest' }); input.setAttribute('aria-activedescendant', el.id); }
    }
    input.addEventListener('input', () => { b.nama = input.value; open(); update(); save(); });
    input.addEventListener('focus', () => { if (input.value && !findTkpi(input.value)) open(); });
    input.addEventListener('keydown', e => {
      if (list.hidden) return;
      if (e.key === 'ArrowDown') { e.preventDefault(); active = Math.min(active + 1, items.length - 1); highlight(); }
      else if (e.key === 'ArrowUp') { e.preventDefault(); active = Math.max(active - 1, 0); highlight(); }
      else if (e.key === 'Enter') { e.preventDefault(); choose(active); }
      else if (e.key === 'Escape') { close(); }
    });
    list.addEventListener('mousedown', e => {
      const li = e.target.closest('li[data-i]');
      if (li) { e.preventDefault(); choose(+li.dataset.i); }
    });
    input.addEventListener('blur', () => setTimeout(() => { close(); update(); }, 120));
  }

  /* ---------- update: angka hasil tanpa merender ulang form ---------- */
  let lastCalc = null;
  // tanda langkah: selesai (✓), sedang diisi (disorot), belum
  function updateSteps(c) {
    const id = state.identitas || {};
    const done = [
      !!(id.tanggal && String(id.pic || '').trim() && String(id.menu || '').trim()),
      c.total > 0,
      c.rows.some(r => r.nama && (r.besar.H != null || r.kecil.H != null)),
    ];
    // langkah 4 (catatan & tanda tangan) boleh kosong: dianggap selesai bila langkah 1–3 sudah lengkap
    done.push(done.every(Boolean));
    const cur = done.indexOf(false);
    done.forEach((d, i) => {
      const sec = document.getElementById('step' + (i + 1));
      if (sec) { sec.classList.toggle('is-done', d); sec.classList.toggle('is-current', i === cur); }
      const b = document.querySelector(`#stepper [data-go="s${i + 1}"]`);
      if (b) { b.classList.toggle('is-done', d); b.classList.toggle('is-current', i === cur); b.setAttribute('aria-current', i === cur ? 'step' : 'false'); }
    });
    // kolom wajib yang masih kosong diberi tanda lembut
    ['#fTanggal', '#fPic', '#fMenu'].forEach(sel => { const el = $(sel); if (el) el.classList.toggle('need', !String(el.value || '').trim()); });
    document.querySelectorAll('#pmTable input[data-f="jumlah"]').forEach(el => el.classList.toggle('need', !String(el.value || '').trim()));
    const siap = done.every(Boolean);
    ['#btnPreview', '#btnPreviewM'].forEach(sel => { const b = $(sel); if (b) b.classList.toggle('ready', siap); });
  }

  function update() {
    renderPmSaved();
    const c = calc();
    lastCalc = c;
    updateSteps(c);

    $('#pmTotals').innerHTML = `<span class="tot-besar">Porsi besar <b>${fmt(c.pm.besar, 0)}</b></span><span class="tot-kecil">Porsi kecil <b>${fmt(c.pm.kecil, 0)}</b></span><span>Total <b>${fmt(c.total, 0)}</b></span>`;
    $('#sumTotal').textContent = fmt(c.total, 0);
    $('#sumChart').innerHTML = miniDonut(c);
    $('#sumSplit').innerHTML = `<span class="tot-besar">Porsi besar <b>${fmt(c.pm.besar, 0)}</b></span><span class="tot-kecil">Porsi kecil <b>${fmt(c.pm.kecil, 0)}</b></span>`;

    c.rows.forEach(r => {
      const card = document.querySelector(`.bahan[data-id="${r.id}"]`);
      if (!card) return;
      const meta = card.querySelector('[data-meta]');
      if (!r.nama) meta.innerHTML = '';
      else if (r.tkpi) meta.textContent = `${r.tkpi.asal === 'Tambahan' ? 'Bahan tambahan' : r.kode}  ·  BDD ${fmt(r.I * 100, 0)}%  ·  ${fmt(r.tkpi.gizi[0], 0)} kkal per 100 g${r.namaChef && r.namaChef.toUpperCase() !== r.nama.toUpperCase() ? `  ·  nama asal: ${r.namaChef}` : ''}`;
      else if (document.activeElement === card.querySelector('[data-f="nama"]')) meta.textContent = 'Pilih dari daftar, atau lanjutkan mengetik untuk bahan di luar TKPI.';
      else meta.innerHTML = '<span class="warn">Tidak ditemukan di TKPI. BDD dianggap 100% dan nilai gizi 0.</span>';
      if (r.nama && r.tkpi) {
        const bb = state.bahan.find(x => x.id === r.id), maks = bufferSE(r.tkpi, r.nama);
        const bufs = bb ? (bb.cara === 'total' ? [num(bb.total && bb.total.buffer)] : ['besar', 'kecil'].map(g => num(bb[g] && bb[g].buffer))) : [];
        if (bufs.some(v => v > maks + 1e-9)) meta.insertAdjacentHTML('beforeend', `<span class="warn"> · Buffer maks ${String(maks).replace('.', ',')}% (${BUF_SE_KET})${maks === 0 ? ': tanpa penambahan stok' : ''}</span>`);
      }
      card.querySelector('[data-serap]').hidden = !isMinyakGoreng(r.tkpi);
      if (r.split) {
        const sp = r.split;
        const kq = card.querySelector('[data-t="kgl"]'); if (kq) kq.placeholder = `auto ${fmt(kgPerLiter(r.nama), 2)}`;
        card.querySelector('[data-t="rasio"]').placeholder = `auto ${fmt((sp.basis === 'manual' ? (sp.rs ? sp.rs.r : sp.satuan === 'pcs' ? 1 : rasioAuto()) : sp.r) * 100, 0)}`;
        const pcsTxt = sp.pcsPer ? ` Per porsi: besar <b>${fmt(sp.pcsPer.besar, 2)} pcs</b>, kecil <b>${fmt(sp.pcsPer.kecil, 2)} pcs</b>.` : '';
        let info;
        if (!c.total) info = 'Isi dulu jumlah penerima manfaat di langkah 2.';
        else if (Number.isNaN(sp.T)) info = 'Isi total bahan yang diolah untuk membagi ke porsi besar dan porsi kecil. Buffer 0% bila angkanya bahan yang benar-benar dimasak dan disajikan.';
        else if (sp.satuan === 'pcs' && Number.isNaN(sp.pcsW)) info = `<span class="warn">Isi berat 1 pcs saat dibeli (g), misalnya hasil timbang 10 potong ÷ 10, supaya gramasi dan nilai gizinya bisa dihitung.</span>${pcsTxt}`;
        else if (sp.satuan === 'lain' && Number.isNaN(sp.konv)) info = '<span class="warn">Isi berat 1 satuan (kg), misalnya 1 dus minyak = 12 kg.</span>';
        else info = `${sp.satuan === 'liter' ? `${fmtQ(sp.T)} liter ≈ <b>${fmtQ(sp.T * sp.kgl)} kg</b> (1 liter = ${fmt(sp.kgl, 2)} kg${num((b => (b.total || {}).kgl)(state.bahan.find(x => x.id === card.dataset.id) || {})) > 0 ? '' : ', otomatis'}). ` : ''}Dibagi menurut jumlah PM: porsi besar <b>${fmt(r.besar.N || 0, 2)} kg</b> + porsi kecil <b>${fmt(r.kecil.N || 0, 2)} kg</b>.${pcsTxt} Porsi kecil = ${fmt(sp.r * 100, 0)}% porsi besar (${basisText(sp)}).`;
        card.querySelector('[data-tinfo]').innerHTML = info;
      }
      ['besar', 'kecil'].forEach(g => {
        const block = card.querySelector(`.porsi[data-g="${g}"]`);
        const x = r[g];
        block.querySelector('[data-pm]').textContent = `· ${fmt(x.K, 0)} PM`;
        const show = x.H != null;
        block.querySelector('[data-out]').innerHTML = show ? `
          <div class="po"><dt>Porsi</dt><dd>${fmt(x.K, 0)}</dd></div>
          <div class="po"><dt title="Gramasi bersih per porsi">Bersih*</dt><dd>${fmt(x.H, 1)} g</dd></div>
          <div class="po"><dt title="Berat kotor (saat dibeli) per porsi">Kotor*</dt><dd>${fmt(x.J, 1)} g</dd></div>
          <div class="po"><dt title="Total berat kotor semua porsi">Total</dt><dd>${fmt(x.L, 2)} kg</dd></div>
          <div class="po"><dt>+Buf ${fmtPct(x.M)}%</dt><dd>${fmt(x.N, 2)} kg</dd></div>
          ${r.split && r.split.pcsPer ? `<div class="po"><dt>Pcs*</dt><dd>${fmt(r.split.pcsPer[g], 2)} pcs</dd></div>` : ''}
          <div class="po"><dt>Energi*${x.serap ? ` <small>(terserap ${fmt(x.Hg, 1)} g)</small>` : ''}</dt><dd>${fmt(x.gizi[0], 0)} kkal</dd></div>`
          : `<dt style="grid-column:1/-1">${x.K ? 'Isi nilai untuk melihat hasil.' : 'Belum ada penerima manfaat untuk porsi ini.'}</dt>`;
      });
    });

    renderVerif('besar', c);
    renderVerif('kecil', c);
    renderPerSekolah(c);
    renderSaran(c);
    cekWajib();
    // badge di tombol "Gizi" (HP): jumlah zat gizi yang belum sesuai target
    const off = ['besar', 'kecil'].reduce((n, g) => n + (c.rows.some(r => r.nama && r[g].H != null) ? c.verif[g].filter(v => v.status === 'KURANG' || v.status === 'LEBIH').length : 0), 0);
    const badge = $('#giziBadge');
    if (badge) { badge.textContent = off ? String(off) : '✓'; badge.className = 'badge ' + (off ? 'warn' : 'ok'); badge.title = off ? `${off} zat gizi belum sesuai target` : 'Semua sesuai target'; }
  }

  function renderVerif(g, c) {
    const box = $(g === 'besar' ? '#verifBesar' : '#verifKecil');
    let sel = box.querySelector('select');
    if (!sel) {
      box.innerHTML = `<div class="verif-head"><h3>${PORSI[g]} <small>gizi per porsi, target Tabel 2 Juknis</small></h3>
        <label class="field"><span>Acuan AKG</span><select aria-label="Acuan AKG ${PORSI[g]}"><option>${esc(TERTIMBANG[g])}</option>${AKG.map(a => `<option>${esc(a.nama)}</option>`).join('')}</select></label></div>
        <div class="meters"></div><div class="kel-box"></div><div class="std-box"></div>`;
      sel = box.querySelector('select');
      sel.addEventListener('change', () => { state.acuan[g] = sel.value; update(); save(); });
    }
    if (!findAkg(state.acuan[g]) && AKG.length) state.acuan[g] = TERTIMBANG[g];
    sel.value = state.acuan[g];
    const hasBahan = c.rows.some(r => r.nama && r[g].H != null);
    const meters = box.querySelector('.meters');
    const kelBox = box.querySelector('.kel-box'), stdBox = box.querySelector('.std-box');
    if (!hasBahan) { meters.innerHTML = '<p class="verif-empty">Isi bahan dan takarannya untuk melihat verifikasi gizi.</p>'; kelBox.innerHTML = ''; stdBox.innerHTML = ''; return; }
    const ks = c.kelompok.filter(k => k.porsi === g);
    const ST1 = { SESUAI: '✓', KURANG: '↓', LEBIH: '↑', NA: '–' };
    kelBox.innerHTML = ks.length ? `<h4 class="mini-h">Per kelompok sasaran</h4><table class="kel-t"><thead><tr><th></th>${NUTR.map(n => `<th title="${n.label}">${({ energi: 'Energi', protein: 'Prot.', lemak: 'Lemak', karbo: 'Karbo', serat: 'Serat' })[n.key] || n.label}</th>`).join('')}</tr></thead><tbody>${ks.map(k => `
      <tr><td>${esc(k.nama)} <small title="${k.waktu === 'pagi' ? 'makan pagi 20–25% AKG' : 'makan siang 30–35% AKG'}">${fmt(k.pm, 0)} PM · ${k.waktu === 'pagi' ? '20–25%' : '30–35%'}</small></td>${k.st.map((x, i) => `<td class="st-${x}" title="${NUTR[i].label}: ${x === 'NA' ? 'tanpa target' : `${x.toLowerCase()} (target ${fmt(k.min[i], NUTR[i].dec)}–${fmt(k.max[i], NUTR[i].dec)} ${NUTR[i].unit})`}">${ST1[x]}</td>`).join('')}</tr>`).join('')}</tbody></table>
      <p class="mini-note">✓ sesuai · ↓ kurang · ↑ lebih, terhadap acuan Tabel 2 kelompok itu sendiri.</p>` : '';
    const ikut = !(state.dok && state.dok.stdPdf === false);
    stdBox.innerHTML = `<h4 class="mini-h">Standar porsi Juknis <small>(gram per porsi)</small></h4><table class="kel-t std-t"><thead><tr><th></th><th>Menu</th><th>Standar</th><th></th></tr></thead><tbody>${c.standar[g].filter(x => x.std || x.akt).map(x => `
      <tr><td>${x.label}<small>${esc(x.bahan)}</small></td><td>${fmt(x.g, 0)} g</td><td>${fmt(x.gStd, 0)} g</td><td class="st-${x.st === 'TAMBAHAN' ? 'NA' : x.st}">${{ SESUAI: '✓', KURANG: '↓', LEBIH: '↑', TAMBAHAN: '+', NA: '–' }[x.st]}</td></tr>`).join('')}</tbody></table>
      <p class="mini-note">Berat bersih. Standar Gambar 11–17 Juknis, rata-rata tertimbang PM, toleransi ±10%. Bumbu dan gula tidak dihitung.</p>
      <label class="ps-lamp std-lamp"><input type="checkbox" class="stdPdfCk"${ikut ? ' checked' : ''}> Masukkan standar porsi ke PDF</label>`;
    stdBox.querySelector('.stdPdfCk').addEventListener('change', e => { state.dok.stdPdf = e.target.checked; save(); document.querySelectorAll('.stdPdfCk').forEach(x => { x.checked = e.target.checked; }); toast(e.target.checked ? 'Standar porsi (tabel E.3 + grafik) ikut di PDF.' : 'Standar porsi tidak dimasukkan ke PDF.'); });
    meters.innerHTML = '<div class="meter meter-head"><span>Zat gizi</span><span>Nilai</span><span>Target</span><span>Selisih</span><span>Status</span></div>' + c.verif[g].map(v => {
      const top = Math.max((v.max || 0) * 1.45, v.total * 1.08, 1);
      const pct = x => Math.max(0, Math.min(100, x / top * 100));
      const band = v.status === 'NA' ? '' : `<span class="meter-band" style="left:${pct(v.min)}%;width:${Math.max(pct(v.max) - pct(v.min), 0.8)}%"></span>`;
      const label = { SESUAI: 'Sesuai', KURANG: 'Kurang', LEBIH: 'Lebih', NA: 'Tanpa target' }[v.status];
      const tip = v.status === 'KURANG' ? `tambah ${fmt(v.min - v.total, v.dec)} ${v.unit}` : v.status === 'LEBIH' ? `kurangi ${fmt(v.total - v.max, v.dec)} ${v.unit}` : '';
      return `<div class="meter st-${v.status}">
        <span class="meter-label" title="${v.label}">${v.key === 'karbo' ? 'Karbo' : v.label}</span>
        <span class="meter-val">${fmt(v.total, v.dec)} ${v.unit}</span>
        <span class="pill">${label}</span>
        <span class="meter-track" role="img" aria-label="${v.label} ${fmt(v.total, v.dec)} ${v.unit}, ${label}">${band}<span class="meter-dot" style="left:${pct(v.total)}%"></span></span>
        <span class="meter-sub" title="${v.status === 'NA' ? '' : `Target ${fmt(v.min, v.dec)}–${fmt(v.max, v.dec)} ${v.unit}${tip ? ', ' + tip : ''}`}">${v.status === 'NA' ? '–' : `${fmt(v.min, v.dec)}–${fmt(v.max, v.dec)}`}</span>
        <span class="meter-dif">${v.status === 'KURANG' ? `+${fmt(v.min - v.total, v.dec)}` : v.status === 'LEBIH' ? `−${fmt(v.total - v.max, v.dec)}` : ''}</span>
      </div>`;
    }).join('');
  }

  /* ---------- grafik (SVG) untuk dokumen & ringkasan ---------- */
  const PAL_B = ['#1F5A96', '#2D6CB0', '#4F86C6', '#7AA5D6', '#A6C4E6', '#CFE0F3', '#163F6B'];
  const PAL_K = ['#8E4A0E', '#B25E12', '#D07A2E', '#E59E5E', '#F1C094', '#F8DDC3', '#6A360A'];
  const xe = t => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
  const svgImg = (svg, w, h, alt) => `<img class="doc-chart-img" alt="${xe(alt)}" width="${w}" height="${h}" src="data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}">`;
  const SVG_FONT = 'font-family="Arial, Helvetica, sans-serif"';

  // donat kecil di panel ringkasan: porsi besar vs porsi kecil
  function miniDonut(c) {
    const tot = c.total; if (!tot) return '';
    const R = 30, C = 2 * Math.PI * R, fb = c.pm.besar / tot;
    return `<svg width="76" height="76" viewBox="0 0 76 76"><circle cx="38" cy="38" r="${R}" fill="none" stroke="var(--kecil)" stroke-width="12"/>
      <circle cx="38" cy="38" r="${R}" fill="none" stroke="var(--besar)" stroke-width="12" stroke-dasharray="${(fb * C).toFixed(2)} ${C.toFixed(2)}" transform="rotate(-90 38 38)"/>
      <text x="38" y="42" text-anchor="middle" font-size="12" font-weight="700" fill="currentColor">${fmt(fb * 100, 0)}%</text></svg>`;
  }
  // donat jumlah penerima manfaat per kelompok sasaran (biru = porsi besar, oranye = porsi kecil)
  function donutPm(c, W = 700, H = 230) {
    const items = [];
    let ib = 0, ik = 0;
    state.sasaran.forEach(s => {
      const n = num(s.jumlah); if (!(n > 0)) return;
      const col = s.porsi === 'besar' ? PAL_B[ib++ % PAL_B.length] : PAL_K[ik++ % PAL_K.length];
      items.push({ label: s.nama || '-', val: n, col, porsi: s.porsi });
    });
    const tot = items.reduce((a, x) => a + x.val, 0);
    if (!tot) return '';
    const cx = 120, cy = H / 2, R = 92, r = 56;
    let a0 = -Math.PI / 2, paths = '', labels = '';
    items.forEach(x => {
      const a1 = a0 + x.val / tot * Math.PI * 2;
      const large = a1 - a0 > Math.PI ? 1 : 0;
      const p = (rad, ang) => `${(cx + rad * Math.cos(ang)).toFixed(2)},${(cy + rad * Math.sin(ang)).toFixed(2)}`;
      paths += items.length === 1
        ? `<circle cx="${cx}" cy="${cy}" r="${(R + r) / 2}" fill="none" stroke="${x.col}" stroke-width="${R - r}"/>`
        : `<path d="M${p(R, a0)} A${R},${R} 0 ${large} 1 ${p(R, a1)} L${p(r, a1)} A${r},${r} 0 ${large} 0 ${p(r, a0)} Z" fill="${x.col}" stroke="#fff" stroke-width="1.5"/>`;
      // persen di dalam irisan (irisan kecil < 4% cukup di legenda)
      const share = x.val / tot;
      if (share >= 0.04) {
        const am = (a0 + a1) / 2, rm = (R + r) / 2;
        const hx = x.col.replace('#', ''), lum = (0.299 * parseInt(hx.slice(0, 2), 16) + 0.587 * parseInt(hx.slice(2, 4), 16) + 0.114 * parseInt(hx.slice(4, 6), 16)) / 255;
        labels += `<text x="${(cx + rm * Math.cos(am)).toFixed(1)}" y="${(cy + rm * Math.sin(am) + 4).toFixed(1)}" text-anchor="middle" ${SVG_FONT} font-size="${share >= 0.08 ? 11.5 : 10}" font-weight="700" fill="${lum > 0.6 ? '#1F2B2D' : '#fff'}">${fmt(share * 100, 0)}%</text>`;
      }
      a0 = a1;
    });
    // ring luar: porsi besar vs kecil
    const besar = c.pm.besar, aB = -Math.PI / 2 + besar / tot * Math.PI * 2;
    const arc = (r2, s, e, col) => (e - s <= 0 ? '' : `<path d="M${(cx + r2 * Math.cos(s)).toFixed(2)},${(cy + r2 * Math.sin(s)).toFixed(2)} A${r2},${r2} 0 ${e - s > Math.PI ? 1 : 0} 1 ${(cx + r2 * Math.cos(e - 0.0001)).toFixed(2)},${(cy + r2 * Math.sin(e - 0.0001)).toFixed(2)}" fill="none" stroke="${col}" stroke-width="6"/>`);
    const ring = arc(R + 9, -Math.PI / 2, aB, '#2D6CB0') + arc(R + 9, aB, Math.PI * 1.5, '#B25E12');
    const center = `<text x="${cx}" y="${cy - 4}" text-anchor="middle" ${SVG_FONT} font-size="22" font-weight="700" fill="#1F2B2D">${fmt(tot, 0)}</text>
      <text x="${cx}" y="${cy + 15}" text-anchor="middle" ${SVG_FONT} font-size="11" fill="#555">penerima manfaat</text>`;
    // legenda dua kolom
    const rowsL = items.map((x, i) => {
      const colX = 260 + (i >= Math.ceil(items.length / 2) ? 225 : 0);
      const y = 34 + (i % Math.ceil(items.length / 2)) * 26;
      return `<rect x="${colX}" y="${y - 10}" width="12" height="12" rx="2" fill="${x.col}"/>
        <text x="${colX + 18}" y="${y}" ${SVG_FONT} font-size="11.5" fill="#1F2B2D">${xe(x.label.length > 18 ? x.label.slice(0, 17) + '…' : x.label)}</text>
        <text x="${colX + 210}" y="${y}" text-anchor="end" ${SVG_FONT} font-size="11.5" font-weight="700" fill="#1F2B2D">${fmt(x.val, 0)} <tspan font-weight="400" fill="#666">(${fmt(x.val / tot * 100, 0)}%)</tspan></text>`;
    }).join('');
    const foot = `<rect x="260" y="${H - 22}" width="22" height="6" fill="#2D6CB0"/><text x="288" y="${H - 15}" ${SVG_FONT} font-size="11" fill="#333">Porsi besar ${fmt(c.pm.besar, 0)} (${fmt(c.pm.besar / tot * 100, 0)}%)</text>
      <rect x="485" y="${H - 22}" width="22" height="6" fill="#B25E12"/><text x="513" y="${H - 15}" ${SVG_FONT} font-size="11" fill="#333">Porsi kecil ${fmt(c.pm.kecil, 0)} (${fmt(c.pm.kecil / tot * 100, 0)}%)</text>`;
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">${paths}${labels}${ring}${center}${rowsL}${foot}</svg>`;
  }

  // batang horizontal berpasangan (porsi besar & kecil) dengan pita target
  function barsPair(rows, opt) {
    const W = 700, top = 30, rowH = 40, left = 150, right = 110;
    const H = top + rows.length * rowH + 30;
    const maxV = Math.min(opt.cap || Infinity, Math.max(opt.minMax, ...rows.flatMap(r => [r.b, r.k].filter(v => v != null)))) * 1.08;
    const X = v => left + Math.min(v, maxV) / maxV * (W - left - right);
    let g = '';
    // grid
    for (let t = 0; t <= maxV + 0.01; t += opt.step) g += `<line x1="${X(t)}" y1="${top - 6}" x2="${X(t)}" y2="${H - 26}" stroke="#E3E6E5"/><text x="${X(t)}" y="${H - 12}" text-anchor="middle" ${SVG_FONT} font-size="10" fill="#777">${fmt(t, 0)}${opt.unit}</text>`;
    rows.forEach((r, i) => {
      const y = top + i * rowH;
      g += `<text x="${left - 8}" y="${y + 20}" text-anchor="end" ${SVG_FONT} font-size="11.5" fill="#1F2B2D">${xe(r.label)}</text>`;
      [['b', '#2D6CB0', y + 4, r.bandB], ['k', '#B25E12', y + 20, r.bandK]].forEach(([key, col, yy, band]) => {
        const v = r[key]; if (v == null) return;
        if (band) g += `<rect x="${X(band[0])}" y="${yy - 1}" width="${Math.max(X(band[1]) - X(band[0]), 1.5)}" height="13" fill="#1E7B45" fill-opacity="0.18" stroke="${col}" stroke-width="1.2" stroke-dasharray="3 2"/>`;
        const std = r['std' + key.toUpperCase()];
        g += `<rect x="${left}" y="${yy + 1}" width="${Math.max(X(v) - left, 1)}" height="10" rx="2" fill="${col}" fill-opacity="0.92"/>
          <text x="${Math.min(X(v), W - right) + 4}" y="${yy + 10}" ${SVG_FONT} font-size="10.5" fill="#1F2B2D">${fmt(v, 0)}${opt.unit}${v > maxV ? ' ›' : ''}${std ? ` <tspan fill="${col}" font-size="9.5">(std ${std})</tspan>` : ''}</text>`;
      });
    });
    if (opt.refLine != null) g += `<line x1="${X(opt.refLine)}" y1="${top - 8}" x2="${X(opt.refLine)}" y2="${H - 26}" stroke="#1E7B45" stroke-width="1.5" stroke-dasharray="4 3"/>`;
    const leg = `<rect x="${left}" y="6" width="12" height="10" fill="#2D6CB0"/><text x="${left + 17}" y="15" ${SVG_FONT} font-size="11" fill="#333">Porsi besar</text>
      <rect x="${left + 100}" y="6" width="12" height="10" fill="#B25E12"/><text x="${left + 117}" y="15" ${SVG_FONT} font-size="11" fill="#333">Porsi kecil</text>
      <rect x="${left + 200}" y="5" width="18" height="12" fill="#1E7B45" fill-opacity="0.22" stroke="#1E7B45" stroke-width="1.2" stroke-dasharray="3 2"/><text x="${left + 223}" y="15" ${SVG_FONT} font-size="11" fill="#333">${xe(opt.bandLabel)}</text>`;
    return { svg: `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">${leg}${g}</svg>`, W, H };
  }
  function chartAkg(c) {
    const vb = c.verif.besar, vk = c.verif.kecil;
    const band = v => (v.ref && v.min != null && !(v.min === 0 && v.max === 0) ? [v.min / v.ref * 100, v.max / v.ref * 100] : null);
    const rows = NUTR.map((n, i) => ({ label: n.label, b: pctAkg(vb[i]), k: pctAkg(vk[i]), bandB: band(vb[i]), bandK: band(vk[i]) }));
    return barsPair(rows, { minMax: 40, step: 10, unit: '%', bandLabel: 'Rentang target % AKG' });
  }
  function chartStd(c) {
    const rows = KEL_PANGAN.map(([k, label], i) => {
      const b = c.standar.besar[i], kc = c.standar.kecil[i];
      if (!b.std && !b.akt && !kc.std && !kc.akt) return null;
      const p = x => (x.gStd ? x.g / x.gStd * 100 : null);
      return { label, b: p(b), k: p(kc), bandB: b.gStd ? [90, 110] : null, bandK: kc.gStd ? [90, 110] : null, stdB: b.gStd ? `${fmt(b.gStd, 0)} g` : '', stdK: kc.gStd ? `${fmt(kc.gStd, 0)} g` : '' };
    }).filter(Boolean);
    return barsPair(rows, { minMax: 120, cap: 200, step: 50, unit: '%', bandLabel: 'Sesuai standar (90–110%)', refLine: 100 });
  }
  const chartBlock = (title, svgObj, note) => (svgObj ? `<div class="doc-chart"><div class="doc-chart-t">${title}</div>${svgImg(svgObj.svg, svgObj.W, svgObj.H, title)}${note ? `<div class="doc-note">${note}</div>` : ''}</div>` : '');

  /* ---------- dokumen A4 ---------- */
  // kode status di dokumen (disamarkan): ✓ dalam rentang, ▼ di bawah batas bawah, ▲ di atas batas atas
  const KODE = { SESUAI: '✓', KURANG: '▼', LEBIH: '▲', NA: '–', TAMBAHAN: '+' };
  const statusText = s => KODE[s] || s;
  const pctAkg = v => (v && v.ref ? v.total / v.ref * 100 : null);
  const fmtP = p => (p == null ? '–' : `${fmt(p, 0)}%`);
  // contoh hitungan agar auditor bisa menghitung ulang
  function contohE(v) {
    if (!v || !v.ref) return '';
    return `Contoh porsi besar: energi ${fmt(v.total, 1)} kkal ÷ kebutuhan sehari ${fmt(v.ref, 0)} kkal = ${fmtP(pctAkg(v))}.`;
  }
  function contohE2(c) {
    const k = c.kelompok.find(x => x.ref && x.ref[0]);
    if (!k) return '';
    return `Contoh ${k.nama}: energi ${fmt(k.tot[0], 1)} kkal ÷ ${fmt(k.ref[0], 0)} kkal = ${fmtP(k.pct[0])}.`;
  }
  const PCT_KET = '% AKG = persentase kecukupan gizi sehari yang terpenuhi satu porsi, dihitung dari acuan Tabel 2 Juknis MBG 2026 (AKG Permenkes 28/2019; batas bawah target = 20% AKG untuk makan pagi, 30% AKG untuk makan siang); target: makan pagi 20–25%, makan siang 30–35%.';
  const KODE_KET = 'Kode status: ✓ = dalam rentang target (min – maks); ▼ = di bawah batas bawah; ▲ = di atas batas atas; – = acuan belum menetapkan target.';
  function docHtml() {
    const M = mk();
    if (!adaKhusus(M)) return docHtmlInti();
    return denganMenu('utama', () => docHtmlInti()) + KHUSUS.filter(m => M[m].on).map(m => denganMenu(m, () => docHtmlInti(m))).join('');
  }
  function docHtmlInti(sub) {
    const c = calc();
    const d = state.dok, id = state.identitas;
    const head = `
      <div class="doc-kop"><span class="kop-side">${d.logo ? `<img class="kop-logo" src="${esc(logoAman(d.logo))}" alt="Logo kop" onerror="this.remove()">` : ''}</span><div class="kop-text"><div class="k1">${esc(d.kop1)}</div>${d.kop2 ? `<div class="k2">${esc(d.kop2)}</div>` : ''}</div><span class="kop-side" aria-hidden="true"></span></div>
      <div class="doc-judul">${esc(d.judul)}${sub ? `<br><span style="font-size:.85em">${sub === 'b3' ? 'MENU B3 (BALITA, IBU HAMIL, IBU MENYUSUI)' : sub === 'kurang' ? 'KURANGAN MENU (MENU PENGGANTI)' : 'MENU ALERGI' + (mk().alergi.jenis ? ' ' + esc(mk().alergi.jenis) : '')}</span>` : ''}</div>`;
    const foot = n => `<div class="foot"><span>${esc(d.judul ? d.judul.charAt(0) + d.judul.slice(1).toLowerCase() : '')}</span><span>Halaman ${n} dari 2</span></div>`;

    const ident = `<dl class="doc-ident">
      <dt>Hari / Tanggal</dt><dd>${esc(tanggalPanjang(id.tanggal))}</dd>
      <dt>Menu</dt><dd>${esc(id.menu)}</dd>
      <dt>Penyusun (Ahli Gizi)</dt><dd>${esc(id.pic)}</dd>
      <dt>Total Penerima Manfaat</dt><dd>${fmt(c.total, 0)} PM</dd>
      <dt>Nomor Dokumen</dt><dd>${esc(nomorDok())}</dd>
      <dt>Dicetak</dt><dd>${esc(waktuCetak())}</dd>
      <dt>Acuan Perhitungan</dt><dd>${esc(ACUAN)}</dd></dl>`;

    const pmRows = state.sasaran.map((s, i) => `<tr><td class="c">${i + 1}</td><td>${esc(s.nama)}</td><td class="c">${s.porsi === 'besar' ? 'PORSI BESAR' : 'PORSI KECIL'}</td><td class="c">${fmtDash(num(s.jumlah) || 0, 0)}</td></tr>`).join('');
    const tabA = `<div class="doc-sec"><h4>A.&nbsp; JUMLAH PENERIMA MANFAAT (PM)</h4></div>
      <table><colgroup><col style="width:7%"><col style="width:38%"><col style="width:27%"><col></colgroup>
      <thead><tr><th>NO</th><th>KELOMPOK SASARAN</th><th>KELOMPOK PORSI</th><th>JUMLAH PENERIMA MANFAAT</th></tr></thead>
      <tbody>${pmRows}
      <tr class="sub"><td colspan="3" class="lbl">Subtotal Porsi Besar</td><td class="c">${fmt(c.pm.besar, 0)}</td></tr>
      <tr class="sub"><td colspan="3" class="lbl">Subtotal Porsi Kecil</td><td class="c">${fmt(c.pm.kecil, 0)}</td></tr>
      <tr class="sub"><td colspan="3" class="lbl b">TOTAL PENERIMA MANFAAT</td><td class="c b">${fmt(c.total, 0)}</td></tr></tbody></table>`;

    const bahanTab = (g, huruf, ket) => {
      const rows = c.rows.filter(r => r.nama);
      const body = rows.length ? rows.map((r, i) => {
        const x = r[g];
        return `<tr><td class="c">${i + 1}</td><td>${esc(r.nama)}${r.split ? ' *' : ''}</td><td class="r">${fmt(x.H, 1)}</td><td class="c">${fmt(r.I * 100, 0)}%</td><td class="r">${fmt(x.J, 1)}</td>
          <td class="r">${fmt(x.K, 0)}</td><td class="r">${fmt(x.L, 2)}</td><td class="c">${fmtPct(x.M)}%</td><td class="r b">${fmt(x.N, 2)}</td></tr>`;
      }).join('') : '<tr><td colspan="9" class="c">Belum ada bahan</td></tr>';
      return `<div class="doc-sec"><h4>${huruf}.&nbsp; KEBUTUHAN BAHAN — ${PORSI[g].toUpperCase()}</h4><span>Jumlah sasaran: ${fmt(c.pm[g], 0)} penerima manfaat</span></div>
      <table><colgroup><col style="width:5%"><col style="width:20%"><col style="width:10.5%"><col style="width:7.5%"><col style="width:10%"><col style="width:12%"><col style="width:12%"><col style="width:8.5%"><col></colgroup>
      <thead><tr><th>NO</th><th>BAHAN PANGAN</th><th>GRAMASI BERAT BERSIH / PORSI (G)</th><th>BDD (%)</th><th>BERAT KOTOR / PORSI (G)</th><th>JUMLAH PENERIMA MANFAAT</th><th>TOTAL KEBUTUHAN BERAT KOTOR (KG)</th><th>BUFFER (%)</th><th>TOTAL BERAT KOTOR + BUFFER (KG)</th></tr></thead>
      <tbody>${body}</tbody></table><div class="doc-note">${ket}${!splitNote().length ? '' : g === 'besar'
        ? '<br>* Diisi dari total bahan yang dimasak; cara pembaginya dijelaskan di bawah tabel C.'
        : ''}</div>${g === 'kecil' ? splitNoteHtml() : ''}`;
    };
    const kelompok = g => {
      const names = state.sasaran.filter(s => s.porsi === g && s.nama.trim()).map(s => s.nama.trim());
      return names.length ? `${PORSI[g]}: ${names.join(', ')}.` : '';
    };

    const rekapBody = c.rekap.length ? c.rekap.map((e, i) => `<tr><td class="c">${i + 1}</td><td>${esc(e.nama)}</td><td class="c">${esc(e.kode)}</td>
      <td class="r">${fmt(e.besar, 2)}</td><td class="r">${fmt(e.kecil, 2)}</td><td class="r b">${fmt(e.total, 2)}</td></tr>`).join('')
      : '<tr><td colspan="6" class="c">Belum ada bahan</td></tr>';
    const tabD = `<div class="doc-sec"><h4>D.&nbsp; REKAP TOTAL KEBUTUHAN BAHAN (GABUNGAN PORSI BESAR + KECIL)</h4></div>
      <table><colgroup><col style="width:6%"><col style="width:30%"><col style="width:13%"><col style="width:16%"><col style="width:15%"><col></colgroup>
      <thead><tr><th>NO</th><th>NAMA BAHAN</th><th>KODE TKPI</th><th>PORSI BESAR (KG)</th><th>PORSI KECIL (KG)</th><th>TOTAL BERAT KOTOR + BUFFER (KG)</th></tr></thead>
      <tbody>${rekapBody}</tbody></table>
      <div class="doc-notes"><b>Keterangan tabel B, C, dan D:</b>
      <p>•&nbsp; Gramasi berat bersih = berat bagian yang dapat dimakan per porsi (setelah dikupas/dibersihkan).</p>
      <p>•&nbsp; Berat kotor/porsi = berat bersih ÷ BDD. Total kebutuhan berat kotor = bahan mentah yang disediakan/dibeli = berat kotor/porsi × jumlah PM ÷ 1.000.</p>
      <p>•&nbsp; Buffer = penambahan stok untuk mengganti yang rusak, maks 2,5% (SK Kepala BGN No. 63551/2026); susu dan bumbu basah tanpa penambahan stok. Total berat kotor + buffer = total kebutuhan berat kotor × (1 + buffer %).</p></div>`;

    const vb = c.verif.besar, vk = c.verif.kecil;
    const vRows = vb.map((v, i) => {
      const k = vk[i];
      const u = `<span class="u">${v.unit}</span>`;
      const cell = x => `<td class="r nw">${fmt(x.total, 1)}${u}</td><td class="r nw">${x.ref ? fmt(x.ref, x.dec) + u : '–'}</td><td class="c nw">${x.status === 'NA' ? '–' : `${fmt(x.min, x.dec)} – ${fmt(x.max, x.dec)}${u}`}</td><td class="c b nw">${fmtP(pctAkg(x))} ${statusText(x.status)}</td>`;
      return `<tr><td>${v.label}</td>${cell(v)}${cell(k)}</tr>`;
    }).join('');
    const tabE = `<div class="doc-sec"><h4>E.&nbsp; VERIFIKASI NILAI GIZI PER PORSI (TARGET TABEL 2 JUKNIS MBG 2026)</h4></div>
      <table class="tbl-e"><colgroup><col style="width:13%"><col style="width:10%"><col style="width:10.5%"><col style="width:14.5%"><col style="width:8.5%"><col style="width:10%"><col style="width:10.5%"><col style="width:14.5%"><col style="width:8.5%"></colgroup>
      <thead><tr><th rowspan="2">ZAT GIZI</th><th colspan="4">PORSI BESAR<br>acuan: ${esc(state.acuan.besar)}</th><th colspan="4">PORSI KECIL<br>acuan: ${esc(state.acuan.kecil)}</th></tr>
      <tr><th>TOTAL PER PORSI</th><th>KEBUTUHAN SEHARI</th><th>TARGET PER PORSI</th><th>% AKG · STATUS</th><th>TOTAL PER PORSI</th><th>KEBUTUHAN SEHARI</th><th>TARGET PER PORSI</th><th>% AKG · STATUS</th></tr></thead>
      <tbody>${vRows}</tbody></table>
      <div class="doc-note">${esc(contohE(vb[0]))} Kebutuhan sehari = rata-rata kebutuhan (100% AKG) seluruh kelompok sasaran porsi itu, ditimbang menurut jumlah PM. ${PCT_KET} ${KODE_KET}${minyakNote(c) ? '<br>' + esc(minyakNote(c)) : ''}</div>`;

    const kRows = c.kelompok.map((k, i) => `<tr><td class="c">${i + 1}</td><td>${esc(k.nama)}</td><td class="c">${k.porsi === 'besar' ? 'BESAR' : 'KECIL'}</td><td class="r">${fmt(k.pm, 0)}</td><td class="c nw">${k.waktu === 'pagi' ? '20–25%' : '30–35%'}</td><td class="r nw">${k.ref && k.ref[0] ? fmt(k.ref[0], 0) + '<span class="u">kkal</span>' : '–'}</td>${k.st.map((x, j) => `<td class="c">${fmtP(k.pct[j])} <b>${statusText(x)}</b></td>`).join('')}</tr>`).join('');
    const tabE2 = c.kelompok.length ? `<div class="doc-sec"><h4>E.2&nbsp; VERIFIKASI PER KELOMPOK SASARAN</h4><span>acuan Tabel 2 masing-masing kelompok</span></div>
      <table class="tbl-e2"><colgroup><col style="width:4.5%"><col style="width:15%"><col style="width:8.7%"><col style="width:9%"><col style="width:8.5%"><col style="width:9.5%"><col style="width:8.5%"><col style="width:8.5%"><col style="width:8.4%"><col style="width:11%"><col style="width:8.4%"></colgroup>
      <thead><tr><th>NO</th><th>KELOMPOK SASARAN</th><th>PORSI</th><th>JUMLAH PENERIMA MANFAAT</th><th>TARGET % AKG</th><th>KEBUTUHAN ENERGI SEHARI (KKAL)</th>${NUTR.map(n => `<th>${n.label.toUpperCase()}</th>`).join('')}</tr></thead>
      <tbody>${kRows}</tbody></table>
      <div class="doc-note">Angka = % AKG sehari yang terpenuhi oleh satu porsi untuk kelompok itu = zat gizi satu porsi ÷ kebutuhan sehari kelompok itu. ${esc(contohE2(c))} Porsinya sama untuk semua kelompok dalam satu porsi, yang berbeda kebutuhan sehari tiap kelompok, sehingga persentasenya berbeda. ${KODE_KET}</div>` : '';
    const sRows = KEL_PANGAN.map(([k, label], i) => {
      const b = c.standar.besar[i], kc = c.standar.kecil[i];
      if (!b.std && !b.akt && !kc.std && !kc.akt) return '';
      const cl = x => `<td class="r">${fmt(x.g, 1)}</td><td class="r">${fmt(x.gStd, 1)}</td><td class="c b">${statusText(x.st)}</td>`;
      const bahan = b.bahan === kc.bahan ? b.bahan : [b.bahan, kc.bahan].filter(x => !/^\(contoh/.test(x)).join(' / ') || b.bahan;
      return `<tr><td>${label}</td><td class="small">${esc(bahan)}</td>${cl(b)}${cl(kc)}</tr>`;
    }).join('');
    const tabE3 = `<div class="doc-sec"><h4>E.3&nbsp; KESESUAIAN STANDAR PORSI JUKNIS (BERAT BERSIH PER PORSI)</h4></div>
      <table><colgroup><col style="width:17%"><col style="width:17%"><col style="width:10%"><col style="width:10.5%"><col style="width:8%"><col style="width:10%"><col style="width:10.5%"><col style="width:8%"></colgroup>
      <thead><tr><th rowspan="2">KELOMPOK PANGAN</th><th rowspan="2">BAHAN DI MENU</th><th colspan="3">PORSI BESAR</th><th colspan="3">PORSI KECIL</th></tr>
      <tr><th>MENU (G)</th><th>STANDAR (G)</th><th>STATUS</th><th>MENU (G)</th><th>STANDAR (G)</th><th>STATUS</th></tr></thead>
      <tbody>${sRows}</tbody></table>
      <div class="doc-note">Menu = berat bersih per porsi bahan kelompok itu. Standar = standar porsi Juknis MBG 2026 (Gambar 11–17), dirata-rata tertimbang jumlah PM tiap porsi, dalam gram bahan yang dipakai di menu (mis. beras 50 g, ayam 40 g, tempe 50 g, tahu 110 g, sayur 100 g, minyak 5 g per satuan penukar); toleransi ±10%. Bumbu dan gula tidak dihitung. + = tidak ada di standar kelompok itu. ${KODE_KET}</div>`;

    const notes = (state.catatan || '').split('\n').map(s => s.trim()).filter(Boolean);
    while (notes.length < 5) notes.push('');
    const tabF = `<div class="doc-sec"><h4>F.&nbsp; CATATAN</h4></div>
      <table><colgroup><col style="width:6%"><col></colgroup><tbody>${notes.map((n, i) => `<tr><td class="c">${i + 1}</td><td>${esc(n)}</td></tr>`).join('')}</tbody></table>`;

    const dots = '(..................................)';
    const t = d.ttd;
    const names = [t[0].nama || id.pic || dots];
    const ttd = `<div class="doc-ttd"><div class="place">${esc(d.tempat)}${d.tempat ? ', ' : ''}${esc(tanggalTtd(id.tanggal))}</div>
      ${t.slice(0, 1).map((x, i) => `<div><div class="t">${esc(x.judul)}</div><div class="j">${esc(x.jabatan || '........................')}</div>${x.sig ? `<img class="sig" src="${esc(x.sig)}" alt="Tanda tangan">` : ''}<div class="n">${esc(names[i])}</div>${x.str ? `<div class="s">STR: ${esc(x.str)}</div>` : ''}</div>`).join('')}</div>
      <p class="doc-disc">${esc(DISCLAIMER)}</p>`;

    const dPm = donutPm(c);
    const gPm = dPm ? `<div class="doc-chart"><div class="doc-chart-t">Komposisi penerima manfaat per kelompok sasaran</div>${svgImg(dPm, 700, 230, 'Grafik penerima manfaat')}</div>` : '';
    const gAkg = c.rows.some(r => r.nama) ? chartBlock('Grafik % AKG terpenuhi per porsi', chartAkg(c), 'Batang = % AKG sehari yang terpenuhi satu porsi; area hijau = rentang target Tabel 2 Juknis.') : '';
    const gStd = c.rows.some(r => r.nama) ? chartBlock('Grafik kesesuaian standar porsi Juknis (% dari standar)', chartStd(c), 'Garis putus-putus = 100% standar; area hijau = sesuai (90–110%). Tanda › = melebihi skala grafik.') : '';
    return `<section class="page${sub ? ' page-new' : ''}">${head}${ident}${tabA}${gPm}${bahanTab('besar', 'B', esc(kelompok('besar')))}${bahanTab('kecil', 'C', esc(kelompok('kecil')))}</section>
      <section class="page">${tabD}${tabE}${gAkg}${tabE2}${state.dok && state.dok.stdPdf === false ? '' : tabE3 + gStd}<div class="keep-together">${tabF}${ttd}</div></section>
      ${sub ? '' : lampiranGiziHtml(c)}
      ${state.dok && state.dok.lampiranSekolah === false ? '' : lampiranSekolahHtml(c)}`;
  }

  // perkecil halaman A4 agar pas selebar layar (HP/tablet), tanpa geser ke samping
  function fitPreview() {
    const box = document.querySelector('.preview-scroll');
    if (!box || $('#preview').hidden) return;
    const avail = box.clientWidth - 24;
    document.querySelectorAll('#docPreview .page').forEach(p => {
      p.style.zoom = '';
      const w = p.getBoundingClientRect().width;
      const z = Math.min(1, avail / w);
      p.style.zoom = z < 1 ? String(Math.floor(z * 1000) / 1000) : '';
    });
  }
  function openPreview() {
    closeSheet();
    $('#docPreview').innerHTML = docHtml();
    $('#preview').hidden = false;
    document.body.style.overflow = 'hidden';
    fitPreview();
    $('#btnPrint').focus();
  }
  function openSheet() {
    document.body.classList.add('sheet-open');
    $('#sheetBackdrop').hidden = false;
    $('#btnGizi').setAttribute('aria-expanded', 'true');
  }
  function closeSheet() {
    document.body.classList.remove('sheet-open');
    $('#sheetBackdrop').hidden = true;
    $('#btnGizi').setAttribute('aria-expanded', 'false');
  }
  function closePreview() {
    $('#preview').hidden = true;
    document.body.style.overflow = '';
  }
  // judul dokumen di kaki halaman cetak (kiri); nomor halaman di kanan diatur di styles.css
  function setPageCss() {
    let el = document.getElementById('pageCss');
    if (!el) { el = document.createElement('style'); el.id = 'pageCss'; document.head.appendChild(el); }
    const judul = String(state.dok.judul || '').replace(/["\\\n]/g, ' ');
    el.textContent = `@page { @bottom-left { content: "${judul}"; font: italic 7pt Arial, "Liberation Sans", sans-serif; color: #333; vertical-align: top; padding-top: 3mm; } `
      + `@bottom-center { content: "${CREDIT}"; font: 6pt Arial, "Liberation Sans", sans-serif; color: #8c8c8c; vertical-align: bottom; padding-bottom: 2mm; } }`;
  }
  function doPrint() {
    if (window.GIZI_PREVIEW) { toast('Cetak / simpan PDF aktif setelah aplikasi dipasang di Netlify.'); return; }
    $('#printRoot').innerHTML = docHtml();
    setPageCss();
    const old = document.title;
    document.title = `TakarGizi ${nomorDok()}`;
    window.print();
    setTimeout(() => { document.title = old; }, 500);
  }

  /* ---------- PDF A4 (sama persis di HP, tablet, dan komputer) ----------
     Lembar dirender dengan lebar kertas tetap (bukan lebar layar), dipotong per halaman A4
     di batas baris tabel, judul kolom diulang bila tabel bersambung, lalu disimpan sebagai PDF. */
  const libCache = {};
  function loadLib(src) {
    if (!libCache[src]) libCache[src] = new Promise((ok, fail) => {
      const s = document.createElement('script');
      const CDN = { 'vendor/jspdf.umd.min.js': 'https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js', 'vendor/html2canvas.min.js': 'https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js', 'vendor/exceljs.min.js': 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js' };
      s.src = src; s.onload = ok;
      s.onerror = () => {
        const alt = CDN[src.split('?')[0]];
        if (alt && s.src.indexOf(alt) < 0) { const t = document.createElement('script'); t.src = alt; t.onload = ok; t.onerror = () => { delete libCache[src]; fail(new Error('Gagal memuat ' + src + ' (cek folder vendor di GitHub)')); }; document.head.appendChild(t); return; }
        delete libCache[src]; fail(new Error('Gagal memuat ' + src));
      };
      document.head.appendChild(s);
    });
    return libCache[src];
  }
  const PX_MM = 96 / 25.4;
  const PDF_FMT = {
    portrait: { w: 210, h: 297, mt: 11, mr: 12, mb: 14, ml: 12 },
    landscape: { w: 297, h: 210, mt: 9, mr: 10, mb: 12, ml: 10 },
  };
  function sliceSection(sec, contentHpx) {
    const top0 = sec.getBoundingClientRect().top;
    const rel = el => { const r = el.getBoundingClientRect(); return { t: r.top - top0, b: r.bottom - top0 }; };
    const total = sec.scrollHeight;
    const cands = new Set();
    const keeps = [...sec.querySelectorAll('.keep-together')].map(rel);
    sec.querySelectorAll('.doc-sec, .keep-together, .lamp-block, .doc-note, .doc-notes, .doc-ttd, .doc-chart, .doc-split .sn-row, .doc-split .sn-p, .doc-split .sn-h').forEach(el => cands.add(Math.round(rel(el).t)));
    sec.querySelectorAll('.doc-chart').forEach(el => cands.add(Math.round(rel(el).b)));
    sec.querySelectorAll('tbody tr').forEach(tr => {
      const y = Math.ceil(rel(tr).b) + 1; // +1 px: garis bawah baris ikut tercetak saat tabel bersambung
      // jangan memotong di dalam blok catatan + tanda tangan bila blok itu muat satu halaman
      if (keeps.some(k => y > k.t + 1 && y < k.b - 1 && k.b - k.t <= contentHpx)) return;
      cands.add(y);
    });
    const tables = [...sec.querySelectorAll('table')].map(t => {
      const th = t.querySelector('thead');
      return { ...rel(t), head: th ? rel(th) : null };
    });
    const list = [...cands].filter(y => y > 0 && y < total).sort((a, b) => a - b);
    const slices = [];
    let start = 0;
    while (start < total - 2) {
      // tabel yang bersambung dari halaman sebelumnya: ulang judul kolomnya
      const cont = slices.length ? tables.find(t => t.head && t.head.b <= start + 1 && t.b > start + 2) : null;
      const headH = cont ? cont.head.b - cont.head.t : 0;
      const limit = start + contentHpx - headH;
      let end;
      if (total <= limit) end = total;
      else {
        const ok = list.filter(y => y > start + 40 && y <= limit);
        end = ok.length ? ok[ok.length - 1] : limit;
      }
      slices.push({ start, end, head: cont ? cont.head : null });
      start = end;
    }
    return slices;
  }
  // paket data tersembunyi untuk aplikasi lain (Produksi, dst.) — standar SPPGDATA
  // Rincian kebutuhan bahan per sekolah/pos untuk paket PDF (sama dengan lampiran PDF): dibaca aplikasi Produksi (Persiapan)
  function perSekolahPaket(c, r1) {
    const D = dataPerSekolah(c);
    if (!D.bahan.length || !D.pos.length) return null;
    return { sumber: D.dariMpm ? 'MPM' : 'sasaran', satuan: 'kg kotor + buffer',
      bahan: D.bahan.map(r => r.nama),
      pos: D.pos.map(p => ({ nama: p.nama, ket: p.ket || '', besar: p.besar, kecil: p.kecil,
        kg: D.bahan.map(r => r1(D.kg(r, p))),
        pcs: D.bahan.map(r => { const pc = D.pcsOf(r); return pc ? Math.round(pc.besar * p.besar + pc.kecil * p.kecil) : null; }) })) };
  }
  function paketTakarGizi() {
    try {
      const c = calc(), id = state.identitas, r1 = v => (v == null || !isFinite(v) ? null : Math.round(v * 100) / 100);
      const sisi = p => p ? { bersih_g: r1(p.Hg != null ? p.Hg : p.H), kotor_g: r1(p.J), kg: r1(p.L), kg_buffer: r1(p.N) } : null;
      const P = { format: 'TAKARGIZI', versi: 1, sppg: state.dok && state.dok.kop1 || '', id_sppg: 'L2XASFSF', dibuat: new Date().toISOString(),
        nomor: nomorDok(), tanggal: id.tanggal || '', menu: id.menu || '', penyusun: id.pic || '',
        sumber: state.mpm ? [{ format: 'MPM-KESAMBI', tanggal: state.mpm.tanggal, dibuat: state.mpm.dibuat }] : [],
        data: { porsi: { kecil: c.pm.kecil, besar: c.pm.besar, total: c.total },
          menu_item: String(id.menu || '').split(/[,;\n]+/).map(s => s.trim()).filter(Boolean),
          bahan: c.rows.filter(r => r.nama).map(r => ({ nama: r.nama, kode: r.kode || '', kelompok: kelPangan(r.tkpi, r.nama) || '', kecil: sisi(r.kecil), besar: sisi(r.besar) })),   /* kelompok: tambahan 7 Des 2026 (opsional) */
          per_sekolah: perSekolahPaket(c, r1),
          /* tambahan 8 Des 2026 (opsional): menu B3 / alergi / kurangan menu; data di atas = menu utama saja */
          menu_khusus: KHUSUS.filter(m => mk()[m].on).map(m => denganMenu(m, () => { const cm = calc(); return { jenis: m, nama: MENU_NAMA[m], menu: mk()[m].menu || '',
            keterangan: m === 'alergi' ? (mk().alergi.jenis || '') : m === 'kurang' ? mk().kurang.rinci.filter(x => x.sekolah).map(x => x.sekolah + (x.ket ? ' (' + x.ket + ')' : '')).join('; ') : '',
            porsi: { kecil: cm.pm.kecil, besar: cm.pm.besar, total: cm.total },
            bahan: cm.rows.filter(r => r.nama).map(r => ({ nama: r.nama, kode: r.kode || '', kelompok: kelPangan(r.tkpi, r.nama) || '', kecil: sisi(r.kecil), besar: sisi(r.besar) })),
            per_sekolah: perSekolahPaket(cm, r1) }; })) } };
      return 'SPPGDATA:' + btoa(unescape(encodeURIComponent(JSON.stringify(P)))) + ':SPPGEND';
    } catch (e) { console.error(e); return ''; }
  }
  async function exportPdf(btn, opt) {
    if (mk().aktif !== 'utama') gantiMenu('utama');
    if (window.GIZI_PREVIEW) { toast('Unduh PDF aktif setelah aplikasi dipasang di Netlify.'); return; }
    const buttons = [btn].filter(Boolean);
    const label = btn ? btn.textContent : '';
    buttons.forEach(b => { b.disabled = true; b.textContent = 'Menyiapkan PDF…'; });
    const stage = document.createElement('div');
    stage.className = 'pdf-stage';
    try {
      await Promise.all([loadLib('vendor/html2canvas.min.js'), loadLib('vendor/jspdf.umd.min.js')]);
      stage.innerHTML = docHtml();
      document.body.appendChild(stage);
      // gabungkan halaman tegak yang berurutan supaya sisa halaman tidak kosong; pemotongan per A4 diatur di bawah
      let prev = null;
      [...stage.querySelectorAll('section.page')].forEach(sec => {
        const land = sec.classList.contains('page-land');
        if (prev && !land && !sec.classList.contains('page-new')) { while (sec.firstChild) prev.appendChild(sec.firstChild); sec.remove(); }
        else prev = land ? null : sec;
      });
      if (document.fonts && document.fonts.ready) await document.fonts.ready;
      await Promise.all([...stage.querySelectorAll('img')].map(img => (img.complete ? 0 : new Promise(r => { img.onload = img.onerror = r; }))));
      const { jsPDF } = window.jspdf;
      const pages = [];
      for (const sec of stage.querySelectorAll('section.page')) {
        const f = sec.classList.contains('page-land') ? PDF_FMT.landscape : PDF_FMT.portrait;
        const cw = f.w - f.ml - f.mr, ch = f.h - f.mt - f.mb;
        sec.style.width = cw + 'mm';
        // isi yang hanya sedikit melewati satu halaman diperkecil (maks. 12%) agar tidak menyisakan halaman hampir kosong
        const full = sec.scrollHeight;
        const shrink = full > ch * PX_MM && full <= ch * PX_MM * 1.12 ? (ch * PX_MM) / full : 1;
        const contentHpx = (ch * PX_MM) / shrink;
        const slices = sliceSection(sec, contentHpx);
        // batas kanvas iPhone/iPad (~16 juta piksel): turunkan resolusi bila lembar sangat panjang
        const iOS = /iPhone|iPad|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
        const scale = Math.max(iOS ? 0.6 : 1, Math.min(iOS ? 1.5 : 2.2, Math.sqrt((iOS ? 4e6 : 14e6) / (sec.offsetWidth * sec.scrollHeight))));
        const canvas = await window.html2canvas(sec, { scale, backgroundColor: '#ffffff', logging: false, useCORS: true, windowWidth: Math.max(1200, sec.scrollWidth + 40) });
        const k = canvas.width / sec.offsetWidth;
        slices.forEach(s => {
          const pc = document.createElement('canvas');
          pc.width = canvas.width;
          pc.height = Math.ceil(contentHpx * k);
          const g = pc.getContext('2d');
          g.fillStyle = '#fff'; g.fillRect(0, 0, pc.width, pc.height);
          let y = 0;
          if (s.head) {
            const hh = (s.head.b - s.head.t) * k;
            g.drawImage(canvas, 0, s.head.t * k, canvas.width, hh, 0, 0, canvas.width, hh);
            y = hh;
          }
          const sh = (s.end - s.start) * k;
          g.drawImage(canvas, 0, s.start * k, canvas.width, sh, 0, y, canvas.width, sh);
          pages.push({ f, img: pc.toDataURL('image/jpeg', 0.92), cw, ch, shrink });
          pc.width = pc.height = 0;
        });
        canvas.width = canvas.height = 0; // lepaskan memori (penting di iPhone)
      }
      const pdf = new jsPDF({ unit: 'mm', format: 'a4', orientation: pages[0].f === PDF_FMT.landscape ? 'landscape' : 'portrait', compress: true });
      const judul = String(state.dok.judul || '');
      pages.forEach((p, i) => {
        const orient = p.f === PDF_FMT.landscape ? 'landscape' : 'portrait';
        if (i) pdf.addPage('a4', orient);
        pdf.addImage(p.img, 'JPEG', p.f.ml + (p.cw - p.cw * p.shrink) / 2, p.f.mt, p.cw * p.shrink, p.ch, undefined, 'FAST');
        pdf.setFont('helvetica', 'italic'); pdf.setFontSize(7); pdf.setTextColor(51);
        const fy = p.f.h - p.f.mb + 5;
        pdf.text(judul, p.f.ml, fy, { maxWidth: p.cw - 35 });
        pdf.text(`Halaman ${i + 1} dari ${pages.length}`, p.f.w - p.f.mr, fy, { align: 'right' });
        pdf.setFont('helvetica', 'normal'); pdf.setFontSize(6); pdf.setTextColor(140);
        pdf.text(CREDIT, p.f.w / 2, fy + 3.6, { align: 'center' });
      });
      const nama = namaFile();
      pdf.setProperties({ title: nama, author: 'anton_tubagus', creator: 'TakarGizi · © 2026 anton_tubagus' , subject: paketTakarGizi() });
      const blobPdf = pdf.output('blob');
      if (opt && opt.kembali) return { blob: blobPdf, nama: nama + '.pdf', halaman: pages.length };
      await simpanFile(blobPdf, nama + '.pdf', 'application/pdf', opt && opt.share ? captionWA(calc()) : null);
      if (!(opt && opt.share)) toast(`PDF A4 siap (${pages.length} halaman).`);
    } catch (e) {
      console.error(e);
      if (opt && opt.kembali) throw new Error((e && e.message) || String(e));
      toast('PDF gagal dibuat: ' + ((e && e.message) || e));
    } finally {
      stage.remove();
      buttons.forEach(b => { b.disabled = false; b.textContent = label; });
    }
  }


  /* ---------- simpan / bagikan file (HP: lewat menu bagikan; laptop: unduh) ---------- */
  const diHP = () => document.body.classList.contains('hp') || /iPhone|iPad|Android/i.test(navigator.userAgent);
  async function simpanFile(blob, nama, tipe, teks) {
    const file = (() => { try { return new File([blob], nama, { type: tipe }); } catch (e) { return null; } })();
    if ((teks || diHP()) && file && navigator.canShare && navigator.canShare({ files: [file] })) {
      try { await navigator.share(teks ? { files: [file], text: teks, title: nama } : { files: [file], title: nama }); return; }
      catch (e) { if (e && e.name === 'AbortError') return; }
    }
    if (teks) { try { await navigator.clipboard.writeText(teks); toast('Caption disalin. File diunduh — lampirkan di WhatsApp lalu tempel caption.'); } catch (e) {} }
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a'); a.href = url; a.download = nama; a.rel = 'noopener';
    document.body.appendChild(a); a.click(); a.remove();
    if (diHP()) setTimeout(() => { try { window.open(url, '_blank'); } catch (e) {} }, 600);
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  }
  function captionWA(c) {
    const id = state.identitas, L = [];
    const g1 = n => (n == null || Number.isNaN(n)) ? '-' : fmt(n, Math.abs(n) < 10 ? 1 : 0);
    L.push('*LAPORAN TAKARGIZI*', `📅 ${tanggalPanjang(id.tanggal)}`);
    L.push(`🍽️ *Menu:* ${String(id.menu || '').trim() || '-'}`);
    const akg = g => { const v = (c.verif && c.verif[g]) || []; return v.length ? [`• Energi: ${fmt(v[0].total, 0)} kkal`, `• Protein: ${fmt(v[1].total, 1)} g`, `• Lemak: ${fmt(v[2].total, 1)} g`, `• Karbohidrat: ${fmt(v[3].total, 1)} g`, `• Serat: ${fmt(v[4].total, 1)} g`].join('\n') : '• -'; };
    L.push('', '*Nilai gizi per porsi*');
    if (c.pm.besar > 0) L.push('*Porsi besar*', akg('besar'));
    if (c.pm.kecil > 0) L.push('*Porsi kecil*', akg('kecil'));
    const rows = (c.rows || []).filter(r => r.nama);
    if (rows.length) {
      L.push('', '*Bahan (gram bersih per porsi besar / kecil · total kebutuhan termasuk buffer)*');
      rows.slice(0, 15).forEach((r, i) => { const kg = (r.besar.N || 0) + (r.kecil.N || 0); L.push(`${i + 1}. ${String(r.nama).split(',')[0].trim()}: ${g1(r.besar.H)} / ${g1(r.kecil.H)} g · *total ${fmt(kg, kg < 10 ? 2 : 1)} kg*`); });
      if (rows.length > 15) L.push(`+${rows.length - 15} bahan lainnya (lihat PDF)`);
    }
    const MK = mk();
    KHUSUS.filter(m => MK[m].on).forEach(m => {
      const cc = denganMenu(m, calc), rr = (cc.rows || []).filter(r => r.nama);
      const judul = m === 'b3' ? '*Menu B3*' : m === 'kurang' ? '*Kurangan menu*' : `*Menu alergi${MK.alergi.jenis ? ' ' + MK.alergi.jenis.toLowerCase() : ''}*`;
      L.push('', `${judul} (${fmt(cc.total, 0)} PM)`, `🍽️ ${MK[m].menu || '-'}`);
      rr.slice(0, 8).forEach((r, i) => { const kg = (r.besar.N || 0) + (r.kecil.N || 0); L.push(`${i + 1}. ${String(r.nama).split(',')[0].trim()}: *${fmt(kg, kg < 10 ? 2 : 1)} kg*`); });
    });
    L.push('', `✍️ ${id.pic || '-'}`);
    let t = L.join('\n');
    if (t.length > 1000) t = t.slice(0, 990) + '…';
    return t;
  }
  window.TG_bagikanWA = () => exportPdf(null, { share: true });
  window.TG_unduhPdf = () => exportPdf(null);
  window.TG_unduhExcel = () => exportExcel(null);


  /* nama file jelas: "TakarGizi Jumat 4 Desember 2026 - SITI AMINAH" */
  function namaFile() {
    const id = state.identitas;
    const nm = `TakarGizi ${tanggalPanjang(id.tanggal)}${id.pic ? ' - ' + String(id.pic).trim() : ''}`;
    return nm.replace(/[\\/:*?"<>|]/g, '-').replace(/\s+/g, ' ').trim().slice(0, 120);
  }
  /* ---------- TARIK DATA: PDF + arsip Google Drive (pola MPM) + bagikan WhatsApp ---------- */
  const GS_URL = () => String(window.TG_GS_URL || 'https://script.google.com/macros/s/AKfycbyjqEOU67BNQu718s4tUb9WSlStzZWcvdoFOXuxzfL8YW3i_jGxjYiNu6efds5SEGTl/exec').trim(); // Apps Script mandiri TakarGizi (isi di config.js)
  const b64Blob = blob => new Promise((ok, no) => { const f = new FileReader(); f.onload = () => ok(String(f.result).split(',')[1]); f.onerror = no; f.readAsDataURL(blob); });
  function dlgTarik(html) {
    document.querySelectorAll('.tg-dlg').forEach(x => x.remove());
    const m = document.createElement('div'); m.className = 'tg-dlg'; m.innerHTML = `<div class="tg-dlg-box">${html}</div>`;
    document.body.appendChild(m); return m;
  }
  const FOLDER_BAWAAN = 'https://drive.google.com/drive/folders/1C_N9B3BEDqw7BZnYgfEAKJ8nkyP8gWSc';
  const PUSAT = () => (window.FolderPusat && FolderPusat.link('takargizi')) || ''; // FOLDER-PUSAT
  const FOLDER = () => { if (PUSAT()) return PUSAT(); try { return localStorage.getItem('tg-folder') || FOLDER_BAWAAN; } catch (e) { return FOLDER_BAWAAN; } };
  function tarikData() {
    if (mk().aktif !== 'utama') gantiMenu('utama');
    if (!cekWajib()) { toast('Isi nama penyusun dan tanda tangan dulu.'); return; }
    const c = calc();
    if (!c.rows.some(r => r.nama)) { toast('Isi bahan dulu sebelum menarik data.'); return; }
    const m = dlgTarik(`<h3>Tarik data laporan</h3>
      <div class="tg-note">Setelah kamu menyetujui <b>tarik data</b>, laporan PDF otomatis <b>terekap ke Google Drive</b>.<br>Kalau ada perbaikan, lakukan <b>tarik data ulang</b> — sistem hanya mengambil <b>laporan terakhir</b> yang diinput (versi sebelumnya diberi label ARSIP).</div>
      <div class="tg-file">📄 ${esc(namaFile())}.pdf</div>
      ${GS_URL() ? '<label class="tg-ck"><input type="checkbox" id="tgAr" checked> Arsipkan ke Google Drive</label>' : '<div class="tg-st no"><b>Google Drive belum disambungkan</b><small>Isi TG_GS_URL di config.js dengan URL Apps Script TakarGizi.</small></div><input type="checkbox" id="tgAr" hidden>'}
      <details class="tg-link"><summary>📁 Folder Google Drive tujuan ${PUSAT() ? '🔒 diatur oleh Kepala SPPG' : (FOLDER() === FOLDER_BAWAAN ? '(bawaan)' : '')}</summary>
        <input type="url" id="tgUrl" readonly style="background:#f3f4f6" value="${esc(FOLDER())}">
        <small>${PUSAT() ? '📁 ' + esc(FolderPusat.nama('takargizi') || 'Folder Drive') + ' · diambil otomatis dari Agen Rekap' : 'Folder belum diterima dari Kepala SPPG (periksa internet); sementara memakai folder terakhir.'}</small>
        <button type="button" class="btn ghost" id="tgUrlSave" hidden>Simpan folder</button></details>
      <label class="tg-ck"><input type="checkbox" id="tgDl"${GS_URL() ? '' : ' checked'}> Unduh PDF ke perangkat ini</label>
      <div class="tg-act"><button type="button" class="btn ghost" data-x>Batal</button><button type="button" class="btn primary" id="tgGo">Setuju &amp; tarik data</button></div>`);
    m.querySelector('[data-x]').onclick = () => m.remove();
    m.querySelector('#tgUrlSave').onclick = () => {
      const v = m.querySelector('#tgUrl').value.trim();
      if (v && !/drive\.google\.com\/.*folders\/[-\w]{20,}/.test(v)) { toast('Tempel link folder Google Drive (…/drive/folders/…)'); return; }
      try { v && v !== FOLDER_BAWAAN ? localStorage.setItem('tg-folder', v) : localStorage.removeItem('tg-folder'); } catch (e) {}
      toast(v && v !== FOLDER_BAWAAN ? 'Folder Drive tersimpan.' : 'Kembali ke folder bawaan.'); m.remove(); tarikData();
    };
    m.querySelector('#tgGo').onclick = async () => {
      const ar = m.querySelector('#tgAr').checked, dl = m.querySelector('#tgDl').checked;
      m.querySelector('.tg-act').innerHTML = '<div class="tg-busy">Menyiapkan PDF…</div>';
      let hasil = null, err = '', AJ = null, AE = '';
      try { hasil = await exportPdf(null, { kembali: true }); } catch (e) { err = e.message; }
      if (!hasil) { m.remove(); toast('PDF gagal dibuat. ' + err); return; }
      if (ar) {
        m.querySelector('.tg-busy').textContent = 'Mengunggah ke Google Drive…';
        try {
          const id = state.identitas;
          const r = await (await fetch(GS_URL(), { method: 'POST', body: JSON.stringify({ aksi: 'unggah_app', app: 'TAKARGIZI', tanggal: id.tanggal, petugas: id.pic || '', label: tanggalPanjang(id.tanggal).split(',')[0], folder: FOLDER(), data: await b64Blob(hasil.blob) }) })).json();
          if (!r.ok) throw new Error(r.pesan || r.err || 'Gagal'); AJ = r.data;
        } catch (e) { AE = !navigator.onLine ? 'tidak ada sinyal' : (e instanceof TypeError ? 'koneksi ke Google gagal' : e.message); }
      }
      if (dl) await simpanFile(hasil.blob, hasil.nama, 'application/pdf', null);
      m.remove(); hasilTarik(hasil, ar, AJ, AE, dl);
    };
  }
  function hasilTarik(h, ar, AJ, AE, dl) {
    const teks = captionWA(calc());
    const st = [];
    if (ar) st.push(AJ ? `<div class="tg-st ok"><b>✓ Terekap ke Google Drive</b><small>${esc(AJ.nama)}${AJ.diarsip ? `<br>${AJ.diarsip} versi lama diberi label ARSIP` : ''}</small>${AJ.url ? `<a href="${esc(AJ.url)}" target="_blank" rel="noopener">Buka di Drive ↗</a>` : ''}</div>`
      : `<div class="tg-st no"><b>✕ Belum terekap ke Google Drive</b><small>${esc(AE)}. Coba tarik data lagi saat ada sinyal.</small></div>`);
    if (dl) st.push(`<div class="tg-st ok"><b>✓ PDF diunduh</b><small>${esc(h.nama)}</small></div>`);
    const m = dlgTarik(`<h3>Laporan siap</h3>${st.join('')}
      <label class="tg-lbl">Caption WhatsApp (${teks.length} karakter)</label><textarea class="tg-cap" readonly>${esc(teks)}</textarea>
      <div class="tg-act col"><button type="button" class="btn tg-wa" id="tgWA">Bagikan PDF + caption ke grup WhatsApp</button>
      <div class="tg-row"><button type="button" class="btn ghost" id="tgCopy">Salin caption</button><button type="button" class="btn ghost" data-x>Tutup</button></div></div>`);
    m.querySelector('[data-x]').onclick = () => m.remove();
    m.querySelector('#tgCopy').onclick = async () => { try { await navigator.clipboard.writeText(teks); toast('Caption disalin.'); } catch (e) { toast('Gagal menyalin.'); } };
    m.querySelector('#tgWA').onclick = () => simpanFile(h.blob, h.nama, 'application/pdf', teks);
  }
  window.TG_tarikData = tarikData;

  /* ---------- export Excel ---------- */
  async function exportExcel(btn) {
    if (mk().aktif !== 'utama') gantiMenu('utama');
    if (window.GIZI_PREVIEW) { toast('Unduh Excel aktif setelah aplikasi dipasang di Netlify.'); return; }
    if (!window.ExcelJS) { try { delete libCache['vendor/exceljs.min.js']; await loadLib('vendor/exceljs.min.js'); } catch (e) { toast('Modul Excel gagal dimuat: ' + e.message); return; } }
    const buttons = [$('#btnExcel'), $('#btnExcelM')];
    buttons.forEach(b => { b.disabled = true; });
    try {
      const c = calc();
      const wb = new ExcelJS.Workbook();
      wb.creator = 'TakarGizi · anton_tubagus';
      await siapkanLogoExcel();
      buildSheetCetak(wb, c);
      buildSheetGizi(wb, c);
      const buf = await wb.xlsx.writeBuffer();
      const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      await simpanFile(blob, namaFile() + '.xlsx', blob.type, null);
      toast('Excel siap');
    } catch (e) {
      console.error(e);
      toast('Excel gagal dibuat: ' + e.message);
    } finally {
      buttons.forEach(b => { b.disabled = false; });
    }
  }

  function buildSheetCetak(wb, c) {
    const ws = wb.addWorksheet('Lembar Cetak', { views: [{ showGridLines: false }] });
    const W = [5, 23, 10.5, 8, 10.5, 9, 12, 8.5, 12.5];
    ws.columns = W.map(w => ({ width: w }));
    const F = (o = {}) => ({ name: 'Arial', size: 9.5, ...o });
    const line = { style: 'thin', color: { argb: 'FF7F7F7F' } };
    const BOX = { top: line, left: line, bottom: line, right: line };
    const HEAD = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE3E3E3' } };
    const SUB = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF3F3F3' } };
    const AL = (h, wrap = true, indent = 0) => ({ horizontal: h, vertical: 'middle', wrapText: wrap, indent });
    const NUM1 = '#,##0.0', NUM2 = '#,##0.00', INT = '#,##0;-#,##0;"–"', PCT = '0%';
    let r = 1;
    const col = i => String.fromCharCode(64 + i);
    function cell(addr, v, o = {}) {
      const x = ws.getCell(addr);
      x.value = v === undefined || v === null || Number.isNaN(v) ? null : v;
      x.font = F(o.font);
      x.alignment = o.al || AL('left', true, 1);
      if (o.fmt) x.numFmt = o.fmt;
      if (o.box) x.border = BOX;
      if (o.fill) x.fill = o.fill;
      return x;
    }
    function m(c1, c2, row, v, o = {}) {
      if (c1 !== c2) ws.mergeCells(`${col(c1)}${row}:${col(c2)}${row}`);
      for (let i = c1; i <= c2; i++) {
        const x = ws.getCell(`${col(i)}${row}`);
        if (o.box) x.border = BOX;
        if (o.fill) x.fill = o.fill;
      }
      return cell(`${col(c1)}${row}`, v, o);
    }
    // --- pengatur halaman: catat tinggi baris yang terpakai, pindah halaman sebelum blok terpotong ---
    const sheetPt = W.reduce((a, w) => a + w * 7 + 5, 0) * 0.75;           // lebar sheet (pt)
    const scale = Math.min(1, ((8.27 - 1.2) * 72) / sheetPt);             // skala fit-to-width A4
    const CAP = ((11.69 - 0.55 - 0.6) * 72 / scale) * 0.93;               // tinggi muat per halaman (pt)
    let used = 0;
    const h = (row, ht) => { ws.getRow(row).height = ht; used += ht; };
    const pageBreak = () => { ws.getRow(r - 1).addPageBreak(); used = 0; };
    const need = ht => { if (used > 0 && used + ht > CAP) { pageBreak(); return true; } return false; };
    const lines = (text, chars) => Math.max(1, Math.ceil(String(text || '').length / chars));
    const nameH = t => 16 + (lines(t, 22) - 1) * 11;
    const sec = (text, right) => {
      if (right) { m(1, 6, r, text, { font: { bold: true, size: 10.5 }, al: AL('left') }); m(7, 9, r, right, { font: { italic: true, size: 8.5 }, al: AL('right', false) }); }
      else m(1, 9, r, text, { font: { bold: true, size: 10.5 }, al: AL('left') });
      h(r, 20); r++;
    };
    const header = (cols, ht = 34) => {
      cols.forEach(([a, b, t]) => m(a, b, r, t, { font: { bold: true, size: 8.5 }, al: AL('center'), box: true, fill: HEAD }));
      h(r, ht); r++;
    };
    const note = t => { m(1, 9, r, t, { font: { italic: true, size: 8, color: { argb: 'FF404040' } }, al: AL('left', false) }); h(r, 13); r++; };
    const gap = () => { h(r, 8); r++; };

    const d = state.dok, id = state.identitas;
    const kopRow = r;
    [[d.kop1, 13], [d.kop2, 12]].filter(([t]) => t).forEach(([t, sz]) => { m(1, 9, r, t, { font: { bold: true, size: sz }, al: AL('center') }); h(r, 22); r++; });
    if (d.logo && (logoDataUrl || /^data:/.test(d.logo))) {
      try {
        const imgId = wb.addImage({ base64: logoDataUrl || d.logo, extension: 'png' });
        ws.addImage(imgId, { tl: { col: 0.05, row: kopRow - 1 + 0.2 }, ext: { width: 38, height: 38 }, editAs: 'oneCell' });
        if (r - kopRow < 2) { h(r, 22); r++; }
      } catch (e) { /* logo dilewati */ }
    }
    for (let i = 1; i <= 9; i++) ws.getCell(`${col(i)}${r - 1}`).border = { bottom: { style: 'medium', color: { argb: 'FF000000' } } };
    gap();
    m(1, 9, r, d.judul, { font: { bold: true, size: 12 }, al: AL('center') }); h(r, 22); r++;
    gap();
    [['Hari / Tanggal', tanggalPanjang(id.tanggal)], ['Menu', id.menu], ['Penyusun (Ahli Gizi)', id.pic], ['Total Penerima Manfaat', `${fmt(c.total, 0)} PM`],
      ['Nomor Dokumen', nomorDok()], ['Dicetak', waktuCetak()], ['Acuan Perhitungan', ACUAN]]
      .forEach(([k, v]) => { m(1, 2, r, k, { font: { bold: true }, al: AL('left') }); m(3, 9, r, `: ${v || ''}`, { al: AL('left') }); h(r, 16 + (lines(`: ${v || ''}`, 82) - 1) * 12); r++; });
    gap(); gap();

    sec('A.  JUMLAH PENERIMA MANFAAT (PM)');
    header([[1, 1, 'NO'], [2, 2, 'KELOMPOK SASARAN'], [3, 6, 'KELOMPOK PORSI'], [7, 9, 'JUMLAH PENERIMA MANFAAT']], 20);
    state.sasaran.forEach((s, i) => {
      cell(`A${r}`, i + 1, { al: AL('center'), box: true });
      cell(`B${r}`, s.nama, { box: true });
      m(3, 6, r, s.porsi === 'besar' ? 'PORSI BESAR' : 'PORSI KECIL', { al: AL('center'), box: true });
      m(7, 9, r, num(s.jumlah) || 0, { al: AL('center'), box: true, fmt: INT });
      h(r, nameH(s.nama)); r++;
    });
    [['Subtotal Porsi Besar', c.pm.besar, false], ['Subtotal Porsi Kecil', c.pm.kecil, false], ['TOTAL PENERIMA MANFAAT', c.total, true]].forEach(([k, v, b]) => {
      m(1, 6, r, k, { font: { bold: b }, al: AL('right', false, 1), box: true, fill: SUB });
      m(7, 9, r, v, { font: { bold: b }, al: AL('center'), box: true, fill: SUB, fmt: INT });
      h(r, 16); r++;
    });
    gap(); gap();

    const rows = c.rows.filter(x => x.nama);
    const bahanTab = (g, title) => {
      const HDR = [[1, 1, 'NO'], [2, 2, 'BAHAN PANGAN'], [3, 3, 'GRAMASI BERAT BERSIH / PORSI (G)'], [4, 4, 'BDD (%)'], [5, 5, 'BERAT KOTOR / PORSI (G)'], [6, 6, 'JUMLAH PENERIMA MANFAAT'],
        [7, 7, 'TOTAL KEBUTUHAN BERAT KOTOR (KG)'], [8, 8, 'BUFFER (%)'], [9, 9, 'TOTAL BERAT KOTOR + BUFFER (KG)']];
      need(20 + 44 + rows.slice(0, 3).reduce((a, x) => a + nameH(x.nama), 0));
      sec(title, `Jumlah sasaran: ${fmt(c.pm[g], 0)} PM`);
      header(HDR, 44);
      rows.forEach((x, i) => {
        if (need(nameH(x.nama))) header(HDR, 44);   // tabel berlanjut: ulangi judul kolom
        const p = x[g];
        cell(`A${r}`, i + 1, { al: AL('center'), box: true });
        cell(`B${r}`, x.nama + (x.split ? ' *' : ''), { box: true });
        cell(`C${r}`, p.H, { al: AL('right', false, 1), box: true, fmt: NUM1 });
        cell(`D${r}`, x.I, { al: AL('center'), box: true, fmt: PCT });
        cell(`E${r}`, p.J, { al: AL('right', false, 1), box: true, fmt: NUM1 });
        cell(`F${r}`, p.K, { al: AL('right', false, 1), box: true, fmt: INT });
        cell(`G${r}`, p.L, { al: AL('right', false, 1), box: true, fmt: NUM2 });
        cell(`H${r}`, p.M, { al: AL('center'), box: true, fmt: xlPct(p.M) });
        cell(`I${r}`, p.N, { font: { bold: true }, al: AL('right', false, 1), box: true, fmt: NUM2 });
        h(r, nameH(x.nama)); r++;
      });
      const names = state.sasaran.filter(s => s.porsi === g && s.nama.trim()).map(s => s.nama.trim());
      if (names.length) note(`${PORSI[g]}: ${names.join(', ')}.`);
      if (splitNote().length) {
        if (g === 'besar') note('* Diisi dari total bahan yang dimasak; cara pembaginya dijelaskan di bawah tabel C.');
        else splitNote().concat(metodeNote()).forEach((t, i, arr) => {
          const head = /^Cara menghitung/.test(t), item = /^(•|\d+\.)\s/.test(t);
          if (head) { h(r, 6); r++; }
          m(1, 9, r, t, { font: { bold: head, size: 9, color: { argb: 'FF222222' } }, al: { horizontal: 'left', vertical: 'top', wrapText: true, indent: item ? 1 : 0 } });
          h(r, 11 * lines(t, 150) + 3); r++;
        });
      }
    };
    bahanTab('besar', 'B.  KEBUTUHAN BAHAN — PORSI BESAR');
    gap();
    bahanTab('kecil', 'C.  KEBUTUHAN BAHAN — PORSI KECIL');
    pageBreak();

    sec('D.  REKAP TOTAL KEBUTUHAN BAHAN (GABUNGAN PORSI BESAR + KECIL)');
    const HDR_D = [[1, 1, 'NO'], [2, 2, 'NAMA BAHAN'], [3, 3, 'KODE TKPI'], [4, 5, 'PORSI BESAR (KG)'], [6, 7, 'PORSI KECIL (KG)'], [8, 9, 'TOTAL BERAT KOTOR + BUFFER (KG)']];
    header(HDR_D, 30);
    c.rekap.forEach((e, i) => {
      if (need(nameH(e.nama))) header(HDR_D, 30);
      cell(`A${r}`, i + 1, { al: AL('center'), box: true });
      cell(`B${r}`, e.nama, { box: true });
      cell(`C${r}`, e.kode, { al: AL('center'), box: true });
      m(4, 5, r, e.besar, { al: AL('right', false, 1), box: true, fmt: NUM2 });
      m(6, 7, r, e.kecil, { al: AL('right', false, 1), box: true, fmt: NUM2 });
      m(8, 9, r, e.total, { font: { bold: true }, al: AL('right', false, 1), box: true, fmt: NUM2 });
      h(r, nameH(e.nama)); r++;
    });
    gap();
    need(13 * 4);
    m(1, 9, r, 'Keterangan tabel B, C, dan D:', { font: { bold: true, size: 8, color: { argb: 'FF404040' } }, al: AL('left', false) }); h(r, 13); r++;
    note('•  Gramasi berat bersih = berat bagian yang dapat dimakan per porsi (setelah dikupas/dibersihkan).');
    note('•  Berat kotor/porsi = berat bersih ÷ BDD. Total kebutuhan berat kotor = bahan mentah yang dibeli = berat kotor/porsi × jumlah PM ÷ 1.000.');
    note('•  Buffer = penambahan stok untuk mengganti yang rusak, maks 2,5% (SK Kepala BGN No. 63551/2026); susu dan bumbu basah tanpa penambahan stok. Total berat kotor + buffer = total kebutuhan berat kotor × (1 + buffer %).');
    gap(); gap();

    need(20 + 2 * (16 + 26 + 16 * 5) + 8 + 13);
    sec('E.  VERIFIKASI NILAI GIZI PER PORSI (TARGET TABEL 2 JUKNIS MBG 2026)');
    // satu tabel per porsi (besar lalu kecil) agar semua kolom & satuan muat di lebar A4
    ['besar', 'kecil'].forEach((g, gi) => {
      m(1, 9, r, `${PORSI[g].toUpperCase()}  ·  acuan: ${state.acuan[g]}`, { font: { bold: true, size: 9, color: { argb: g === 'besar' ? 'FF1F5A96' : 'FF8E4A0E' } }, al: AL('left') }); h(r, 16); r++;
      header([[1, 2, 'ZAT GIZI'], [3, 3, 'TOTAL PER PORSI'], [4, 5, 'KEBUTUHAN SEHARI'], [6, 7, 'TARGET PER PORSI'], [8, 8, '% AKG'], [9, 9, 'STATUS']], 26);
      c.verif[g].forEach(x => {
        m(1, 2, r, x.label, { box: true });
        cell(`C${r}`, x.total, { al: AL('right', false, 1), box: true, fmt: `${NUM1} "${x.unit}"` });
        m(4, 5, r, x.ref || null, { al: AL('right', false, 1), box: true, fmt: `#,##0${x.dec ? '.' + '0'.repeat(x.dec) : ''} "${x.unit}"` });
        m(6, 7, r, x.status === 'NA' ? '–' : `${fmt(x.min, x.dec)} – ${fmt(x.max, x.dec)} ${x.unit}`, { al: AL('center', false), box: true });
        cell(`H${r}`, fmtP(pctAkg(x)), { font: { bold: true }, al: AL('center'), box: true });
        cell(`I${r}`, statusText(x.status), { font: { bold: true }, al: AL('center'), box: true });
        h(r, 16); r++;
      });
      if (!gi) gap();
    });
    if (contohE(c.verif.besar[0])) note(contohE(c.verif.besar[0]) + ' Kebutuhan sehari = rata-rata kebutuhan seluruh kelompok porsi itu, ditimbang jumlah PM.');
    note(PCT_KET);
    note(KODE_KET);
    if (minyakNote(c)) note(minyakNote(c));
    gap();

    if (c.kelompok.length) {
      need(20 + 30 + 16 * Math.min(3, c.kelompok.length));
      sec('E.2  VERIFIKASI PER KELOMPOK SASARAN', 'acuan Tabel 2 masing-masing kelompok');
      const HDR_K = [[1, 1, 'NO'], [2, 2, 'KELOMPOK SASARAN'], [3, 3, 'PORSI / PENERIMA MANFAAT'], [4, 4, 'TARGET % AKG'], ...NUTR.map((n, i) => [5 + i, 5 + i, n.key === 'karbo' ? 'KARBO-\nHIDRAT' : i === 0 ? 'ENERGI\n(÷ KEBUTUHAN SEHARI, KKAL)' : n.label.toUpperCase()])];
      header(HDR_K, 46);
      c.kelompok.forEach((k, i) => {
        if (need(16)) header(HDR_K, 46);
        cell(`A${r}`, i + 1, { al: AL('center'), box: true });
        cell(`B${r}`, k.nama, { box: true });
        cell(`C${r}`, `${k.porsi === 'besar' ? 'Besar' : 'Kecil'} · ${fmt(k.pm, 0)}`, { al: AL('center'), box: true });
        cell(`D${r}`, k.waktu === 'pagi' ? '20–25%' : '30–35%', { al: AL('center'), box: true });
        k.st.forEach((x, j) => cell(`${col(5 + j)}${r}`, `${fmtP(k.pct[j])} ${statusText(x)}${j === 0 && k.ref && k.ref[0] ? `\n÷ ${fmt(k.ref[0], 0)} kkal` : ''}`, { font: { bold: true, size: 9 }, al: AL('center'), box: true }));
        h(r, 26); r++;
      });
      note('Angka = % AKG sehari yang terpenuhi satu porsi untuk kelompok itu = zat gizi satu porsi ÷ kebutuhan sehari kelompok itu. ' + contohE2(c));
      gap();
    }

    need(20 + 46 + 16 * 4);
    sec('E.3  KESESUAIAN STANDAR PORSI JUKNIS (BERAT BERSIH PER PORSI)');
    m(1, 2, r, 'KELOMPOK PANGAN', { font: { bold: true, size: 8.5 }, al: AL('center'), box: true, fill: HEAD });
    cell(`C${r}`, 'BAHAN DI MENU', { font: { bold: true, size: 8.5 }, al: AL('center'), box: true, fill: HEAD });
    m(4, 6, r, 'PORSI BESAR', { font: { bold: true, size: 8.5 }, al: AL('center'), box: true, fill: HEAD });
    m(7, 9, r, 'PORSI KECIL', { font: { bold: true, size: 8.5 }, al: AL('center'), box: true, fill: HEAD });
    h(r, 16); r++;
    m(1, 2, r, '', { box: true, fill: HEAD }); cell(`C${r}`, '', { box: true, fill: HEAD });
    ['MENU (G)', 'STANDAR (G)', 'STATUS', 'MENU (G)', 'STANDAR (G)', 'STATUS'].forEach((t, i) => cell(`${col(i + 4)}${r}`, t, { font: { bold: true, size: 8.5 }, al: AL('center'), box: true, fill: HEAD }));
    h(r, 16); r++;
    KEL_PANGAN.forEach(([k, label], i) => {
      const b = c.standar.besar[i], kc = c.standar.kecil[i];
      if (!b.std && !b.akt && !kc.std && !kc.akt) return;
      m(1, 2, r, label, { box: true });
      const bahan = b.bahan === kc.bahan ? b.bahan : [b.bahan, kc.bahan].filter(x => !/^\(contoh/.test(x)).join(' / ') || b.bahan;
      cell(`C${r}`, bahan, { font: { size: 8 }, box: true });
      [[b, 4], [kc, 7]].forEach(([x, c0]) => {
        cell(`${col(c0)}${r}`, x.g, { al: AL('right', false, 1), box: true, fmt: NUM1 });
        cell(`${col(c0 + 1)}${r}`, x.gStd, { al: AL('right', false, 1), box: true, fmt: NUM1 });
        cell(`${col(c0 + 2)}${r}`, statusText(x.st), { font: { bold: true, size: 9 }, al: AL('center'), box: true });
      });
      h(r, 16); r++;
    });
    note('Menu = berat bersih per porsi. Standar = standar porsi Juknis MBG 2026 (Gambar 11–17), rata-rata tertimbang PM, dalam gram bahan yang dipakai; toleransi ±10%. Bumbu dan gula tidak dihitung.');
    gap(); gap();

    const notes = (state.catatan || '').split('\n').map(s => s.trim()).filter(Boolean);
    while (notes.length < 5) notes.push('');
    // catatan + tanda tangan selalu satu halaman
    need(20 + notes.reduce((a, n) => a + 16 + (lines(n, 95) - 1) * 12, 0) + 16 + 16 + 16 + 14 + 64 + 16);
    sec('F.  CATATAN');
    notes.forEach((n, i) => { cell(`A${r}`, i + 1, { al: AL('center'), box: true }); m(2, 9, r, n, { box: true }); h(r, 16 + (lines(n, 95) - 1) * 12); r++; });
    gap(); gap();

    const t = d.ttd, dots = '(..................................)';
    m(7, 9, r, `${d.tempat}${d.tempat ? ', ' : ''}${tanggalTtd(id.tanggal)}`, { al: AL('center') }); h(r, 16); r++;
    const spans = [[7, 9]]; // hanya penyusun (ahli gizi)
    spans.forEach(([a, b], i) => m(a, b, r, t[i].judul, { font: { bold: true }, al: AL('center') })); h(r, 16); r++;
    spans.forEach(([a, b], i) => m(a, b, r, t[i].jabatan || '........................', { font: { italic: true, size: 8.5 }, al: AL('center') })); h(r, 14); r++;
    for (let i = 0; i < 4; i++) { h(r, 16); r++; }
    const names = [t[0].nama || id.pic || dots, t[1].nama || dots, t[2].nama || dots];
    spans.forEach(([a, b], i) => m(a, b, r, names[i], { font: { bold: true, underline: true }, al: AL('center') })); h(r, 16);
    if (t[0].str) { r++; m(7, 9, r, `STR: ${t[0].str}`, { font: { size: 8.5 }, al: AL('center') }); h(r, 14); }
    r += 2; m(1, 9, r, DISCLAIMER, { font: { italic: true, size: 8, color: { argb: 'FF595959' } }, al: AL('left', true) }); h(r, 14);

    ws.pageSetup = {
      paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true,
      margins: { left: 0.6, right: 0.6, top: 0.55, bottom: 0.6, header: 0.25, footer: 0.3 },
      printArea: `A1:I${r}`,
    };
    ws.headerFooter.oddFooter = '&L&"Arial,Italic"&7' + (d.judul || '') + '&R&"Arial,Italic"&7Halaman &P dari &N';
    ws.headerFooter.oddHeader = '&R&"Arial"&6&K8C8C8C' + CREDIT;
    r += 2; m(1, 9, r, CREDIT, { font: { size: 7.5, color: { argb: 'FF8C8C8C' } }, al: AL('center') }); h(r, 12);
    ws.pageSetup.printArea = `A1:I${r}`;
  }

  /* Sheet "Nilai Gizi Lengkap": format seperti bagian NILAI GIZI di template Excel.
   * Kolom kuning = tidak ada di TKPI 2020, diisi manual oleh ahli gizi. Total & verifikasi memakai rumus. */
  const FULL_NUTR = [
    ['ENERGI', 'KKAL', 'g', 0], ['PROTEIN', 'G', 'g', 1], ['LEMAK', 'G', 'g', 2], ['KARBOHIDRAT', 'G', 'g', 3], ['SERAT', 'G', 'g', 4],
    ['FUPA', 'G', null], ['KOLESTEROL', 'MG', null], ['VITAMIN A', 'MCG', 'm', 0], ['KAROTEN', 'MCG', 'm', 1], ['VITAMIN E', 'MG', null],
    ['VITAMIN B1', 'MG', 'm', 2], ['VITAMIN B2', 'MG', 'm', 3], ['VITAMIN B6', 'MG', null], ['ASAM FOLAT', 'MCG', null], ['VITAMIN C', 'MG', 'm', 4],
    ['NATRIUM', 'MG', 'm', 5], ['KALIUM', 'MG', 'm', 6], ['KALSIUM', 'MG', 'm', 7], ['MAGNESIUM', 'MG', null], ['FOSFOR', 'MG', 'm', 8],
    ['BESI', 'MG', 'm', 9], ['SENG', 'MG', 'm', 10], ['AIR', 'G', 'm', 11],
  ];
  /* Lampiran cetak A4 landscape: Nilai Gizi Lengkap, dibagi 2 halaman seperti di Excel */
  function lampiranGiziHtml(c) {
    const rows = c.rows.filter(x => x.nama);
    const val = (p, n) => (n[2] === 'g' ? p.gizi[n[3]] : n[2] === 'm' ? p.mikro[n[3]] : null);
    // kolom tanpa data TKPI (diisi manual) tidak dicetak
    const ada = FULL_NUTR.filter(n => n[2]);
    const parts = [ada.slice(0, 9), ada.slice(9)];
    const id = state.identitas;
    const head = (no) => `<div class="lamp-head"><div><b>LAMPIRAN: NILAI GIZI LENGKAP PER PORSI</b>${no === 2 ? ' <span>(lanjutan)</span>' : ''}</div>
      <div class="lamp-meta">${esc(tanggalPanjang(id.tanggal))}&nbsp;&nbsp;|&nbsp;&nbsp;Menu: ${esc(id.menu || '-')}&nbsp;&nbsp;|&nbsp;&nbsp;Penyusun: ${esc(id.pic || '-')}</div></div>`;
    const table = (g, cols, withVerif) => {
      const v = c.verif[g];
      const body = rows.length ? rows.map((x, i) => {
        const p = x[g];
        return `<tr><td class="c">${i + 1}</td><td>${esc(x.nama)}</td><td class="r">${fmt(p.Hg != null ? p.Hg : p.H, 2)}</td>${cols.map(n => n[2]
          ? `<td class="r">${p.H == null ? '' : fmt(val(p, n), 2)}</td>` : '<td class="manual"></td>').join('')}</tr>`;
      }).join('') : `<tr><td colspan="${3 + cols.length}" class="c">Belum ada bahan</td></tr>`;
      const tot = `<tr class="sub"><td colspan="3" class="c b">TOTAL</td>${cols.map(n => n[2]
        ? `<td class="r b">${fmt(rows.reduce((a, x) => a + (val(x[g], n) || 0), 0), 2)}</td>` : '<td class="manual"></td>').join('')}</tr>`;
      let ver = '';
      if (withVerif) {
        const line = (label, f) => `<tr class="ver"><td colspan="3">${label}</td>${cols.slice(0, 5).map((n, k) => f(v[k])).join('')}${cols.length > 5 ? `<td class="blank" colspan="${cols.length - 5}"></td>` : ''}</tr>`;
        const num2 = x => (x == null || x === '' ? '' : fmt(x, 2));
        const pct = (a, b) => (b ? `${fmt(a / b * 100, 1)}%` : '–');
        ver = line('Target, batas bawah (min)', m => `<td class="r">${num2(m.min)}</td>`)
          + line('Target, batas atas (maks)', m => `<td class="r">${num2(m.max)}</td>`)
          + line('Kecukupan sehari (100% AKG)', m => `<td class="r">${num2(m.sehari)}</td>`)
          + line('% pemenuhan (thd batas bawah)', m => `<td class="r">${pct(m.total, m.min)}</td>`)
          + line('% AKG (thd kecukupan sehari)', m => `<td class="r">${pct(m.total, m.sehari)}</td>`)
          + line('Status verifikasi gizi', m => `<td class="c b">${statusText(m.status)}</td>`)
          + line('Selisih ke rentang target', m => `<td class="c small">${m.status === 'KURANG' ? `−${fmt(m.min - m.total, 2)}` : m.status === 'LEBIH' ? `+${fmt(m.total - m.max, 2)}` : m.status === 'SESUAI' ? '0' : '–'}</td>`);
      }
      return `<div class="lamp-block"><div class="doc-sec"><h4>NILAI GIZI ${PORSI[g].toUpperCase()}</h4><span>Acuan AKG: ${esc(state.acuan[g])}&nbsp;&nbsp;|&nbsp;&nbsp;${fmt(c.pm[g], 0)} PM</span></div>
        <table class="lamp"><colgroup><col style="width:6mm"><col style="width:44mm"><col style="width:14mm">${cols.map(() => '<col>').join('')}</colgroup>
        <thead><tr><th>NO</th><th>BAHAN MAKANAN</th><th>BERAT<br>(G)</th>${cols.map(n => `<th${n[2] ? '' : ' class="manual"'}>${n[0]}<br>(${n[1]})</th>`).join('')}</tr></thead>
        <tbody>${body}${tot}${ver}</tbody></table></div>`;
    };
    const note = '<div class="doc-note">Nilai = nilai TKPI 2020 per 100 g BDD × berat bersih per porsi. FUPA, kolesterol, vitamin E, vitamin B6, asam folat, dan magnesium tidak dicantumkan karena tidak tersedia di TKPI 2020.</div>';
    return `<section class="page page-land">${head(1)}${table('besar', parts[0], true)}${table('kecil', parts[0], true)}${note}</section>
      <section class="page page-land">${head(2)}${table('besar', parts[1], false)}${table('kecil', parts[1], false)}${note}</section>`;
  }

  function buildSheetGizi(wb, c) {
    const ws = wb.addWorksheet('Nilai Gizi Lengkap', { views: [{ showGridLines: false, state: 'frozen', xSplit: 3, ySplit: 0 }] });
    const NC = 3 + FULL_NUTR.length;            // A=NO, B=BAHAN, C=BERAT, D.. = zat gizi
    const colL = i => { let s = ''; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
    ws.columns = [{ width: 5 }, { width: 30 }, { width: 10 }, ...FULL_NUTR.map(() => ({ width: 11 }))];
    const solid = argb => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
    const TITLE = solid('FF0F3D3E'), HEAD = solid('FF1F7A6C'), YEL = solid('FFFFFF00'), TOT = solid('FFE2EFEC'), SUB = solid('FFF3F3F3');
    const line = { style: 'thin', color: { argb: 'FFB7C4C1' } };
    const BOX = { top: line, left: line, bottom: line, right: line };
    const F = (o = {}) => ({ name: 'Arial', size: 9, ...o });
    const NUM = '#,##0.00';
    const set = (r, ci, v, o = {}) => {
      const x = ws.getCell(r, ci + 1);
      x.value = v; x.font = F(o.font); x.border = o.border === false ? undefined : BOX;
      x.alignment = { vertical: 'middle', horizontal: o.h || 'right', wrapText: !!o.wrap, indent: o.indent || 0 };
      if (o.fill) x.fill = o.fill;
      if (o.fmt) x.numFmt = o.fmt;
      return x;
    };
    let r = 1;
    // judul pendek di kolom A–C (ikut terulang di halaman ke-2), keterangan panjang di kolom D dst.
    ws.mergeCells(r, 1, r, 3);
    set(r, 0, 'NILAI GIZI PER PORSI', { font: { bold: true, size: 11, color: { argb: 'FFFFFFFF' } }, fill: TITLE, h: 'left', border: false, indent: 1 });
    ws.mergeCells(r, 4, r, Math.min(NC, 15));
    set(r, 3, `${state.dok.kop2 || ''}   |   ${tanggalPanjang(state.identitas.tanggal)}`, { font: { bold: true, size: 10, color: { argb: 'FFFFFFFF' } }, fill: TITLE, h: 'left', border: false, indent: 1 });
    for (let k = 16; k <= NC; k++) ws.getCell(r, k).fill = TITLE;
    ws.getRow(r).height = 22; r++;
    ws.mergeCells(r, 1, r, 3);
    set(r, 0, `Penyusun: ${state.identitas.pic || '-'}`, { font: { size: 9 }, h: 'left', border: false, indent: 1 });
    ws.mergeCells(r, 4, r, Math.min(NC, 15));
    set(r, 3, `Menu: ${state.identitas.menu || '-'}`, { font: { size: 9 }, h: 'left', border: false, indent: 1 });
    r += 2;

    const nutrVal = (x, n) => (n[2] === 'g' ? x.gizi[n[3]] : n[2] === 'm' ? x.mikro[n[3]] : null);
    const rows = c.rows.filter(x => x.nama);
    ['besar', 'kecil'].forEach(g => {
      const v = c.verif[g];
      ws.mergeCells(r, 1, r, 3);
      set(r, 0, `NILAI GIZI ${PORSI[g].toUpperCase()}`, { font: { bold: true, size: 10, color: { argb: 'FFFFFFFF' } }, fill: TITLE, h: 'left', indent: 1 });
      ws.mergeCells(r, 4, r, Math.min(NC, 15));
      set(r, 3, `Acuan AKG: ${state.acuan[g]}   |   ${fmt(c.pm[g], 0)} PM`, { font: { size: 9, color: { argb: 'FFFFFFFF' } }, fill: TITLE, h: 'left', indent: 1 });
      for (let k = 16; k <= NC; k++) { ws.getCell(r, k).fill = TITLE; ws.getCell(r, k).border = BOX; }
      ws.getRow(r).height = 20; r++;
      const hdr = ['NO', 'BAHAN MAKANAN', 'BERAT\n(G)', ...FULL_NUTR.map(n => `${n[0]}\n(${n[1]})`)];
      hdr.forEach((t, i) => set(r, i, t, { font: { bold: true, size: 8.5, color: { argb: 'FFFFFFFF' } }, fill: HEAD, h: 'center', wrap: true }));
      ws.getRow(r).height = 30; r++;
      const first = r;
      rows.forEach((x, i) => {
        const p = x[g];
        set(r, 0, i + 1, { h: 'center' });
        set(r, 1, x.nama, { h: 'left', indent: 1, wrap: true });
        ws.getRow(r).height = x.nama.length > 30 ? 26 : 15;
        set(r, 2, p.H == null ? null : (p.Hg != null ? p.Hg : p.H), { fmt: NUM });
        FULL_NUTR.forEach((n, k) => {
          const val = nutrVal(p, n);
          set(r, 3 + k, n[2] ? (p.H == null ? null : val) : null, { fmt: NUM, fill: n[2] ? undefined : YEL });
        });
        r++;
      });
      if (!rows.length) { ws.mergeCells(r, 1, r, NC); set(r, 0, 'Belum ada bahan', { h: 'center' }); r++; }
      const last = Math.max(first, r - 1);
      const totRow = r;
      ws.mergeCells(r, 1, r, 3);
      set(r, 0, 'TOTAL', { font: { bold: true }, fill: TOT, h: 'center' });
      [1, 2].forEach(k => { ws.getCell(r, k + 1).fill = TOT; ws.getCell(r, k + 1).border = BOX; });
      FULL_NUTR.forEach((n, k) => {
        const L = colL(3 + k);
        const res = rows.reduce((a, x) => a + (nutrVal(x[g], n) || 0), 0);
        set(r, 3 + k, { formula: `SUM(${L}${first}:${L}${last})`, result: n[2] ? res : 0 }, { font: { bold: true }, fill: TOT, fmt: NUM });
      });
      r++;
      // baris verifikasi untuk 5 zat gizi makro (kolom D..H), sama seperti template
      const labels = [['TARGET — BATAS BAWAH (MIN)', 'min'], ['TARGET — BATAS ATAS (MAKS)', 'max'], ['KECUKUPAN SEHARI (100% AKG)', 'sehari'],
        ['% PEMENUHAN (THD BATAS BAWAH)', 'pct30'], ['% AKG (THD KECUKUPAN SEHARI)', 'pctAkg'], ['STATUS VERIFIKASI GIZI (KODE)', 'status'], ['SELISIH KE RENTANG TARGET', 'ket']];
      const rowOf = {};
      labels.forEach(([lab, key]) => {
        rowOf[key] = r;
        ws.mergeCells(r, 1, r, 3);
        set(r, 0, lab, { font: { bold: true, size: 8.5 }, fill: SUB, h: 'left', indent: 1 });
        [1, 2].forEach(k => { ws.getCell(r, k + 1).fill = SUB; ws.getCell(r, k + 1).border = BOX; });
        v.forEach((m, k) => {
          const L = colL(3 + k), T = `${L}${totRow}`;
          const mn = `${L}${rowOf.min}`, mx = `${L}${rowOf.max}`, sh = `${L}${rowOf.sehari}`, st = `${L}${rowOf.status}`;
          const dec = '#,##0.##';
          let val, o = { fmt: NUM };
          if (key === 'min') val = m.min ?? null;
          else if (key === 'max') val = m.max ?? null;
          else if (key === 'sehari') val = m.sehari ?? null;
          else if (key === 'pct30') { val = { formula: `IFERROR(${T}/${mn},"")`, result: m.min ? m.total / m.min : '' }; o = { fmt: '0.0%' }; }
          else if (key === 'pctAkg') { val = { formula: `IFERROR(${T}/${sh},"")`, result: m.sehari ? m.total / m.sehari : '' }; o = { fmt: '0.0%' }; }
          else if (key === 'status') {
            val = { formula: `IF(AND(${mn}=0,${mx}=0),"–",IF(${T}<${mn},"▼",IF(${T}>${mx},"▲","✓")))`, result: statusText(m.status) };
            o = { font: { bold: true, size: 9 }, h: 'center', wrap: true };
          } else {
            const res = m.status === 'KURANG' ? `-${fmt(m.min - m.total, 2)}` : m.status === 'LEBIH' ? `+${fmt(m.total - m.max, 2)}` : m.status === 'SESUAI' ? '0' : '-';
            val = { formula: `IF(${st}="▼","-"&TEXT(${mn}-${T},"${dec}"),IF(${st}="▲","+"&TEXT(${T}-${mx},"${dec}"),IF(${st}="✓","0","-")))`, result: res };
            o = { font: { size: 8 }, h: 'center', wrap: true };
          }
          set(r, 3 + k, val, o);
        });
        ws.getRow(r).height = key === 'ket' || key === 'status' ? 24 : 15;
        r++;
      });
      r++;
    });
    ws.mergeCells(r, 1, r, NC);
    set(r, 0, 'Kolom kuning (FUPA, kolesterol, vit E, vit B6, asam folat, magnesium) tidak tersedia di TKPI 2020 — diisi manual oleh ahli gizi; total ikut terhitung otomatis. Nilai lain = nilai TKPI per 100 g BDD × berat bersih per porsi.',
      { font: { italic: true, size: 8, color: { argb: 'FF404040' } }, h: 'left', border: false, wrap: true });
    ws.getRow(r).height = 26;
    ws.pageSetup = { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 2, fitToHeight: 0, horizontalCentered: false,
      margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.25 }, printArea: `A1:${colL(NC - 1)}${r}`,
      printTitlesColumn: 'A:C' };
    ws.headerFooter.oddFooter = '&L&"Arial,Italic"&7Nilai gizi per porsi&R&"Arial,Italic"&7Halaman &P dari &N';
    ws.headerFooter.oddHeader = '&R&"Arial"&6&K8C8C8C' + CREDIT;
  }

  /* ---------- aksi ---------- */
  function bindActions() {
    // kolom angka: tolak tanda minus & huruf sejak diketik
    document.addEventListener('input', e => {
      const el = e.target;
      if (!(el instanceof HTMLInputElement) || !el.classList.contains('num')) return;
      const clean = el.value.replace(/[^0-9.,\s]/g, '');
      if (clean !== el.value) {
        const pos = Math.max(0, (el.selectionStart || 0) - (el.value.length - clean.length));
        el.value = clean;
        try { el.setSelectionRange(pos, pos); } catch (x) { /* abaikan */ }
        toast('Kolom ini hanya untuk angka positif (boleh pakai koma desimal).');
      }
    }, true);
    // lembar yang sama dibuka di dua tab: beri tahu agar tidak saling menimpa
    window.addEventListener('storage', e => { if (e.key === STORE_KEY) toast('Lembar ini baru diubah di tab/jendela lain. Muat ulang halaman sebelum melanjutkan agar data tidak saling menimpa.'); });
    // tinggi bilah atas → posisi lengket stepper tepat di bawahnya (tanpa celah)
    const tb = document.querySelector('.topbar');
    const setTb = () => document.documentElement.style.setProperty('--topbar-h', (tb ? Math.round(tb.getBoundingClientRect().bottom) : 70) + 'px');
    setTb(); window.addEventListener('resize', setTb);
    const st = document.getElementById('stepper');
    const setStuck = () => { if (st && tb) st.classList.toggle('is-stuck', st.getBoundingClientRect().top <= tb.getBoundingClientRect().bottom + 0.5); };
    window.addEventListener('scroll', setStuck, { passive: true }); setStuck();
    if (window.ResizeObserver && tb) new ResizeObserver(setTb).observe(tb);
    bindPmSaved();
    bindMpm();
    bindPintar();
    bindSig();
    (function () {
      const cb = document.getElementById('psLampiran'); if (!cb) return;
      cb.checked = !(state.dok && state.dok.lampiranSekolah === false);
      cb.addEventListener('change', () => { state.dok.lampiranSekolah = cb.checked; save(); toast(cb.checked ? 'Tabel per sekolah akan ikut di lampiran PDF.' : 'Tabel per sekolah tidak dimasukkan ke lampiran PDF.'); });
    })();
    $('#btnAddPm').addEventListener('click', () => {
      state.sasaran.push({ id: uid(), nama: '', porsi: 'besar', jumlah: '' });
      renderPm(); update(); save();
      const rows = document.querySelectorAll('.pm-row[data-id] input[data-f="nama"]');
      rows[rows.length - 1].focus();
    });
    document.querySelectorAll('#stepper [data-go]').forEach(b => b.addEventListener('click', () => {
      const sec = document.getElementById('step' + b.dataset.go.slice(1));
      if (sec) sec.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }));
    $('#btnImport').addEventListener('click', openImport);
    $('#importRead').addEventListener('click', previewImport);
    $('#importText').addEventListener('paste', () => setTimeout(previewImport, 0));
    $('#importApply').addEventListener('click', applyImport);
    $('#importCancel').addEventListener('click', () => { const dl = $('#importDlg'); if (dl.close) dl.close(); else dl.removeAttribute('open'); });
    $('#btnAddBahan').addEventListener('click', () => {
      state.bahan.push({ id: uid(), nama: '', besar: porsiInput('gram', ''), kecil: porsiInput('gram', '') });
      renderBahan(); update(); save();
      const inputs = document.querySelectorAll('.bahan [data-f="nama"]');
      inputs[inputs.length - 1].focus();
    });
    $('#btnNew').addEventListener('click', () => {
      if (!confirmNew()) return;
      state.bahan = [{ id: uid(), nama: '', besar: porsiInput('gram', ''), kecil: porsiInput('gram', '') }];
      state.catatan = '';
      state.identitas.menu = '';
      state.identitas.tanggal = new Date(Date.now() - new Date().getTimezoneOffset() * 60000).toISOString().slice(0, 10);
      renderAll(); save();
      toast('Lembar baru siap. Sasaran, tanda tangan, dan kop tetap dipakai.');
    });
    [$('#btnPreview'), $('#btnPreviewM')].forEach(b => b.addEventListener('click', openPreview));
    [$('#btnExcel'), $('#btnExcelM')].forEach(b => b.addEventListener('click', () => exportExcel(b)));
    $('#btnClose').addEventListener('click', closePreview);
    $('#btnGizi').addEventListener('click', () => (document.body.classList.contains('sheet-open') ? closeSheet() : openSheet()));
    $('#btnSheetClose').addEventListener('click', closeSheet);
    $('#sheetBackdrop').addEventListener('click', closeSheet);
    window.addEventListener('resize', () => { fitPreview(); if (window.innerWidth > 760) closeSheet(); });
    $('#btnPrint').addEventListener('click', doPrint);
    $('#btnPdf').addEventListener('click', () => exportPdf($('#btnPdf')));
    document.addEventListener('keydown', e => { if (e.key !== 'Escape') return; if (!$('#preview').hidden) closePreview(); else closeSheet(); });
    window.addEventListener('beforeprint', () => { $('#printRoot').innerHTML = docHtml(); setPageCss(); });
  }
  // Konfirmasi sederhana tanpa dialog browser: tekan dua kali dalam 4 detik
  let newArmed = 0;
  function confirmNew() {
    const now = Date.now();
    if (now - newArmed < 4000) { newArmed = 0; $('#btnNew').textContent = 'Lembar baru'; return true; }
    newArmed = now;
    $('#btnNew').textContent = 'Tekan lagi untuk mengosongkan';
    toast('Bahan, menu, dan catatan akan dikosongkan. Tekan sekali lagi untuk lanjut.');
    setTimeout(() => { if (newArmed === now) { newArmed = 0; $('#btnNew').textContent = 'Lembar baru'; } }, 4000);
    return false;
  }

  function renderAll() {
    renderStaticValues();
    renderPm();
    renderBahan();
    renderMenuBar();
    renderTtd();
    update();
  }

  initRef();
  initStatic();
  bindActions();
  try { renderAll(); } catch (e) {
    // data tersimpan tidak bisa ditampilkan: amankan salinannya, lalu mulai lembar baru
    console.error(e);
    try { const raw = localStorage.getItem(STORE_KEY); if (raw) localStorage.setItem(STORE_KEY + '-rusak-' + Date.now(), raw); } catch (x) { /* abaikan */ }
    state = contohState(); renderAll(); saveNow();
    toast('Data lama tidak bisa dibuka, jadi dimulai lembar baru. Salinan data lama tetap disimpan; pulihkan dari file cadangan bila ada.');
  }
  setRefStatus();
  loadRemote(false);
  $('#btnRefReload').addEventListener('click', () => loadRemote(true));
  const sheetUrl = CFG.sheetId ? `https://docs.google.com/spreadsheets/d/${CFG.sheetId}/edit` : '';
  ['#refLink', '#btnRefTop'].forEach(sel => { const a = $(sel); if (sheetUrl) a.href = sheetUrl; else a.hidden = true; });

  // untuk pengujian
  window.__gizi = { calc, getState: () => state, renderAll };
})();
