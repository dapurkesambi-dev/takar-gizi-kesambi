/* TakarGizi — pengaturan tampilan bahan: Kartu/Daftar, Ringkas/Normal,
   Enter pindah isian, dan peringatan angka janggal. Bekerja dari tampilan (DOM). */
(function () {
  'use strict';
  const KEY = 'tg-tampilan';
  let pref = { view: 'kartu', size: 'ringkas' };
  try { pref = { ...pref, ...JSON.parse(localStorage.getItem(KEY) || '{}') }; } catch (e) { /* abaikan */ }
  pref.view = 'kartu'; // tampilan Daftar sudah tidak dipakai
  pref.size = 'ringkas'; // pilihan ukuran tulisan sudah tidak dipakai
  const $ = s => document.querySelector(s);
  const list = $('#bahanList'), daftar = $('#bahanDaftar');
  if (!list || !daftar) return;

  const BATAS = { bersih: 350, energi: 500 }; // per porsi, per bahan
  const esc = v => String(v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const angka = t => { const m = String(t || '').replace(/\./g, '').replace(',', '.').match(/-?\d+(\.\d+)?/); return m ? parseFloat(m[0]) : NaN; };

  function apply() {
    document.body.classList.toggle('view-daftar', pref.view === 'daftar');
    document.body.classList.toggle('size-normal', pref.size === 'normal');
    document.querySelectorAll('[data-view]').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.view === pref.view)));
    document.querySelectorAll('[data-size]').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.size === pref.size)));
    daftar.hidden = pref.view !== 'daftar';
    list.hidden = pref.view === 'daftar';
    try { localStorage.setItem(KEY, JSON.stringify(pref)); } catch (e) { /* abaikan */ }
    scan();
  }

  // baca hasil hitung satu porsi dari kartu
  function hasil(card, g) {
    const out = {}, dl = card.querySelector(`.porsi[data-g="${g}"] [data-out]`);
    if (!dl) return out;
    dl.querySelectorAll('dt').forEach(dt => {
      const dd = dt.nextElementSibling; if (!dd || dd.tagName !== 'DD') return;
      const k = dt.textContent.trim().split(/[\s\/]/)[0].replace(/[+*]/g, '').toLowerCase();
      out[k] = { teks: dd.textContent.trim(), dd };
    });
    out.pm = (card.querySelector(`.porsi[data-g="${g}"] [data-pm]`) || {}).textContent || '';
    return out;
  }

  // periksa tiap kartu, beri tanda bila janggal
  function scan() {
    const rows = [];
    let nWarn = 0;
    list.querySelectorAll('.bahan').forEach((card, i) => {
      const nama = (card.querySelector('[data-f="nama"]') || {}).value || '';
      const total = card.classList.contains('cara-total');
      const pesan = [];
      if (nama && card.querySelector('[data-meta] .warn')) pesan.push('bahan tidak ada di TKPI');
      const res = {};
      ['besar', 'kecil'].forEach(g => {
        const h = res[g] = hasil(card, g);
        Object.values(h).forEach(v => v && v.dd && v.dd.classList.remove('warn'));
        const lbl = g === 'besar' ? 'porsi besar' : 'porsi kecil';
        if (h.bersih && angka(h.bersih.teks) > BATAS.bersih) { h.bersih.dd.classList.add('warn'); pesan.push(`${lbl}: bersih ${h.bersih.teks}/porsi, terlalu besar?`); }
        // energi per bahan tidak lagi ditandai: kecukupan energi dinilai dari total menu di panel Ringkasan gizi
      });
      if (nama && !res.besar.bersih && !res.kecil.bersih) pesan.push('takaran belum diisi');
      card.classList.toggle('is-warn', pesan.length > 0);
      card.title = pesan.length ? 'Perlu dicek: ' + pesan.join('; ') : '';
      if (pesan.length) nWarn++;
      let tot = '';
      if (total) {
        const n = (card.querySelector('[data-t="nilai"]') || {}).value || '';
        const u = (card.querySelector('[data-tunit]') || {}).textContent || '';
        tot = n ? `${n} ${u}` : '';
      }
      rows.push({ i: i + 1, id: card.dataset.id, nama, cara: total ? 'Total' : 'Per porsi', tot, b: res.besar, k: res.kecil, pesan });
    });
    const w = $('#btWarn');
    if (w) { w.hidden = !nWarn; w.textContent = nWarn ? `⚠ ${nWarn} bahan perlu dicek` : ''; }
    if (pref.view === 'daftar') renderDaftar(rows);
  }

  function sel(h, k) { const v = h[k]; return v ? esc(v.teks) : '<span class="nil">–</span>'; }
  function cls(h, k) { return h[k] && h[k].dd.classList.contains('warn') ? ' class="warn"' : ''; }
  function renderDaftar(rows) {
    if (!rows.length) { daftar.innerHTML = '<p class="hint">Belum ada bahan. Tekan “+ Tambah bahan”.</p>'; return; }
    daftar.innerHTML = `<div class="dt-scroll"><table class="dt">
      <thead><tr><th rowspan="2">No</th><th rowspan="2" class="l">Bahan</th><th rowspan="2">Cara isi</th><th rowspan="2">Total diolah</th>
        <th colspan="3" class="gb">Porsi besar ${esc(rows[0].b.pm.replace('·', ''))}</th><th colspan="3" class="gk">Porsi kecil ${esc(rows[0].k.pm.replace('·', ''))}</th><th rowspan="2">Cek</th></tr>
      <tr><th class="gb">Bersih/porsi</th><th class="gb">Belanja (kg)</th><th class="gb">Energi</th><th class="gk">Bersih/porsi</th><th class="gk">Belanja (kg)</th><th class="gk">Energi</th></tr></thead>
      <tbody>${rows.map(r => `<tr data-go="${esc(r.id)}" tabindex="0" class="${r.pesan.length ? 'is-warn' : ''}" title="${esc(r.pesan.join('; ') || 'Klik untuk mengisi / mengubah')}">
        <td class="c">${r.i}</td><td class="l b">${esc(r.nama) || '<span class="nil">(belum dipilih)</span>'}</td><td class="c">${r.cara}</td><td>${esc(r.tot) || '<span class="nil">–</span>'}</td>
        <td${cls(r.b, 'bersih')}>${sel(r.b, 'bersih')}</td><td>${sel(r.b, 'buffer')}</td><td${cls(r.b, 'energi')}>${sel(r.b, 'energi')}</td>
        <td${cls(r.k, 'bersih')}>${sel(r.k, 'bersih')}</td><td>${sel(r.k, 'buffer')}</td><td${cls(r.k, 'energi')}>${sel(r.k, 'energi')}</td>
        <td class="c">${r.pesan.length ? '<span class="st-w">⚠ cek</span>' : (r.nama ? '<span class="st-ok">✓</span>' : '')}</td></tr>`).join('')}</tbody></table></div>
      <p class="mini-note">Klik baris untuk membuka kartunya dan mengisi angka. “Belanja” = total berat kotor + buffer.</p>`;
  }

  // klik baris daftar → buka kartu bahan itu
  function buka(id) {
    pref.view = 'kartu'; apply();
    const card = list.querySelector(`.bahan[data-id="${CSS.escape(id)}"]`);
    if (!card) return;
    card.scrollIntoView({ block: 'center' });
    card.classList.add('is-flash'); setTimeout(() => card.classList.remove('is-flash'), 1200);
    const f = card.querySelector('.total-panel:not([hidden]) input, .porsi-inputs input, [data-f="nama"]');
    if (f) f.focus({ preventScroll: true });
  }
  daftar.addEventListener('click', e => { const tr = e.target.closest('tr[data-go]'); if (tr) buka(tr.dataset.go); });
  daftar.addEventListener('keydown', e => { const tr = e.target.closest('tr[data-go]'); if (tr && e.key === 'Enter') buka(tr.dataset.go); });

  document.querySelectorAll('[data-view]').forEach(b => b.addEventListener('click', () => { pref.view = b.dataset.view; apply(); }));
  document.querySelectorAll('[data-size]').forEach(b => b.addEventListener('click', () => { pref.size = b.dataset.size; apply(); }));

  // Enter = pindah ke isian berikutnya (bukan kolom nama bahan, yang memakai Enter untuk memilih)
  list.addEventListener('keydown', e => {
    if (e.key !== 'Enter' || e.shiftKey || e.isComposing) return;
    const el = e.target;
    if (!(el.matches('input, select')) || el.dataset.f === 'nama' || el.type === 'checkbox') return;
    e.preventDefault();
    const all = [...list.querySelectorAll('input:not([type=checkbox]), select')].filter(x => x.offsetParent !== null && !x.disabled);
    const next = all[all.indexOf(el) + 1];
    if (next) { next.focus(); if (next.select) next.select(); }
    else { const add = $('#btnAddBahan'); if (add) add.click(); }
  });
  // pilih isi kotak saat diklik/ditab, supaya langsung bisa diketik ulang
  list.addEventListener('focusin', e => { const el = e.target; if (el.matches('input.num')) setTimeout(() => { try { el.select(); } catch (x) { /* abaikan */ } }, 0); });

  let t = 0;
  new MutationObserver(() => { clearTimeout(t); t = setTimeout(scan, 120); }).observe(list, { childList: true, subtree: true, characterData: true });
  list.addEventListener('input', () => { clearTimeout(t); t = setTimeout(scan, 250); });
  // keterangan di bawah judul bagian: disembunyikan, tampil bila tombol ⓘ diklik
  document.querySelectorAll('.step').forEach(st => {
    const hint = st.querySelector(':scope > p.hint'), head = st.querySelector('.step-head');
    if (!hint || !head || head.querySelector('.hint-btn') || getComputedStyle(hint).display === 'none') return;
    hint.classList.add('hint-lipat'); hint.hidden = true;
    const b = document.createElement('button');
    b.type = 'button'; b.className = 'hint-btn'; b.title = 'Tampilkan keterangan'; b.setAttribute('aria-expanded', 'false');
    b.innerHTML = '<svg width="13" height="13" viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="9"/><path d="M12 11v6M12 7.5v.5" stroke-linecap="round"/></svg>';
    b.addEventListener('click', () => { hint.hidden = !hint.hidden; b.setAttribute('aria-expanded', String(!hint.hidden)); b.title = hint.hidden ? 'Tampilkan keterangan' : 'Sembunyikan keterangan'; });
    const h2 = head.querySelector('h2'); (h2 || head).after(b);
  });
  // kotak Menu hari ini: tinggi menyesuaikan panjang teks, Enter tidak membuat baris baru
  const menu = document.getElementById('fMenu');
  if (menu && menu.tagName === 'TEXTAREA') {
    const fit = () => { menu.style.height = 'auto'; menu.style.height = (menu.scrollHeight + 2) + 'px'; };
    menu.addEventListener('input', () => { if (/\n/.test(menu.value)) { menu.value = menu.value.replace(/\s*\n+\s*/g, ', '); menu.dispatchEvent(new Event('input')); } fit(); });
    menu.addEventListener('keydown', e => { if (e.key === 'Enter') e.preventDefault(); });
    window.addEventListener('resize', fit); setTimeout(fit, 0); setTimeout(fit, 800);
    let lastV = null; setInterval(() => { if (menu.value !== lastV) { lastV = menu.value; fit(); } }, 700);
  }
  apply();
})();
