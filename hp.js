/* TakarGizi — MODE HP (pola aplikasi MPM)
 * Tampilan HP dibangun terpisah (#hpv) dengan tab bawah. Mesin hitung, data, dan PDF tetap
 * memakai TakarGizi yang sama: bagian-bagian asli dipindah ke tab, bahan ditampilkan sebagai
 * daftar ringkas dan diedit di lembar bawah (kartu bahan asli dipindah sementara ke lembar).
 */
(function () {
  'use strict';
  if (window.TG_MODE !== 'hp') return;
  const small = Math.min(screen.width || 9999, screen.height || 9999) < 760;
  if (!small) return;

  const $ = s => document.querySelector(s);
  const TABK = 'tg-hptab';
  document.body.classList.add('hp');

  if (!document.getElementById('plexFont')) {
    const l = document.createElement('link'); l.id = 'plexFont'; l.rel = 'stylesheet';
    l.href = 'https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600;700&display=swap';
    document.head.appendChild(l);
  }

  const IC = {
    id: '<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="3.5" width="16" height="17" rx="2.5"/><path d="M8 8h8M8 12h8M8 16h5"/></svg>',
    pm: '<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><circle cx="9" cy="8" r="3"/><path d="M3.5 19c.6-3 2.8-4.5 5.5-4.5s4.9 1.5 5.5 4.5"/><circle cx="17" cy="9" r="2.3"/><path d="M15.5 14.6c2.4-.3 4.3 1 4.9 3.9"/></svg>',
    bahan: '<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 11h16a8 8 0 0 1-16 0z"/><path d="M8 7c0-1.5 1-2 1-3.5M12 7c0-1.5 1-2 1-3.5M16 7c0-1.5 1-2 1-3.5"/></svg>',
    gizi: '<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 19.5h16"/><path d="M6.5 16V11M11 16V6.5M15.5 16v-6M20 16V8.5"/></svg>',
    cetak: '<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M7 8V3.5h10V8"/><rect x="3.5" y="8" width="17" height="8" rx="2"/><path d="M7 13.5h10v7H7z"/></svg>',
    menu: '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M4 7h16M4 12h16M4 17h16"/></svg>',
    x: '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M6 6l12 12M18 6L6 18"/></svg>'
  };
  const TABS = [['id', 'Identitas'], ['pm', 'PM'], ['bahan', 'Bahan'], ['gizi', 'Gizi'], ['cetak', 'Cetak']];

  /* ---------- kerangka ---------- */
  const v = document.createElement('div'); v.id = 'hpv';
  v.innerHTML = `
    <header class="xh">
      <div class="xt1"><img class="xlogo" src="icon-192.png?v=9" alt=""><span class="xbrand"><b>TakarGizi</b><i>Created by Anton Tubagus Satrio, S.Si.</i></span><small id="xDate"></small><button type="button" class="xmenu xref" aria-label="Perbarui aplikasi" title="Perbarui aplikasi" onclick="window.TG_perbarui()"><svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 12a8 8 0 0 1 14-5.3L20 9M20 4v5h-5M20 12a8 8 0 0 1-14 5.3L4 15M4 20v-5h5"/></svg></button><button type="button" class="xmenu" id="xMenuBtn" aria-label="Menu">${IC.menu}</button></div>
      <div class="xkp">
        <div><b id="xTot">0</b><span>Total PM</span></div>
        <div><b id="xBes" class="cb">0</b><span>Besar</span></div>
        <div><b id="xKec" class="ck">0</b><span>Kecil</span></div>
        <div id="xGizi"><b>–</b><span>Gizi</span></div>
      </div>
      <div class="xmenu-list" id="xMenuList" hidden>
        <button type="button" onclick="window.TG_perbarui()">🔄 Perbarui aplikasi (ambil versi terbaru)</button>
        <button type="button" data-act="desktop">Ganti ke mode desktop</button>
        <button type="button" data-act="reload">Muat ulang data referensi</button>
        <button type="button" data-act="sheet">Buka sheet referensi</button>
        <button type="button" data-act="baru">Lembar baru</button>
      </div>
    </header>
    <p class="xlock" id="xLock" hidden>Isi <b>nama penyusun</b> dan <b>tanda tangan</b> dulu untuk membuka tab lain.</p>
    <section class="xpane" data-tab="id"></section>
    <section class="xpane" data-tab="pm"></section>
    <section class="xpane" data-tab="bahan">
      <div id="xMenuBarSlot"></div>
      <div class="xcard"><div class="xsec"><span>BAHAN</span><span>bersih besar / kecil · kkal besar</span></div><div id="xBahan"></div></div>
      <div class="xadd one"><button type="button" id="xAddBahan" class="xbtn p">+ Tambah bahan</button></div>
    </section>
    <section class="xpane" data-tab="gizi"><div class="xcard summary" id="xSummary"></div></section>
    <section class="xpane" data-tab="cetak">
      <div class="xcard xact" id="xActions">
        <button type="button" class="xbtn wa" id="xWA">🖊 Tarik data · arsip Drive + bagikan WhatsApp</button>
        <button type="button" class="xbtn" id="xPdf">Unduh PDF</button>
      </div></section>
    <nav class="xnav">${TABS.map(([k, l]) => `<button type="button" data-t="${k}">${IC[k]}<span>${l}</span></button>`).join('')}</nav>
    <div class="xsheet" id="xSheet" hidden>
      <div class="xsh-bg" data-close></div>
      <div class="xsh-panel" role="dialog" aria-label="Edit bahan">
        <div class="xsh-head"><span class="xsh-grab"></span><b id="xShTitle">Edit bahan</b><button type="button" class="xsh-x" data-close aria-label="Tutup">${IC.x}</button></div>
        <div class="xsh-body bahan-list" id="xShBody"></div>
        <div class="xsh-foot"><button type="button" class="xbtn del" id="xDel">Hapus bahan</button><button type="button" class="xbtn p" data-close>Selesai</button></div>
      </div>
    </div>`;
  document.body.insertBefore(v, document.body.firstChild);
  const pane = t => v.querySelector(`.xpane[data-tab="${t}"]`);

  /* ---------- pindahkan bagian asli ke tab ---------- */
  const mv = (sel, to) => { const e = typeof sel === 'string' ? $(sel) : sel; if (e && to) to.appendChild(e); return e; };
  mv('#step1', pane('id'));
  mv('#step2', pane('pm'));
  const psWrap = $('.ps-wrap'); if (psWrap) pane('bahan').appendChild(psWrap);
  mv('.sum-pm', $('#xSummary')); mv('#verifBesar', $('#xSummary')); mv('#verifKecil', $('#xSummary'));
  mv('#btnPreview', $('#xActions')); mv('#btnExcel', $('#xActions'));
  $('#xWA').addEventListener('click', () => { if (window.TG_tarikData) window.TG_tarikData(); });
  $('#xPdf').addEventListener('click', () => { if (window.TG_unduhPdf) window.TG_unduhPdf(); });
  mv('#step4', pane('cetak'));

  /* ---------- tab ---------- */
  const locked = () => document.body.classList.contains('wajib-belum');
  function setTab(t, keep) {
    if (locked() && t !== 'id') t = 'id';
    v.querySelectorAll('.xpane').forEach(p => p.classList.toggle('on', p.dataset.tab === t));
    v.querySelectorAll('.xnav button').forEach(b => b.classList.toggle('on', b.dataset.t === t));
    if (!keep) { try { localStorage.setItem(TABK, t); } catch (e) {} window.scrollTo(0, 0); }
  }
  v.querySelector('.xnav').addEventListener('click', e => {
    const b = e.target.closest('button[data-t]'); if (!b) return;
    if (locked() && b.dataset.t !== 'id') { $('#xLock').hidden = false; return; }
    setTab(b.dataset.t);
  });
  let first = 'id'; try { first = localStorage.getItem(TABK) || 'id'; } catch (e) {}
  setTab(first, true);

  /* ---------- menu ---------- */
  const ml = $('#xMenuList');
  $('#xMenuBtn').addEventListener('click', () => { ml.hidden = !ml.hidden; });
  ml.addEventListener('click', e => {
    const a = (e.target.closest('button') || {}).dataset; if (!a) return; ml.hidden = true;
    if (a.act === 'desktop') { try { localStorage.setItem('tg-mode-tampilan', 'desktop'); } catch (er) {} location.replace(location.pathname + '?tampilan=desktop&t=' + Date.now()); }
    if (a.act === 'reload') { const b = $('#btnRefReload'); if (b) b.click(); }
    if (a.act === 'sheet') { const b = $('#btnRefTop'); if (b) b.click(); }
    if (a.act === 'baru') { const b = $('#btnNew'); if (b) b.click(); }
  });
  document.addEventListener('click', e => { if (!ml.hidden && !e.target.closest('#xMenuList,#xMenuBtn')) ml.hidden = true; });

  /* ---------- lembar edit bahan ---------- */
  const sheet = $('#xSheet'), shBody = $('#xShBody');
  let openId = null, ph = null, moving = false;
  function openSheet(id) {
    closeSheet(true);
    const card = document.querySelector(`#bahanList .bahan[data-id="${CSS.escape(id)}"]`); if (!card) return;
    moving = true;
    ph = document.createElement('div'); ph.className = 'x-ph'; ph.dataset.id = id; ph.hidden = true;
    card.parentNode.insertBefore(ph, card); shBody.appendChild(card);
    moving = false; openId = id; sheet.hidden = false; document.body.classList.add('x-sheet-open');
    judulSheet();
  }
  function closeSheet(silent) {
    if (!openId) { sheet.hidden = true; document.body.classList.remove('x-sheet-open'); return; }
    moving = true;
    const card = shBody.querySelector('.bahan');
    if (card && ph && ph.isConnected) ph.replaceWith(card); else if (card) card.remove();
    if (ph && ph.isConnected) ph.remove();
    moving = false; ph = null; openId = null; sheet.hidden = true; document.body.classList.remove('x-sheet-open');
    if (!silent) render();
  }
  function judulSheet() {
    const card = shBody.querySelector('.bahan'); if (!card) return;
    const ids = [...$('#bahanList').children].map(c => c.dataset.id);
    const i = ids.indexOf(openId);
    $('#xShTitle').textContent = `Bahan ${i + 1}`;
  }
  sheet.addEventListener('click', e => { if (e.target.closest('[data-close]')) closeSheet(); });
  $('#xDel').addEventListener('click', () => {
    const card = shBody.querySelector('.bahan'); if (!card) return;
    const nm = ((card.querySelector('[data-f="nama"]') || {}).value || 'bahan ini').trim();
    if (!confirm(`Hapus ${nm}?`)) return;
    const del = card.querySelector('[data-del]'); if (del) del.click();
  });
  /* pratinjau A4: pas selebar layar HP (pakai skala, bukan zoom) */
  const prev = $('#docPreview');
  function fitHP() {
    const box = document.querySelector('.preview-scroll'); if (!box || $('#preview').hidden) return;
    const avail = box.clientWidth - 16;
    prev.querySelectorAll('.page').forEach(p => {
      p.style.zoom = ''; p.style.transform = '';
      const w = p.offsetWidth, h = p.offsetHeight, z = Math.min(1, avail / w);
      let wr = p.parentElement.classList.contains('x-pw') ? p.parentElement : null;
      if (!wr) { wr = document.createElement('div'); wr.className = 'x-pw'; p.parentNode.insertBefore(wr, p); wr.appendChild(p); }
      p.style.transform = `scale(${z})`; p.style.transformOrigin = 'top left';
      wr.style.width = (w * z) + 'px'; wr.style.height = (h * z) + 'px';
    });
  }
  new MutationObserver(() => setTimeout(fitHP, 30)).observe(prev, { childList: true });
  new MutationObserver(() => setTimeout(fitHP, 30)).observe($('#preview'), { attributes: true, attributeFilter: ['hidden'] });
  window.addEventListener('resize', () => setTimeout(fitHP, 60));
  // daftar bahan digambar ulang oleh aplikasi (tambah/hapus/impor): sesuaikan isi lembar
  new MutationObserver(() => {
    if (moving || !openId) return;
    if (ph && ph.isConnected) return;
    const fresh = document.querySelector(`#bahanList .bahan[data-id="${CSS.escape(openId)}"]`);
    const stale = shBody.querySelector('.bahan');
    moving = true;
    if (fresh) { ph = document.createElement('div'); ph.className = 'x-ph'; ph.dataset.id = openId; ph.hidden = true; fresh.parentNode.insertBefore(ph, fresh); if (stale) stale.remove(); shBody.appendChild(fresh); moving = false; }
    else { if (stale) stale.remove(); moving = false; openId = null; ph = null; sheet.hidden = true; document.body.classList.remove('x-sheet-open'); }
    render();
  }).observe($('#bahanList'), { childList: true });

  $('#xAddBahan').addEventListener('click', () => {
    const b = $('#btnAddBahan'); if (!b) return; b.click();
    setTimeout(() => {
      const cards = $('#bahanList').querySelectorAll('.bahan'); const last = cards[cards.length - 1];
      if (last) { openSheet(last.dataset.id); const n = shBody.querySelector('[data-f="nama"]'); if (n) n.focus(); }
    }, 60);
  });

  /* ---------- isi daftar & ringkasan ---------- */
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const txt = (root, sel) => { const e = root && root.querySelector(sel); return e ? e.textContent.trim() : ''; };
  function cardOf(id) { return document.querySelector(`.bahan[data-id="${CSS.escape(id)}"]`); }
  function rowHtml(card, i) {
    const nama = (card.querySelector('[data-f="nama"]') || {}).value || '';
    const total = card.classList.contains('cara-total');
    let sub;
    if (total) {
      const tv = (card.querySelector('[data-t="nilai"]') || {}).value || '';
      sub = tv ? `total ${esc(tv)} ${esc(txt(card, '[data-tunit]'))}` : 'total belum diisi';
    } else {
      const val = g => (card.querySelector(`.porsi[data-g="${g}"] [data-f="nilai"]`) || {}).value || '–';
      sub = `${esc(val('besar'))} / ${esc(val('kecil'))} ${esc(txt(card, '.porsi[data-g="besar"] [data-unit]'))}`;
    }
    const pos = card.querySelectorAll('.porsi[data-g="besar"] .porsi-out .po');
    const kk = pos.length ? pos[pos.length - 1].querySelector('dd') : null;
    const warn = card.classList.contains('bh-warn') || card.classList.contains('warn') || !!card.querySelector('.combo-meta .warn');
    return `<button type="button" class="xrow${warn ? ' w' : ''}" data-id="${esc(card.dataset.id)}">
      <span class="xn">${i + 1}</span>
      <span class="xnm"><b>${nama ? esc(nama) : '<i>Bahan belum dipilih</i>'}</b><small>${sub}</small></span>
      <span class="xkk">${kk ? esc(kk.textContent.trim()) : ''}</span></button>`;
  }
  function render() {
    // ringkasan atas
    const tot = $('#pmTotals');
    const numIn = el => (el ? el.textContent.replace(/[^\d.]/g, '') : '');
    const tb = tot && tot.querySelector('.tot-besar'), tk = tot && tot.querySelector('.tot-kecil');
    const angka = el => { const m = el ? el.textContent.match(/[\d.]+(?!.*[\d])/) : null; return m ? m[0] : '0'; };
    $('#xBes').textContent = angka(tb);
    $('#xKec').textContent = angka(tk);
    $('#xTot').textContent = ($('#sumTotal') || {}).textContent || '0';
    const gb = $('#giziBadge'), xg = $('#xGizi');
    const off = gb ? gb.textContent.trim() : '';
    const adaBahan = [...document.querySelectorAll('.bahan [data-f="nama"]')].some(i => i.value.trim());
    xg.className = !adaBahan ? '' : (off && off !== '✓' ? 'w' : 'ok');
    xg.innerHTML = !adaBahan ? '<b>–</b><span>Gizi</span>' : (off && off !== '✓' ? `<b>${esc(off)}</b><span>perlu cek</span>` : '<b>✓</b><span>Gizi sesuai</span>');
    const tg = $('#fTanggal'); let d = '';
    if (tg && tg.value) { try { d = new Date(tg.value + 'T00:00').toLocaleDateString('id-ID', { weekday: 'short', day: 'numeric', month: 'short' }); } catch (e) { d = tg.value; } }
    $('#xDate').textContent = d;
    // daftar bahan (urut sesuai daftar asli, termasuk yang sedang dibuka)
    const list = $('#bahanList');
    const items = [...list.children].map(c => c.classList.contains('x-ph') ? cardOf(c.dataset.id) : c).filter(c => c && c.classList.contains('bahan'));
    $('#xBahan').innerHTML = items.length ? items.map(rowHtml).join('') : '<p class="xemp">Belum ada bahan. Ketuk <b>+ Tambah bahan</b>.</p>';
    // kunci tab
    const lk = locked();
    $('#xLock').hidden = !lk;
    v.querySelectorAll('.xnav button').forEach(b => b.classList.toggle('lk', lk && b.dataset.t !== 'id'));
    if (lk) { const on = v.querySelector('.xpane.on'); if (on && on.dataset.tab !== 'id') setTab('id', true); }
    if (openId) judulSheet();
  }
  $('#xBahan').addEventListener('click', e => { const r = e.target.closest('.xrow'); if (r) openSheet(r.dataset.id); });

  let tmr = 0; const later = () => { clearTimeout(tmr); tmr = setTimeout(render, 80); };
  document.addEventListener('input', later, true);
  document.addEventListener('change', later, true);
  document.addEventListener('click', later, true);
  document.addEventListener('pointerup', later, true);
  ['#pmTotals', '#giziBadge', '#sumTotal'].forEach(s => { const e = $(s); if (e) new MutationObserver(later).observe(e, { childList: true, subtree: true, characterData: true }); });
  new MutationObserver(later).observe(document.body, { attributes: true, attributeFilter: ['class'] });
  { const mb = document.getElementById('menuBar'), slot = document.getElementById('xMenuBarSlot'); if (mb && slot) slot.appendChild(mb); }
  render();
  setTimeout(render, 400); setTimeout(render, 1500);
})();
