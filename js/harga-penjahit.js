// Modal seragam outlet mandiri (Harmonis Sentral) dari Sistem Penjahit — harga_penjahit/{toko} {h:{produk:{ukuran:modal}}}.
// Barang Olsera dicocokkan per NAMA DASAR (produk; varian = ukuran) ke produk penjahit: jawaban bersama di
// settings/cocok_penjahit (sama dengan Stok Manager), sisanya ditebak (semua kata produk penjahit ada di nama Olsera,
// kata pembeda harus sama, minimal satu ukuran cocok). Baris yang cocok: hpp = qty × harga penjahit, profit = omzet − hpp.
(function () {
  if (!String(_OUTLET || '').startsWith('mandiri-')) return
  const TOKO = /harmonis-sentral/.test(_OUTLET) ? 'harmonis_sentral' : 'harmonis_sentral'
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]))
  const rp = n => 'Rp ' + Math.round(n || 0).toLocaleString('id-ID')
  let PJ = null, lastRows = null, STAT = null
  const kunci = n => String(n || '').trim().toUpperCase().replace(/\s+/g, ' ')
  const SIN = { PJG: 'PANJANG', PDK: 'PENDEK', PRIA: 'PUTRA', WANITA: 'PUTRI', LK: 'PUTRA', PR: 'PUTRI', LPD: 'PENDEK', LPJ: 'PANJANG' }
  const ABAI = new Set(['TISSU', 'TISU', 'TS', 'BALESTRA', 'DAN', 'UK', 'NO', 'LENGAN'])
  const PEMBEDA = ['LARICCI', 'KATRINA', 'PEMBINA', 'HITAM', 'BATIK', 'PAUD', 'TK', 'MUSLIM', 'KOTAK', 'OSIS', 'PENDEK', 'PUTIH']
  const token = n => new Set(String(n || '').toUpperCase().replace(/\([^)]*\)/g, ' ').replace(/[^A-Z0-9/]+/g, ' ').split(/[\s/]+/).map(w => SIN[w] || w).filter(w => w && !ABAI.has(w) && !/^\d+$/.test(w)))
  const ukuran = (produk, v) => { const u = PJ?.h?.[produk]; if (!u) return null; v = String(v || '').trim().toUpperCase().replace(/^(UK|NO\.?)\s*/, ''); for (const c of ['No. ' + v, v, 'UK ' + v]) if (u[c] != null) return { ukuran: c, harga: +u[c] }; return null }
  const tebak = (nama, varian) => { if (!PJ) return ''; const t = token(nama)
    const c = Object.keys(PJ.h).map(n => ({ n, k: token(n) })).filter(x => x.k.size && [...x.k].every(w => t.has(w)) && PEMBEDA.every(w => t.has(w) === x.k.has(w)) && (!varian || varian.some(v => ukuran(x.n, v)))).sort((a, b) => b.k.size - a.k.size)
    return c[0] && (!c[1] || c[1].k.size < c[0].k.size) ? c[0].n : '' }
  const SERAGAM = /\b(ROK|CELANA|BAJU PUTIH|BAJU PRAMUKA|ROMPI)\b/, SEKOLAH = /\b(SD|SMP|SMA|PRAMUKA)\b/
  function petakan(rows) {   // nama dasar → produk penjahit
    const varian = {}; rows.forEach(r => { const k = kunci(r.produk); (varian[k] = varian[k] || new Set()).add(String(r.varian || '')) })
    const m = {}; Object.entries(varian).forEach(([k, vs]) => { const c = PJ.cocok[k]; if (c && c.status === 'bukan') return m[k] = { status: 'bukan' }
      // Harga penjahit hanya untuk yang sudah disetujui; tebakan = saran (sebagian seragam dibeli dari toko lain)
      if (c && c.status === 'cocok' && c.produk) return m[k] = { produk: c.produk, status: 'cocok' }
      const saran = tebak(k, [...vs]); m[k] = saran ? { saran, status: 'belum' } : { status: SERAGAM.test(k) && SEKOLAH.test(k) ? 'belum' : 'lain' } })
    return m
  }
  function terapkan(rows) {
    const peta = petakan(rows); let n = 0, hppLama = 0, hppBaru = 0
    const out = rows.map(r => { const p = peta[kunci(r.produk)]; if (!p?.produk) return r; const u = ukuran(p.produk, r.varian); if (!u) return r
      const hpp = (+r.qty || 0) * u.harga; n++; hppLama += +r.hpp || 0; hppBaru += hpp; return { ...r, hpp, profit: (+r.omzet || 0) - hpp, _pj: true } })
    STAT = { peta, n, hppLama, hppBaru }
    return out
  }
  window._pjInfo = () => ({ ada: !!PJ, cocok: STAT ? STAT.n : null, baris: lastRows ? lastRows.length : 0, toko: TOKO })   // untuk uji
  const asli = window.rebuildAllData
  // Simpan baris ASLI (sebelum modal diganti) supaya bisa diolah ulang setelah harga / pencocokan berubah
  window.rebuildAllData = function (rows) { if (!rows || !rows.some(r => r._pj)) lastRows = rows; const r = asli(PJ ? terapkan(lastRows || rows) : rows); window._rowsTerakhir = lastRows || rows; return r }
  async function muat() {
    const db = _app.firestore()
    const [h, c] = await Promise.all([db.collection('harga_penjahit').doc(TOKO).get(), db.collection('settings').doc('cocok_penjahit').get()])
    PJ = h.exists ? { h: h.data().h || {}, at: h.data().updatedAt || '', cocok: (c.exists && c.data().m) || {} } : null
  }
  function kartu() {
    let box = document.getElementById('pjKartu')
    if (!box) { const tab = document.getElementById('tab-dashboard'); if (!tab) return; box = document.createElement('div'); box.id = 'pjKartu'; box.className = 'card card-full'; tab.insertBefore(box, tab.firstChild) }
    if (!PJ) { box.innerHTML = '<div style="font-size:.8rem;color:#92400e">🧵 Harga penjahit Harmonis Sentral belum terbit — buka Sistem Penjahit (Admin/Owner) sekali.</div>'; return }
    if (!STAT) { box.innerHTML = ''; return }
    const belum = Object.entries(STAT.peta).filter(([, v]) => v.status === 'belum').map(([k]) => k).sort(), oto = []
    const admin = _peranAnalitik === 'admin', opsi = Object.keys(PJ.h).sort()
    box.innerHTML = `<div class="card-title">🧵 Modal seragam dari Sistem Penjahit (Harmonis Sentral)</div>
      <div style="font-size:.8rem;color:#334155;line-height:1.6">${STAT.n.toLocaleString('id-ID')} baris penjualan memakai harga penjahit toko Harmonis Sentral (diperbarui ${esc(String(PJ.at).slice(0, 10).split('-').reverse().join('/'))}). Modal baris itu: Olsera ${rp(STAT.hppLama)} → penjahit <b>${rp(STAT.hppBaru)}</b>.
      ${oto.length ? `<br>${oto.length} nama barang dicocokkan otomatis: ${oto.slice(0, 6).map(([k, v]) => esc(k) + ' → ' + esc(v.produk)).join('; ')}${oto.length > 6 ? '; …' : ''}` : ''}</div>
      ${belum.length ? `<details style="margin-top:8px"${admin ? ' open' : ''}><summary style="cursor:pointer;font-size:.8rem;font-weight:700;color:#991b1b">${belum.length} seragam belum disetujui (modal masih dari Olsera) — pilih produk penjahit, atau "Bukan dari penjahit" bila dibeli dari toko lain</summary>
        <div style="overflow-x:auto;margin-top:6px"><table style="font-size:.78rem"><tr><th>Nama barang (Olsera)</th><th>Produk di Sistem Penjahit</th></tr>${belum.slice(0, 80).map(k => `<tr><td><b>${esc(k)}</b></td><td>${admin ? `<select data-k="${esc(k)}" onchange="pjPilih(this)" style="max-width:260px"><option value="">${STAT.peta[k].saran ? '— saran: ' + esc(STAT.peta[k].saran) + ' —' : '— pilih —'}</option>${opsi.map(o => `<option>${esc(o)}</option>`).join('')}<option value="__bukan">✕ Bukan dari penjahit (beli dari toko lain)</option></select>${STAT.peta[k].saran ? ` <button type="button" class="pbtn" style="padding:3px 10px" onclick="pjPilih({dataset:{k:'${esc(k).replace(/'/g, "\\'")}'},value:'${esc(STAT.peta[k].saran).replace(/'/g, "\\'")}'})">✓ Benar</button>` : ''}` : '—'}</td></tr>`).join('')}</table></div></details>` : ''}`
  }
  window.pjPilih = async sel => {
    const k = sel.dataset.k, v = sel.value; if (!v) return
    const isi = v === '__bukan' ? { produk: '', status: 'bukan' } : { produk: v, status: 'cocok' }
    try { const ref = _app.firestore().collection('settings').doc('cocok_penjahit'), FP = firebase.firestore.FieldPath
      const val = { ...isi, oleh: _currentUserName || '', at: new Date().toISOString() }
      try { await ref.update(new FP('m', k), val) } catch (e) { if (e.code === 'not-found') { await ref.set({ m: {} }); await ref.update(new FP('m', k), val) } else throw e }
      PJ.cocok[k] = isi; if (lastRows) window.rebuildAllData(lastRows); kartu()
    } catch (e) { alert('Gagal menyimpan: ' + e.message) }
  }
  const mulai = () => _fbReady.then(async () => { try { await muat() } catch (e) { console.warn('harga_penjahit', e) }
    // Data bisa sudah dimuat sebelum modul ini aktif → ambil dari rebuildAllData terakhir
    if (!lastRows && window._rowsTerakhir) lastRows = window._rowsTerakhir
    if (lastRows && PJ) window.rebuildAllData(lastRows); kartu()
    const asliRB = window.rebuildAllData; window.rebuildAllData = function (rows) { const r = asliRB(rows); setTimeout(kartu, 0); return r } }).catch(() => {})
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mulai); else mulai()
})()
