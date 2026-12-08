// Laku gabungan = terjual langsung (SKU Olsera) + terpakai untuk barang custom.
// Pemakaian custom: penjualan_custom_ringkas/{YYYY-MM} {j:[{k: jenis, q}]} (Analitik → 🧵 Barang Custom)
// × resep bahan settings/resep_custom {list:[{kata, bahan:[{sku, qty}]}]} (disalin otomatis dari Stok Manager → Daftar Belanja → Resep custom).
// Hanya Owner/Admin HQ (data custom tidak untuk staf).
(function () {
  let resep = [], bulan = {}, siap = false, kunciCache = '', cache = {}
  window.LG_ADA = false
  const kataResep = r => String(r.kata || '').toUpperCase().split(',').map(t => t.trim()).filter(Boolean)
  // Resep untuk satu jenis: kata kunci terpanjang yang terkandung di nama jenis (sama dengan Stok Manager)
  function resepUntuk(jenis) { let best = null, pj = 0; resep.forEach(r => kataResep(r).forEach(k => { if (jenis.includes(k) && k.length > pj) { best = r; pj = k.length } })); return best }
  const labelBulan = id => { const [y, m] = String(id).split('-'); return (typeof NAMA_BLN !== 'undefined' ? NAMA_BLN[+m] : m) + '-' + String(y).slice(2) }

  // Per SKU: array qty custom sejajar BULAN
  function perSku() {
    const k = (BULAN || []).join() + '|' + Object.keys(bulan).length + '|' + resep.length
    if (k === kunciCache) return cache
    kunciCache = k; cache = {}
    const idx = {}; (BULAN || []).forEach((b, i) => { idx[b] = i })
    Object.entries(bulan).forEach(([id, j]) => { const i = idx[labelBulan(id)]; if (i === undefined) return
      j.forEach(({ k: jenis, q }) => { const r = resepUntuk(String(jenis || '').toUpperCase()); if (!r) return
        ;(r.bahan || []).forEach(b => { const K = String(b.sku || '').toUpperCase(), v = (+q || 0) * (+b.qty || 0); if (!K || !(v > 0)) return
          ;(cache[K] = cache[K] || new Array(BULAN.length).fill(0))[i] += v }) }) })
    return cache
  }
  // Qty custom produk (semua SKU-nya) untuk indeks bulan terpilih
  window.pakaiCustom = function (p, fidx) {
    if (!window.LG_ADA) return 0
    const m = perSku(); let t = 0
    ;(p.skus || []).forEach(s => { const a = m[String(s).toUpperCase()]; if (a) fidx.forEach(i => { t += a[i] || 0 }) })
    return Math.round(t)
  }
  // Per tahun: {2025: qty, ...}
  window.pakaiCustomTahun = function (p) {
    if (!window.LG_ADA) return {}
    const m = perSku(), o = {}
    ;(p.skus || []).forEach(s => { const a = m[String(s).toUpperCase()]; if (a) a.forEach((v, i) => { if (!v) return; const y = '20' + String(BULAN[i]).slice(-2); o[y] = (o[y] || 0) + v }) })
    Object.keys(o).forEach(y => { o[y] = Math.round(o[y]) })
    return o
  }

  async function muat() {
    try {
      const db = _app.firestore()
      const [rs, rr] = await Promise.all([db.collection('settings').doc('resep_custom').get(), db.collection('penjualan_custom_ringkas').get()])
      resep = rs.exists ? (rs.data().list || []) : []
      bulan = {}; rr.forEach(d => { bulan[d.id] = d.data().j || [] })
      window.LG_ADA = resep.length > 0 && Object.keys(bulan).length > 0
      window.LG_INFO = !resep.length ? 'Belum ada resep custom (Stok Manager → Daftar Belanja → Resep barang custom)' : !Object.keys(bulan).length ? 'Belum ada data barang custom' : ''
      kunciCache = ''
      if (typeof filterTopProduk === 'function') filterTopProduk()
    } catch (e) { console.warn('laku gabungan', e) }
  }
  // Tunggu peran & data siap, lalu muat (sekali)
  let n = 0
  const tunggu = () => {
    if (siap) return
    if (typeof _peranAnalitik !== 'undefined' && _peranAnalitik === 'admin' && !(typeof _OUTLET !== 'undefined' && _OUTLET) && typeof _app !== 'undefined' && _app && typeof TOP_PRODUK !== 'undefined' && TOP_PRODUK.length) { siap = true; return muat() }
    if (++n < 240) setTimeout(tunggu, 500)
  }
  window.addEventListener('load', () => setTimeout(tunggu, 500))
  window.muatLakuGabungan = muat
})()
