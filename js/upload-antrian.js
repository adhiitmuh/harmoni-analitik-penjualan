// Upload data penjualan oleh Staff → masuk antrean, baru diolah setelah Owner/Admin HQ menyetujui.
// Semua upload tercatat (siapa, kapan, file, bulan, status) di harmoni-indonesia `upload_data/{id}`:
//   {olehUid, oleh, at, files[], bulan[], baris, status: 'menunggu'|'disetujui'|'ditolak'|'langsung', diputusOleh, diputusAt, alasan}
//   Data mentah per bulan (hanya untuk antrean staff): upload_data/{id}/bulan/{bulanId} {bulan, rows}
(function () {
  const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
  const db = () => _app.firestore()
  const uid = () => _app?.auth?.().currentUser?.uid || ''
  const admin = () => typeof _peranAnalitik !== 'undefined' && _peranAnalitik === 'admin' && !(typeof _OUTLET !== 'undefined' && _OUTLET)
  const staf = () => typeof _peranAnalitik !== 'undefined' && _peranAnalitik === 'operator'
  const waktu = t => { const d = t?.toDate ? t.toDate() : t?.seconds ? new Date(t.seconds * 1000) : t ? new Date(t) : null; if (d && isNaN(d)) return ''; return d ? d.toLocaleString('id-ID', { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '' }
  const LABEL = { menunggu: ['⏳ Menunggu persetujuan', '#b45309', '#fffbeb'], disetujui: ['✓ Disetujui & diolah', '#166534', '#dcfce7'], ditolak: ['✕ Ditolak', '#b91c1c', '#fee2e2'], langsung: ['✓ Diupload Owner/Admin', '#034543', '#e7f2f1'] }

  // Dipanggil di awal finishUpload: Staff → simpan ke antrean, jangan diolah (return true)
  window.antrianUpload = function (rawRows, nFiles, st, errors) {
    if (!staf()) return false
    ;(async () => {
      try {
        await _fbReady
        const files = (window._namaFileUpload || []).slice(0, 40)
        const per = {}; rawRows.forEach(r => { (per[r.bulan] = per[r.bulan] || []).push(r) })
        const ref = db().collection('upload_data').doc()
        await ref.set({ olehUid: uid(), oleh: _currentUserName || '', at: firebase.firestore.FieldValue.serverTimestamp(), files, bulan: Object.keys(per), baris: rawRows.length, status: 'menunggu' })
        for (const [b, rows] of Object.entries(per)) await ref.collection('bulan').doc(b.replace(/[^a-zA-Z0-9]/g, '-')).set({ bulan: b, rows })
        st.textContent = `📨 ${Object.keys(per).length} bulan (${rawRows.length} transaksi) terkirim — menunggu persetujuan Owner sebelum diolah` + (errors.length ? ` · ⚠️ ${errors.length} file dilewati` : '')
        if (errors.length) setTimeout(() => alert('File yang dilewati:\n\n• ' + errors.join('\n• ')), 50)
        muatRiwayat()
      } catch (e) { console.error(e); st.textContent = '⚠️ Gagal mengirim upload: ' + (e.code || e.message) }
    })()
    return true
  }
  // Owner/Admin upload langsung → catat di riwayat
  window.catatUploadLangsung = function (rawRows) {
    if (!admin() || window._sedangSetujui) return
    _fbReady.then(() => db().collection('upload_data').add({ olehUid: uid(), oleh: _currentUserName || '', at: firebase.firestore.FieldValue.serverTimestamp(),
      files: (window._namaFileUpload || []).slice(0, 40), bulan: [...new Set(rawRows.map(r => r.bulan))], baris: rawRows.length, status: 'langsung' })).catch(e => console.warn('catat upload', e))
  }

  let riwayat = []
  async function muatRiwayat() {
    try {
      await _fbReady
      let q = db().collection('upload_data')
      if (!admin()) q = q.where('olehUid', '==', uid())
      const sn = await q.get()
      riwayat = sn.docs.map(d => ({ id: d.id, ...d.data() })).sort((a, b) => (b.at?.seconds || 0) - (a.at?.seconds || 0)).slice(0, 60)
      gambarTombol(); const m = document.getElementById('upModal'); if (m) isiModal(m)
    } catch (e) { console.warn('riwayat upload', e) }
  }

  function gambarTombol() {
    let b = document.getElementById('upRiwayatBtn')
    if (!b) {
      b = document.createElement('button'); b.id = 'upRiwayatBtn'; b.type = 'button'; b.onclick = bukaModal
      b.style.cssText = 'padding:4px 12px;background:#fff;color:#034543;border:1.5px solid #034543;border-radius:20px;font-size:.74rem;font-weight:700;cursor:pointer;white-space:nowrap'
      if (admin()) document.getElementById('globalUploadStatus')?.insertAdjacentElement('afterend', b)
      else document.getElementById('upStafBar')?.appendChild(b)
    }
    const n = riwayat.filter(r => r.status === 'menunggu').length
    b.innerHTML = admin() ? `📥 Riwayat upload${n ? ` <span style="background:#dc2626;color:#fff;border-radius:999px;padding:0 6px;margin-left:2px">${n}</span>` : ''}` : '🕘 Riwayat upload saya'
  }

  function bukaModal() {
    const bg = document.createElement('div'); bg.id = 'upModal'
    bg.style.cssText = 'position:fixed;inset:0;background:rgba(15,23,42,.55);z-index:9999;display:flex;align-items:flex-start;justify-content:center;padding:max(16px,4vh) 12px;overflow:auto'
    bg.onclick = e => { if (e.target === bg) bg.remove() }
    document.body.appendChild(bg); isiModal(bg)
  }
  function isiModal(bg) {
    const tunggu = riwayat.filter(r => r.status === 'menunggu')
    const baris = r => { const [t, c, w] = LABEL[r.status] || [r.status, '#475569', '#f1f5f9']
      return `<div style="border-top:1px solid #e2e8f0;padding:10px 0;font-size:.8rem">
        <div style="display:flex;justify-content:space-between;gap:8px;flex-wrap:wrap"><b>${esc(r.oleh || '-')}</b><span style="color:#64748b">${esc(waktu(r.at))}</span></div>
        <div style="color:#475569;margin-top:2px">${(r.bulan || []).map(esc).join(', ') || '-'} · ${Number(r.baris || 0).toLocaleString('id-ID')} transaksi · ${(r.files || []).length} file</div>
        ${(r.files || []).length ? `<div style="color:#94a3b8;font-size:.72rem;overflow-wrap:anywhere">${(r.files || []).slice(0, 6).map(esc).join(' · ')}${r.files.length > 6 ? ' …' : ''}</div>` : ''}
        <div style="margin-top:5px;display:flex;gap:8px;align-items:center;flex-wrap:wrap"><span style="background:${w};color:${c};border-radius:6px;padding:2px 8px;font-weight:700;font-size:.72rem">${t}</span>
          ${r.diputusOleh ? `<span style="color:#64748b;font-size:.72rem">oleh ${esc(r.diputusOleh)} · ${esc(waktu(r.diputusAt))}${r.alasan ? ' · “' + esc(r.alasan) + '”' : ''}</span>` : ''}
          ${admin() && r.status === 'menunggu' ? `<button type="button" data-setuju="${esc(r.id)}" style="margin-left:auto;background:#166534;color:#fff;border:0;border-radius:8px;padding:6px 12px;font-weight:700;cursor:pointer">✓ Setujui & olah</button>
            <button type="button" data-tolak="${esc(r.id)}" style="background:#fff;color:#b91c1c;border:1.5px solid #fca5a5;border-radius:8px;padding:5px 10px;font-weight:700;cursor:pointer">Tolak</button>` : ''}</div></div>` }
    bg.innerHTML = `<div style="background:#fff;border-radius:14px;max-width:560px;width:100%;padding:16px">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px"><b style="font-size:1rem">${admin() ? '📥 Upload data penjualan' : '🕘 Riwayat upload saya'}</b>
        <button type="button" data-x style="border:1.5px solid #94a3b8;background:#f1f5f9;border-radius:8px;padding:5px 12px;font-weight:700;cursor:pointer">✕ Tutup</button></div>
      <p style="font-size:.75rem;color:#64748b;margin:4px 0 8px">${admin() ? 'Upload dari Staff baru diolah setelah disetujui. Menyetujui akan <b>mengganti data bulan yang sama</b> dengan isi upload itu.' : 'Upload Bapak/Ibu diolah setelah disetujui Owner.'}</p>
      <div data-status style="font-size:.78rem;color:#034543;font-weight:600"></div>
      ${admin() && tunggu.length ? `<div style="font-weight:800;font-size:.85rem;margin-top:6px">Menunggu persetujuan (${tunggu.length})</div>${tunggu.map(baris).join('')}` : ''}
      <div style="font-weight:800;font-size:.85rem;margin-top:10px">Riwayat</div>
      ${riwayat.filter(r => !admin() || r.status !== 'menunggu').map(baris).join('') || '<div style="color:#94a3b8;font-size:.8rem;padding:8px 0">Belum ada upload</div>'}</div>`
    bg.querySelector('[data-x]').onclick = () => bg.remove()
    bg.querySelectorAll('[data-setuju]').forEach(b => b.onclick = () => setujui(b.dataset.setuju, bg))
    bg.querySelectorAll('[data-tolak]').forEach(b => b.onclick = () => tolak(b.dataset.tolak, bg))
  }

  async function setujui(id, bg) {
    const r = riwayat.find(x => x.id === id); if (!r) return
    if (!confirm(`Setujui upload ${r.oleh || ''}?\n\nData bulan ${(r.bulan || []).join(', ')} akan diganti dengan isi upload ini lalu diolah.`)) return
    const st = bg.querySelector('[data-status]'); st.textContent = '⏳ Mengolah data…'
    try {
      const sn = await db().collection('upload_data').doc(id).collection('bulan').get()
      const rows = []; sn.forEach(d => rows.push(...(d.data().rows || [])))
      if (!rows.length) throw new Error('data upload kosong')
      window._sedangSetujui = true; window._namaFileUpload = r.files || []
      const stUtama = document.getElementById('globalUploadStatus') || st
      finishUpload(rows, (r.files || []).length || 1, stUtama, [])
      if (window._janjiSimpan) await window._janjiSimpan
      if (window._gagalSimpan) throw window._gagalSimpan
      await db().collection('upload_data').doc(id).update({ status: 'disetujui', diputusOleh: _currentUserName || '', diputusAt: firebase.firestore.FieldValue.serverTimestamp() })
      await Promise.all(sn.docs.map(d => d.ref.delete()).map(p => p.catch(() => {})))   // data sudah masuk penjualan — salinan mentah dihapus
      st.textContent = '✓ Disetujui & data sudah diolah'
      await muatRiwayat()
    } catch (e) { console.error(e); st.textContent = '⚠️ Gagal: ' + (e.code || e.message) }
    finally { window._sedangSetujui = false }
  }
  async function tolak(id, bg) {
    const alasan = prompt('Alasan menolak (opsional, terlihat oleh pengupload):', '')
    if (alasan === null) return
    try {
      await db().collection('upload_data').doc(id).update({ status: 'ditolak', alasan: alasan.trim().slice(0, 200), diputusOleh: _currentUserName || '', diputusAt: firebase.firestore.FieldValue.serverTimestamp() })
      const sn = await db().collection('upload_data').doc(id).collection('bulan').get()
      await Promise.all(sn.docs.map(d => d.ref.delete()))
      await muatRiwayat()
    } catch (e) { bg.querySelector('[data-status]').textContent = '⚠️ Gagal: ' + (e.code || e.message) }
  }

  // Staff: bar upload sendiri (bar Periode disembunyikan untuk Staff)
  function pasangBarStaf() {
    if (document.getElementById('upStafBar')) return
    const main = document.querySelector('.main'); if (!main) return
    const bar = document.createElement('div'); bar.id = 'upStafBar'
    bar.style.cssText = 'display:flex;flex-wrap:wrap;gap:8px;align-items:center;background:#fff;border:1px solid #e2e8f0;border-radius:12px;padding:10px 12px;margin-bottom:14px'
    bar.innerHTML = `<label style="padding:6px 14px;background:#034543;color:#fff;border-radius:20px;font-size:.78rem;font-weight:700;cursor:pointer">📤 Upload data penjualan Olsera
        <input type="file" id="stafOlseraInput" accept=".xlsx,.zip" multiple style="display:none"></label>
      <span style="font-size:.74rem;color:#64748b">Diolah setelah disetujui Owner</span>
      <span id="stafUploadStatus" style="font-size:.74rem;color:#034543;font-weight:600"></span>`
    main.prepend(bar)
    bar.querySelector('#stafOlseraInput').onchange = e => { const st = document.getElementById('stafUploadStatus'); st.textContent = '⏳ Membaca file…'; loadXlsxThen(() => bukaZipLalu(e.target.files, st), st); e.target.value = '' }
  }

  let n = 0
  const mulai = () => {
    if (typeof _peranAnalitik === 'undefined' || !_peranAnalitik || !_app || !document.querySelector('.header .badge') || document.querySelector('.header .badge').textContent === 'Memuat…') { if (++n < 240) return setTimeout(mulai, 500); return }
    if (typeof _OUTLET !== 'undefined' && _OUTLET) return
    if (staf()) pasangBarStaf()
    if (admin() || staf()) { gambarTombol(); muatRiwayat() }
  }
  window.addEventListener('load', () => setTimeout(mulai, 800))
})()
