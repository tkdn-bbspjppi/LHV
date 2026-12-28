const { useState, useEffect } = React;
console.log('[LHV] app.jsx versi 2026-11-26 (keterangan opsional) dimuat');
// Logo dimuat dari folder assets/ (statis, tidak perlu bundler)
const logoKemenperin = 'assets/logo-kemenperin.png';
const logoBBS = 'assets/logo-bbspjppi.png';

// ==========================================
// MODAL PRATINJAU & CROP MANUAL PDF
// ==========================================
function LhvPreviewModal({ data, onClose, onDownload }) {
  const hostRef = React.useRef(null);
  const [info, setInfo] = React.useState('');
  const [renderErr, setRenderErr] = React.useState('');
  const [zoom, setZoom] = React.useState(0.8);

  React.useEffect(() => {
    if (!data || !data.blob || !hostRef.current) return;
    let batal = false;
    setInfo('Menggambar halaman...'); setRenderErr('');
    const host = hostRef.current;
    host.innerHTML = '';
    if (!window.docx || !window.docx.renderAsync) {
      setRenderErr('Pustaka pratinjau (docx-preview) gagal dimuat. Periksa koneksi internet lalu muat ulang halaman.');
      return;
    }
    window.docx.renderAsync(data.blob, host, null, {
      className: 'lhv-docx', inWrapper: true, breakPages: true, ignoreWidth: false, ignoreHeight: false,
      renderHeaders: true, renderFooters: true, renderFootnotes: false, useBase64URL: true,
    }).then(() => {
      if (batal) return;
      const n = host.querySelectorAll('section.lhv-docx').length;
      setInfo(n + ' halaman');
    }).catch((e) => { if (!batal) setRenderErr('Gagal menampilkan pratinjau: ' + (e && e.message ? e.message : e)); });
    return () => { batal = true; };
  }, [data]);

  if (!data) return null;
  return (
    <div style={{ position: 'fixed', inset: 0, backgroundColor: 'rgba(0,0,0,0.6)', zIndex: 9999, display: 'flex', flexDirection: 'column' }}>
      <div style={{ display: 'flex', gap: '10px', alignItems: 'center', padding: '10px 16px', backgroundColor: '#fff', borderBottom: '1px solid #ddd', flexWrap: 'wrap' }}>
        <strong style={{ fontSize: '15px' }}>👁️ Pratinjau LHV</strong>
        <span style={{ fontSize: '12px', color: '#666' }}>{data.filename} {info ? '• ' + info : ''}</span>
        <span style={{ flex: 1 }} />
        <label style={{ fontSize: '12px' }}>Zoom:
          <select value={zoom} onChange={(e) => setZoom(Number(e.target.value))} style={{ marginLeft: '6px' }}>
            <option value={0.5}>50%</option><option value={0.65}>65%</option><option value={0.8}>80%</option><option value={1}>100%</option><option value={1.25}>125%</option>
          </select>
        </label>
        <button type="button" onClick={onDownload} style={{ padding: '8px 14px', backgroundColor: '#2e7d32', color: '#fff', border: 'none', borderRadius: '4px', cursor: 'pointer', fontWeight: 'bold' }}>⬇ Unduh Word</button>
        <button type="button" onClick={onClose} style={{ padding: '8px 14px', backgroundColor: '#eee', border: '1px solid #ccc', borderRadius: '4px', cursor: 'pointer' }}>Tutup</button>
      </div>
      <div style={{ flex: 1, overflow: 'auto', backgroundColor: '#6b6f76', padding: '16px 0' }}>
        {data.warnings && data.warnings.length > 0 && (
          <div style={{ maxWidth: '820px', margin: '0 auto 12px', padding: '10px 14px', backgroundColor: '#fff8e1', border: '1px solid #ffe082', borderRadius: '6px', fontSize: '13px', color: '#7a5b00' }}>
            {data.warnings.map((w, i) => <div key={i}>⚠️ {w}</div>)}
          </div>
        )}
        {renderErr && <div style={{ maxWidth: '820px', margin: '0 auto', padding: '14px', backgroundColor: '#ffebee', borderRadius: '6px', color: '#b71c1c' }}>{renderErr}</div>}
        <div style={{ display: 'flex', justifyContent: 'center' }}>
          <div ref={hostRef} style={{ zoom: zoom }} />
        </div>
      </div>
      <style>{'.lhv-docx-wrapper{background:transparent!important;padding:0!important} .lhv-docx-wrapper>section.lhv-docx{box-shadow:0 2px 10px rgba(0,0,0,.45);margin-bottom:14px!important}'}</style>
    </div>
  );
}

function LhvLivePane({ build, onClose, kekurangan, peringatan }) {
  const hostRef = React.useRef(null);
  const scrollRef = React.useRef(null);
  const timerRef = React.useRef(null);
  const lastSigRef = React.useRef('');
  const genRef = React.useRef(0);
  const busyRef = React.useRef(false);
  const [auto, setAuto] = React.useState(true);
  const [zoom, setZoom] = React.useState(0.6);
  const [status, setStatus] = React.useState('Menunggu isian...');
  const [pages, setPages] = React.useState([]);
  const [error, setError] = React.useState('');
  const [showCek, setShowCek] = React.useState(true);

  const signature = () => {
    try {
      return JSON.stringify(build.signatureOf(), (k, v) => {
        if (typeof File !== 'undefined' && v instanceof File) return 'F:' + v.name + ':' + v.size + ':' + v.lastModified;
        if (typeof Blob !== 'undefined' && v instanceof Blob) return 'B:' + v.size + ':' + v.type;
        return v;
      });
    } catch (e) { return String(Math.random()); }
  };

  const refresh = async (force) => {
    if (!hostRef.current) return;
    const sig = signature();
    if (!force && sig === lastSigRef.current) return;
    if (busyRef.current) { timerRef.current = setTimeout(() => refresh(force), 1200); return; }
    busyRef.current = true;
    const myGen = ++genRef.current;
    setStatus('Memperbarui pratinjau...'); setError('');
    try {
      const { blob } = await build.make();
      if (myGen !== genRef.current) return;
      if (!window.docx || !window.docx.renderAsync) throw new Error('Pustaka pratinjau (docx-preview) gagal dimuat. Periksa koneksi internet lalu muat ulang halaman.');
      const tmp = document.createElement('div');
      await window.docx.renderAsync(blob, tmp, null, {
        className: 'lhv-docx', inWrapper: true, breakPages: true, ignoreWidth: false, ignoreHeight: false,
        renderHeaders: true, renderFooters: true, renderFootnotes: false, useBase64URL: true,
      });
      if (myGen !== genRef.current || !hostRef.current) return;
      const top = scrollRef.current ? scrollRef.current.scrollTop : 0;
      hostRef.current.replaceChildren(...Array.from(tmp.childNodes));
      if (scrollRef.current) scrollRef.current.scrollTop = top;
      const secs = Array.from(hostRef.current.querySelectorAll('section.lhv-docx'));
      setPages(secs.map((sec, idx) => {
        const t = (sec.innerText || '').replace(/\s+/g, ' ').trim();
        return (idx + 1) + '. ' + (t.slice(0, 42) || '(gambar)');
      }));
      lastSigRef.current = sig;
      setStatus('Diperbarui ' + new Date().toLocaleTimeString('id-ID') + ' • ' + secs.length + ' halaman');
    } catch (e) {
      if (myGen === genRef.current) { setError(e && e.message ? e.message : String(e)); setStatus('Gagal memperbarui'); }
    } finally { busyRef.current = false; }
  };

  // Setiap render induk (isian berubah) -> jadwalkan pembaruan setelah jeda 1,8 detik
  React.useEffect(() => {
    if (!auto) return;
    clearTimeout(timerRef.current);
    timerRef.current = setTimeout(() => refresh(false), 1800);
    return () => clearTimeout(timerRef.current);
  });
  React.useEffect(() => () => { genRef.current++; }, []);

  const jump = (idx) => {
    const secs = hostRef.current ? hostRef.current.querySelectorAll('section.lhv-docx') : [];
    const el = secs[idx];
    if (el && scrollRef.current) scrollRef.current.scrollTo({ top: el.getBoundingClientRect().top - scrollRef.current.getBoundingClientRect().top + scrollRef.current.scrollTop - 8, behavior: 'smooth' });
  };

  const btn = { padding: '5px 10px', border: '1px solid #ccc', borderRadius: '4px', backgroundColor: '#fff', cursor: 'pointer', fontSize: '12px' };
  return (
    <div style={{ position: 'fixed', top: 0, right: 0, bottom: 0, width: window.innerWidth < 1000 ? '100vw' : '50vw', zIndex: 900, display: 'flex', flexDirection: 'column', backgroundColor: '#6b6f76', boxShadow: '-4px 0 14px rgba(0,0,0,0.25)' }}>
      <div style={{ backgroundColor: '#fff', padding: '8px 12px', borderBottom: '1px solid #ddd' }}>
        <div style={{ display: 'flex', gap: '8px', alignItems: 'center', flexWrap: 'wrap' }}>
          <strong style={{ fontSize: '14px' }}>🖥️ Pratinjau Langsung</strong>
          <span style={{ fontSize: '11px', color: error ? '#c62828' : '#666' }}>{status}</span>
          <span style={{ flex: 1 }} />
          <label style={{ fontSize: '12px' }}><input type="checkbox" checked={auto} onChange={(e) => setAuto(e.target.checked)} /> Otomatis</label>
          <button type="button" style={btn} onClick={() => refresh(true)}>⟳ Segarkan</button>
          <select value={zoom} onChange={(e) => setZoom(Number(e.target.value))} style={{ fontSize: '12px' }}>
            <option value={0.4}>40%</option><option value={0.5}>50%</option><option value={0.6}>60%</option><option value={0.75}>75%</option><option value={1}>100%</option>
          </select>
          <select value="" onChange={(e) => e.target.value !== '' && jump(Number(e.target.value))} style={{ fontSize: '12px', maxWidth: '170px' }}>
            <option value="">Lompat ke halaman...</option>
            {pages.map((t, i) => <option key={i} value={i}>{t}</option>)}
          </select>
          <button type="button" style={btn} onClick={onClose}>✕ Tutup</button>
        </div>
        {(kekurangan.length > 0 || peringatan.length > 0) && (
          <div style={{ marginTop: '6px', fontSize: '12px' }}>
            <span onClick={() => setShowCek(!showCek)} style={{ cursor: 'pointer', color: '#bf360c', fontWeight: 'bold' }}>
              {showCek ? '▾' : '▸'} ⚠️ Perlu dilengkapi ({kekurangan.length + peringatan.length})
            </span>
            {showCek && (
              <div style={{ marginTop: '4px', color: '#7a5b00', maxHeight: '90px', overflow: 'auto' }}>
                {kekurangan.length > 0 && <div>Isian kosong: {kekurangan.join(', ')}</div>}
                {peringatan.map((w, i) => <div key={i}>{w}</div>)}
              </div>
            )}
          </div>
        )}
        {error && <div style={{ marginTop: '6px', fontSize: '12px', color: '#b71c1c' }}>{error}</div>}
      </div>
      <div ref={scrollRef} style={{ flex: 1, overflow: 'auto', padding: '12px 0' }}>
        <div style={{ display: 'flex', justifyContent: 'center' }}>
          <div ref={hostRef} style={{ zoom: zoom }} />
        </div>
      </div>
      <style>{'.lhv-docx-wrapper{background:transparent!important;padding:0!important} .lhv-docx-wrapper>section.lhv-docx{box-shadow:0 2px 10px rgba(0,0,0,.45);margin-bottom:14px!important}'}</style>
    </div>
  );
}

function PdfCropModal({ file, initialRects, isFormulir, onSave, onClose }) {
  const [pages, setPages] = useState([]); // [{ pageNum, canvas, rect: {x,y,w,h}, included: true }]
  const [activeIdx, setActiveIdx] = useState(0);
  const [loading, setLoading] = useState(true);
  const [dragState, setDragState] = useState(null);
  const overlayRef = React.useRef(null);
  const resultRef = React.useRef(null);
  const isImg = !!(file && file.type && file.type.startsWith('image/'));
  // Ukuran lebar gambar di Word (mm). null = ikuti pengaturan layout otomatis.
  const [widthMm, setWidthMm] = useState(
    initialRects && initialRects[0] && initialRects[0].widthMm ? initialRects[0].widthMm : null
  );
  // Kunci rasio kotak crop: 'free' atau mis. '4:3'
  const [ratio, setRatio] = useState('free');
  const ratioValue = ratio === 'free' ? null : (() => { const [a, b] = ratio.split(':').map(Number); return a / b; })();

  function detectInitialCropRatio(canvas, formMode) {
    const ctx = canvas.getContext('2d');
    const { width, height } = canvas;
    const data = ctx.getImageData(0, 0, width, height).data;
    const mX = formMode ? Math.round(width * 0.03) : 4;
    const mTop = formMode ? Math.round(height * 0.03) : 4;
    const mBot = formMode ? Math.round(height * 0.94) : height - 4;

    const rowInk = new Array(height).fill(0);
    let minX = width, maxX = 0, found = false;

    for (let y = mTop; y < mBot; y++) {
      let count = 0;
      for (let x = mX; x < width - mX; x++) {
        const idx = (y * width + x) * 4;
        if (data[idx + 3] > 10 && (data[idx] < 240 || data[idx + 1] < 240 || data[idx + 2] < 240)) {
          count++;
          if (x < minX) minX = x;
          if (x > maxX) maxX = x;
          found = true;
        }
      }
      rowInk[y] = count;
    }

    if (!found) return { x: 0.05, y: 0.05, w: 0.9, h: 0.9 };

    let minY = mTop;
    while (minY < mBot && rowInk[minY] < 3) minY++;

    let maxY = minY;
    if (formMode) {
      let emptyRun = 0;
      const gapThreshold = Math.round(height * 0.055);
      for (let y = minY; y < mBot; y++) {
        if (rowInk[y] >= 3) {
          maxY = y;
          emptyRun = 0;
        } else {
          emptyRun++;
          if (emptyRun >= gapThreshold && maxY > minY + 100) break;
        }
      }
    } else {
      for (let y = mBot - 1; y >= minY; y--) {
        if (rowInk[y] >= 3) { maxY = y; break; }
      }
    }

    const pad = 16;
    minX = Math.max(0, minX - pad);
    minY = Math.max(0, minY - pad);
    maxX = Math.min(width, maxX + pad);
    maxY = Math.min(height, maxY + pad);

    return {
      x: minX / width,
      y: minY / height,
      w: Math.max(0.05, (maxX - minX) / width),
      h: Math.max(0.05, (maxY - minY) / height),
    };
  }

  useEffect(() => {
    let cancelled = false;
    (async () => {
      try {
        const loaded = [];
        if (isImg) {
          // Gambar JPG/PNG: satu "halaman" berisi gambar utuh (sisi terpanjang dibatasi 4000px agar ringan)
          const objUrl = URL.createObjectURL(file);
          const img = await new Promise((res, rej) => {
            const im = new Image();
            im.onload = () => res(im);
            im.onerror = () => rej(new Error('Gambar tidak dapat dibaca'));
            im.src = objUrl;
          });
          URL.revokeObjectURL(objUrl);
          const sc = Math.min(1, 4000 / Math.max(img.naturalWidth, img.naturalHeight));
          const canvas = document.createElement('canvas');
          canvas.width = Math.max(1, Math.round(img.naturalWidth * sc));
          canvas.height = Math.max(1, Math.round(img.naturalHeight * sc));
          const cctx = canvas.getContext('2d');
          cctx.fillStyle = '#ffffff';
          cctx.fillRect(0, 0, canvas.width, canvas.height);
          cctx.drawImage(img, 0, 0, canvas.width, canvas.height);
          const saved = initialRects && initialRects[0];
          loaded.push({
            pageNum: 1, canvas,
            rect: saved ? { ...saved.rect } : { x: 0, y: 0, w: 1, h: 1 },
            included: true,
            url: canvas.toDataURL('image/jpeg', 0.92),
            thumb: canvas.toDataURL('image/jpeg', 0.45),
          });
          if (!cancelled) { setPages(loaded); setLoading(false); }
          return;
        }
        const buf = await file.arrayBuffer();
        const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
        for (let i = 1; i <= pdf.numPages; i++) {
          const page = await pdf.getPage(i);
          const viewport = page.getViewport({ scale: 2.0 });
          const canvas = document.createElement('canvas');
          canvas.width = viewport.width;
          canvas.height = viewport.height;
          await page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;

          const saved = initialRects && initialRects[i - 1];
          const rect = saved ? { ...saved.rect } : detectInitialCropRatio(canvas, isFormulir);
          const included = saved ? saved.included : true;
          loaded.push({ pageNum: i, canvas, rect, included, url: canvas.toDataURL(), thumb: canvas.toDataURL('image/jpeg', 0.45) });
        }
        if (!cancelled) {
          setPages(loaded);
          setLoading(false);
        }
      } catch (err) {
        alert('Gagal memuat pratinjau: ' + err.message);
        onClose();
      }
    })();
    return () => { cancelled = true; };
  }, [file, isFormulir]);

  const handlePointerDown = (e, mode) => {
    e.stopPropagation();
    e.preventDefault();
    setDragState({
      mode,
      startX: e.clientX,
      startY: e.clientY,
      origRect: { ...pages[activeIdx].rect },
    });
  };

  useEffect(() => {
    if (!dragState) return;
    const onMove = (e) => {
      const box = overlayRef.current && overlayRef.current.getBoundingClientRect();
      if (!box) return;
      const dx = (e.clientX - dragState.startX) / box.width;
      const dy = (e.clientY - dragState.startY) / box.height;
      const r = { ...dragState.origRect };

      if (dragState.mode === 'move') {
        r.x = Math.min(1 - r.w, Math.max(0, r.x + dx));
        r.y = Math.min(1 - r.h, Math.max(0, r.y + dy));
      } else {
        if (dragState.mode.includes('w')) {
          const newX = Math.min(r.x + r.w - 0.04, Math.max(0, r.x + dx));
          r.w += r.x - newX;
          r.x = newX;
        }
        if (dragState.mode.includes('e')) {
          r.w = Math.min(1 - r.x, Math.max(0.04, r.w + dx));
        }
        if (dragState.mode.includes('n')) {
          const newY = Math.min(r.y + r.h - 0.04, Math.max(0, r.y + dy));
          r.h += r.y - newY;
          r.y = newY;
        }
        if (dragState.mode.includes('s')) {
          r.h = Math.min(1 - r.y, Math.max(0.04, r.h + dy));
        }
      }
      if (ratioValue && dragState.mode !== 'move') {
        const cv = pages[activeIdx].canvas;
        const o = dragState.origRect;
        const origBottom = o.y + o.h;
        const origRight = o.x + o.w;
        let nh = (r.w * cv.width / ratioValue) / cv.height;
        let ny = dragState.mode.includes('n') ? origBottom - nh : r.y;
        if (ny < 0) { ny = 0; nh = origBottom; r.w = (nh * cv.height * ratioValue) / cv.width; }
        if (ny + nh > 1) { nh = 1 - ny; r.w = (nh * cv.height * ratioValue) / cv.width; }
        if (dragState.mode.includes('w')) r.x = origRight - r.w;
        r.y = ny; r.h = nh;
      }
      setPages((prev) => prev.map((p, idx) => (idx === activeIdx ? { ...p, rect: r } : p)));
    };
    const onUp = () => setDragState(null);
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
    return () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
    };
  }, [dragState, activeIdx, ratioValue]);

  const applyRectToAll = () => {
    const cur = { ...pages[activeIdx].rect };
    setPages((prev) => prev.map((p) => ({ ...p, rect: { ...cur } })));
  };

  const resetAutoDetect = () => {
    setPages((prev) =>
      prev.map((p, idx) =>
        idx === activeIdx ? { ...p, rect: detectInitialCropRatio(p.canvas, isFormulir) } : p
      )
    );
  };

  const applyRatio = (key) => {
    setRatio(key);
    if (key === 'free' || !current) return;
    const [a, b] = key.split(':').map(Number);
    const t = a / b;
    const c = current.canvas;
    let wPx = c.width, hPx = wPx / t;
    if (hPx > c.height) { hPx = c.height; wPx = hPx * t; }
    const r = { w: wPx / c.width, h: hPx / c.height, x: 0, y: 0 };
    r.x = (1 - r.w) / 2; r.y = (1 - r.h) / 2;
    setPages((prev) => prev.map((p, idx) => (idx === activeIdx ? { ...p, rect: r } : p)));
  };

  const resetFull = () => {
    setRatio('free');
    setPages((prev) => prev.map((p, idx) => (idx === activeIdx ? { ...p, rect: { x: 0, y: 0, w: 1, h: 1 } } : p)));
  };

  // Pratinjau hasil potongan (langsung berubah saat kotak digeser)
  useEffect(() => {
    const cv = resultRef.current;
    const cur = pages[activeIdx];
    if (!cv || !cur) return;
    const sx = Math.round(cur.rect.x * cur.canvas.width);
    const sy = Math.round(cur.rect.y * cur.canvas.height);
    const sw = Math.max(1, Math.round(cur.rect.w * cur.canvas.width));
    const sh = Math.max(1, Math.round(cur.rect.h * cur.canvas.height));
    const scale = Math.min(1, 240 / sw, 260 / sh);
    cv.width = Math.max(1, Math.round(sw * scale));
    cv.height = Math.max(1, Math.round(sh * scale));
    const c2 = cv.getContext('2d');
    c2.fillStyle = '#fff';
    c2.fillRect(0, 0, cv.width, cv.height);
    c2.drawImage(cur.canvas, sx, sy, sw, sh, 0, 0, cv.width, cv.height);
  }, [pages, activeIdx, loading]);

  const handleSave = async () => {
    const blobs = [];
    const rectMeta = pages.map((p) => ({ rect: { ...p.rect }, included: p.included, widthMm: widthMm || null }));
    for (const p of pages) {
      if (!p.included) continue;
      const sx = Math.round(p.rect.x * p.canvas.width);
      const sy = Math.round(p.rect.y * p.canvas.height);
      const sw = Math.max(10, Math.round(p.rect.w * p.canvas.width));
      const sh = Math.max(10, Math.round(p.rect.h * p.canvas.height));

      const out = document.createElement('canvas');
      out.width = sw;
      out.height = sh;
      out.getContext('2d').drawImage(p.canvas, sx, sy, sw, sh, 0, 0, sw, sh);
      const blob = await new Promise((res) => out.toBlob(res, 'image/png'));
      if (blob) blobs.push(blob);
    }
    if (blobs.length === 0) {
      alert('Minimal 1 halaman harus dicentang untuk disertakan.');
      return;
    }
    onSave(blobs, rectMeta);
  };

  const current = pages[activeIdx];

  return (
    <div style={{
      position: 'fixed', top: 0, left: 0, right: 0, bottom: 0,
      backgroundColor: 'rgba(0,0,0,0.72)', zIndex: 9999,
      display: 'flex', alignItems: 'center', justifyContent: 'center', padding: '16px'
    }}>
      <div style={{
        backgroundColor: '#fff', borderRadius: '8px', width: '100%', maxWidth: '1020px',
        height: '90vh', display: 'flex', flexDirection: 'column', overflow: 'hidden',
        boxShadow: '0 10px 30px rgba(0,0,0,0.35)'
      }}>
        {/* Header Modal */}
        <div style={{
          padding: '12px 20px', borderBottom: '1px solid #ddd',
          display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px',
          backgroundColor: '#f8fafc'
        }}>
          <div>
            <div style={{ fontWeight: 'bold', fontSize: '15px', color: '#0d47a1' }}>✂️ Pratinjau & Atur Potongan (Crop) {isImg ? 'Gambar' : 'Halaman PDF'}</div>
            <div style={{ fontSize: '12px', color: '#666' }}>{file.name} — Geser kotak biru atau tarik 4 titik sudutnya agar pas mengikuti pola dokumen</div>
          </div>
          <div style={{ display: 'flex', gap: '8px', alignItems: 'center', flexWrap: 'wrap' }}>
            <button type="button" onClick={resetAutoDetect} style={{
              padding: '7px 12px', fontSize: '12px', backgroundColor: '#fff', color: '#555',
              border: '1px solid #ccc', borderRadius: '4px', cursor: 'pointer'
            }}>
              {isImg ? '🔄 Deteksi Otomatis Tepi' : '🔄 Deteksi Ulang Halaman Ini'}
            </button>
            {isImg && (
              <button type="button" onClick={resetFull} style={{
                padding: '7px 12px', fontSize: '12px', backgroundColor: '#fff', color: '#555',
                border: '1px solid #ccc', borderRadius: '4px', cursor: 'pointer'
              }}>
                ⛶ Gambar Utuh
              </button>
            )}
            {pages.length > 1 && (
              <button type="button" onClick={applyRectToAll} style={{
                padding: '7px 12px', fontSize: '12px', backgroundColor: '#e3f2fd', color: '#1565c0',
                border: '1px solid #90caf9', borderRadius: '4px', cursor: 'pointer', fontWeight: 'bold'
              }}>
                📋 Terapkan ke Semua Halaman
              </button>
            )}
            <button type="button" onClick={handleSave} disabled={loading} style={{
              padding: '8px 16px', fontSize: '12px', backgroundColor: '#2e7d32', color: '#fff',
              border: 'none', borderRadius: '4px', cursor: 'pointer', fontWeight: 'bold'
            }}>
              ✓ Simpan Potongan ({isImg ? '1 Gambar' : pages.filter((p) => p.included).length + ' Hal'})
            </button>
            <button type="button" onClick={onClose} style={{
              padding: '6px 10px', fontSize: '14px', backgroundColor: '#ffebee', color: '#c62828',
              border: '1px solid #ffcdd2', borderRadius: '4px', cursor: 'pointer', fontWeight: 'bold'
            }}>
              ✕
            </button>
          </div>
        </div>

        {/* Body Modal */}
        {loading ? (
          <div style={{ flex: 1, display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#555', fontSize: '14px' }}>
            ⏳ Memuat pratinjau...
          </div>
        ) : (
          <div style={{ flex: 1, display: 'flex', overflow: 'hidden' }}>
            {/* Sidebar Daftar Halaman (hanya PDF) */}
            {!isImg && <div style={{
              width: '175px', borderRight: '1px solid #ddd', backgroundColor: '#f1f5f9',
              overflowY: 'auto', padding: '10px', display: 'flex', flexDirection: 'column', gap: '8px'
            }}>
              {pages.map((p, idx) => (
                <div
                  key={p.pageNum}
                  onClick={() => setActiveIdx(idx)}
                  style={{
                    padding: '6px', borderRadius: '4px', cursor: 'pointer',
                    border: idx === activeIdx ? '2px solid #1976d2' : '1px solid #cbd5e1',
                    backgroundColor: idx === activeIdx ? '#e3f2fd' : '#fff',
                    opacity: p.included ? 1 : 0.45
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '4px', fontSize: '11px' }}>
                    <span style={{ fontWeight: 'bold' }}>Hal. {p.pageNum}</span>
                    <label onClick={(e) => e.stopPropagation()} style={{ display: 'flex', alignItems: 'center', gap: '3px', cursor: 'pointer' }}>
                      <input
                        type="checkbox"
                        checked={p.included}
                        onChange={(e) => {
                          const checked = e.target.checked;
                          setPages((prev) => prev.map((it, i) => (i === idx ? { ...it, included: checked } : it)));
                        }}
                      />
                      <span>Pakai</span>
                    </label>
                  </div>
                  <img src={p.thumb} alt="" style={{ width: '100%', display: 'block', border: '1px solid #e2e8f0' }} />
                </div>
              ))}
            </div>}

            {/* Area Kanvas Utama */}
            <div style={{
              flex: 1, backgroundColor: '#cbd5e1', overflow: 'auto',
              display: 'flex', alignItems: 'center', justifyContent: 'center', padding: '20px'
            }}>
              {current && (
                <div ref={overlayRef} style={{ position: 'relative', display: 'inline-block', userSelect: 'none', boxShadow: '0 4px 16px rgba(0,0,0,0.25)' }}>
                  <img
                    src={current.url}
                    alt={`Halaman ${current.pageNum}`}
                    style={{ maxHeight: '72vh', width: 'auto', display: 'block', pointerEvents: 'none' }}
                  />
                  {/* Kotak Seleksi Crop */}
                  <div
                    onPointerDown={(e) => handlePointerDown(e, 'move')}
                    style={{
                      position: 'absolute',
                      left: `${current.rect.x * 100}%`,
                      top: `${current.rect.y * 100}%`,
                      width: `${current.rect.w * 100}%`,
                      height: `${current.rect.h * 100}%`,
                      border: '2px solid #1976d2',
                      backgroundColor: 'rgba(25, 118, 210, 0.08)',
                      boxShadow: '0 0 0 9999px rgba(0, 0, 0, 0.38)',
                      cursor: 'move',
                      boxSizing: 'border-box'
                    }}
                  >
                    {['nw', 'ne', 'sw', 'se'].map((corner) => (
                      <div
                        key={corner}
                        onPointerDown={(e) => handlePointerDown(e, corner)}
                        style={{
                          position: 'absolute',
                          width: '14px',
                          height: '14px',
                          borderRadius: '50%',
                          backgroundColor: '#1976d2',
                          border: '2px solid #fff',
                          top: corner.includes('n') ? '-7px' : undefined,
                          bottom: corner.includes('s') ? '-7px' : undefined,
                          left: corner.includes('w') ? '-7px' : undefined,
                          right: corner.includes('e') ? '-7px' : undefined,
                          cursor: (corner === 'nw' || corner === 'se') ? 'nwse-resize' : 'nesw-resize',
                          boxShadow: '0 1px 3px rgba(0,0,0,0.4)'
                        }}
                      />
                    ))}
                  </div>
                </div>
              )}
            </div>

            {/* Panel Kanan: Hasil Potongan & Ukuran */}
            <div style={{
              width: '270px', borderLeft: '1px solid #ddd', backgroundColor: '#f8fafc',
              overflowY: 'auto', padding: '12px', display: 'flex', flexDirection: 'column', gap: '12px', fontSize: '12px'
            }}>
              <div>
                <div style={{ fontWeight: 'bold', color: '#0d47a1', marginBottom: '6px' }}>👁️ Hasil Potongan</div>
                <div style={{ backgroundColor: '#fff', border: '1px solid #cbd5e1', borderRadius: '4px', padding: '6px', textAlign: 'center' }}>
                  <canvas ref={resultRef} style={{ maxWidth: '100%', border: '1px solid #e2e8f0' }} />
                </div>
                {current && (() => {
                  const pw = Math.round(current.rect.w * current.canvas.width);
                  const ph = Math.round(current.rect.h * current.canvas.height);
                  const wCm = widthMm ? widthMm / 10 : null;
                  return (
                    <div style={{ marginTop: '6px', color: '#555', lineHeight: 1.5 }}>
                      Piksel hasil: <strong>{pw} × {ph}</strong><br />
                      {wCm
                        ? <>Di Word: <strong>{wCm.toFixed(1)} × {(wCm * ph / pw).toFixed(1)} cm</strong></>
                        : <>Di Word: <strong>ukuran otomatis</strong> (ikut pengaturan layout)</>}
                    </div>
                  );
                })()}
              </div>

              <div>
                <div style={{ fontWeight: 'bold', color: '#0d47a1', marginBottom: '6px' }}>📏 Lebar di Dokumen Word</div>
                <select
                  value={[45, 70, 100, 130, 165].includes(widthMm) ? String(widthMm) : (widthMm ? 'custom' : 'auto')}
                  onChange={(e) => {
                    const v = e.target.value;
                    if (v === 'auto') setWidthMm(null);
                    else if (v === 'custom') setWidthMm(widthMm || 80);
                    else setWidthMm(Number(v));
                  }}
                  style={{ width: '100%', padding: '6px', fontSize: '12px', border: '1px solid #ccc', borderRadius: '4px' }}
                >
                  <option value="auto">Otomatis (ikut layout)</option>
                  <option value="45">Kecil — 4,5 cm</option>
                  <option value="70">Sedang — 7 cm</option>
                  <option value="100">Besar — 10 cm</option>
                  <option value="130">Sangat besar — 13 cm</option>
                  <option value="165">Lebar penuh — 16,5 cm</option>
                  <option value="custom">Atur sendiri…</option>
                </select>
                {widthMm && ![45, 70, 100, 130, 165].includes(widthMm) && (
                  <div style={{ marginTop: '6px', display: 'flex', alignItems: 'center', gap: '6px' }}>
                    <input
                      type="number" min="2" max="17" step="0.5"
                      value={(widthMm / 10).toString()}
                      onChange={(e) => {
                        const cm = parseFloat(e.target.value);
                        if (!isNaN(cm)) setWidthMm(Math.min(170, Math.max(20, Math.round(cm * 10))));
                      }}
                      style={{ width: '80px', padding: '5px', fontSize: '12px', border: '1px solid #ccc', borderRadius: '4px' }}
                    />
                    <span>cm (2 – 17)</span>
                  </div>
                )}
                <div style={{ marginTop: '4px', color: '#888', fontSize: '11px' }}>
                  Berlaku untuk semua halaman dari berkas ini.
                </div>
              </div>

              <div>
                <div style={{ fontWeight: 'bold', color: '#0d47a1', marginBottom: '6px' }}>🔒 Rasio Kotak Crop</div>
                <select
                  value={ratio}
                  onChange={(e) => applyRatio(e.target.value)}
                  style={{ width: '100%', padding: '6px', fontSize: '12px', border: '1px solid #ccc', borderRadius: '4px' }}
                >
                  <option value="free">Bebas</option>
                  <option value="1:1">1 : 1 (persegi)</option>
                  <option value="4:3">4 : 3 (landscape)</option>
                  <option value="3:2">3 : 2 (landscape)</option>
                  <option value="16:9">16 : 9 (lebar)</option>
                  <option value="3:4">3 : 4 (potret)</option>
                  <option value="2:3">2 : 3 (potret)</option>
                  <option value="9:16">9 : 16 (tinggi)</option>
                </select>
                <div style={{ marginTop: '4px', color: '#888', fontSize: '11px' }}>
                  Rasio terkunci saat menarik sudut kotak.
                </div>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

// ==========================================
// KOMPONEN HELPER: PRATINJAU DOKUMEN KECIL DENGAN INFO TARGET & TOMBOL CROP PDF
// ==========================================
function ImagePreview({ file, targetWidth, uniform, customBlobs, cropRects, onOpenCrop }) {
  const [url, setUrl] = useState('');

  useEffect(() => {
    const target = (customBlobs && customBlobs[0]) || file;
    if (!target || !target.type.startsWith('image/')) {
      setUrl('');
      return;
    }
    const objectUrl = URL.createObjectURL(target);
    setUrl(objectUrl);
    return () => URL.revokeObjectURL(objectUrl);
  }, [file, customBlobs]);

  if (!file) return null;

  const customWidthMm = cropRects && cropRects[0] && cropRects[0].widthMm ? cropRects[0].widthMm : null;
  const effectiveWidth = customWidthMm ? `${(customWidthMm / 10).toFixed(1).replace('.0', '')} cm` : targetWidth;

  // Jika file adalah gambar (PNG/JPG)
  if (file.type.startsWith('image/')) {
    const hasCustomImg = Array.isArray(customBlobs) && customBlobs.length > 0;
    return (
      <div style={{ marginTop: '10px' }}>
        <div style={{
          display: 'flex',
          justifyContent: 'center',
          alignItems: 'center',
          padding: '8px',
          backgroundColor: '#f8f9fa',
          border: '1px dashed #ccc',
          borderRadius: '6px',
          width: 'fit-content'
        }}>
          <img
            src={url}
            alt="Preview Dokumen"
            style={{
              maxWidth: '120px',
              maxHeight: '120px',
              objectFit: 'contain',
              display: 'block',
              borderRadius: '4px',
              boxShadow: '0 2px 4px rgba(0,0,0,0.1)'
            }}
          />
        </div>
        <span style={{ fontSize: '11px', color: uniform ? '#2e7d32' : '#1565c0', display: 'block', marginTop: '5px', fontWeight: 'bold' }}>
          {hasCustomImg ? `✂️ Sudah di-crop — lebar di Word: ${effectiveWidth}` : (uniform ? `📐 Proporsional otomatis (tanpa kotak persegi paksa) — lebar: ${effectiveWidth}` : `↔️ Output Word dikunci: ${effectiveWidth}`)}
        </span>
        {onOpenCrop && (
          <button
            type="button"
            onClick={onOpenCrop}
            style={{
              marginTop: '6px', padding: '6px 10px', fontSize: '11px', fontWeight: 'bold',
              backgroundColor: hasCustomImg ? '#2e7d32' : '#1976d2', color: '#fff',
              border: 'none', borderRadius: '4px', cursor: 'pointer', whiteSpace: 'nowrap'
            }}
          >
            {hasCustomImg ? '✏️ Ubah Crop & Ukuran' : '✂️ Pratinjau, Crop & Ukuran'}
          </button>
        )}
      </div>
    );
  }

  // Jika file adalah PDF
  if (file.type === 'application/pdf') {
    const hasCustom = Array.isArray(customBlobs) && customBlobs.length > 0;
    return (
      <div style={{
        maxWidth: '340px',
        padding: '10px',
        backgroundColor: hasCustom ? '#e8f5e9' : '#e3f2fd',
        border: `1px solid ${hasCustom ? '#81c784' : '#90caf9'}`,
        borderRadius: '6px',
        marginTop: '8px',
        fontSize: '12px',
        color: hasCustom ? '#1b5e20' : '#0d47a1',
        display: 'flex',
        flexDirection: 'column',
        gap: '6px'
      }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px' }}>
          <div style={{ overflow: 'hidden' }}>
            <div style={{ fontWeight: 'bold' }}>{hasCustom ? `✂️ PDF Terpotong (${customBlobs.length} hal)` : '📄 PDF Terdeteksi (Auto-Trim):'}</div>
            <div style={{ textOverflow: 'ellipsis', overflow: 'hidden', whiteSpace: 'nowrap', fontSize: '11px' }}>{file.name}</div>
          </div>
          {onOpenCrop && (
            <button
              type="button"
              onClick={onOpenCrop}
              style={{
                padding: '6px 10px', fontSize: '11px', fontWeight: 'bold',
                backgroundColor: hasCustom ? '#2e7d32' : '#1976d2', color: '#fff',
                border: 'none', borderRadius: '4px', cursor: 'pointer', whiteSpace: 'nowrap'
              }}
            >
              {hasCustom ? '✏️ Ubah Potongan' : '✂️ Pratinjau & Crop'}
            </button>
          )}
        </div>
        {hasCustom && url && (
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', backgroundColor: '#fff', padding: '5px', borderRadius: '4px', border: '1px solid #c8e6c9' }}>
            <img src={url} alt="Hasil Crop" style={{ maxHeight: '64px', maxWidth: '90px', objectFit: 'contain', border: '1px solid #eee' }} />
            <span style={{ fontSize: '11px', color: '#2e7d32' }}>Pratinjau halaman 1 hasil crop • Target Word: <strong>{effectiveWidth}</strong></span>
          </div>
        )}
      </div>
    );
  }

  return null;
}

// Daftar tetap "Kelompok Barang" (sesuai referensi resmi) -- dropdown,
// supaya tidak ada risiko salah ketik.
const KELOMPOK_BARANG_OPTIONS = [
  'Bahan Penunjang Pertanian',
  'Mesin dan Peralatan Pertanian',
  'Mesin dan Peralatan Pertambangan',
  'Mesin dan Peralatan Migas',
  'Alat Berat, Konstruksi dan Material Handling',
  'Mesin dan Peralatan Pabrik',
  'Bahan Bangunan/Konstruksi',
  'Logam dan Barang Logam',
  'Bahan Kimia dan Barang Kimia',
  'Peralatan Elektronika',
  'Peralatan Kelistrikan',
  'Peralatan Telekomunikasi',
  'Alat Transport',
  'Bahan dan Peralatan Kesehatan',
  'Komputer dan Peralatan Kantor',
  'Pakaian dan Perlengkapan Kerja',
  'Peralatan Olahraga dan Pendidikan',
  'Sarana Pertahanan',
  'Barang Lainnya',
];

// ==========================================
// KONVERSI ANGKA -> TERBILANG (Bahasa Indonesia)
// ==========================================
function angkaKeTeks(n) {
  n = Math.floor(Math.abs(n));
  const satuan = ['', 'satu', 'dua', 'tiga', 'empat', 'lima', 'enam', 'tujuh', 'delapan', 'sembilan', 'sepuluh', 'sebelas'];
  if (n < 12) return satuan[n];
  if (n < 20) return angkaKeTeks(n - 10) + ' belas';
  if (n < 100) return (angkaKeTeks(Math.floor(n / 10)) + ' puluh' + (n % 10 !== 0 ? ' ' + angkaKeTeks(n % 10) : '')).trim();
  if (n < 200) return ('seratus' + (n % 100 !== 0 ? ' ' + angkaKeTeks(n % 100) : '')).trim();
  if (n < 1000) return (angkaKeTeks(Math.floor(n / 100)) + ' ratus' + (n % 100 !== 0 ? ' ' + angkaKeTeks(n % 100) : '')).trim();
  if (n < 2000) return ('seribu' + (n % 1000 !== 0 ? ' ' + angkaKeTeks(n % 1000) : '')).trim();
  if (n < 1000000) return (angkaKeTeks(Math.floor(n / 1000)) + ' ribu' + (n % 1000 !== 0 ? ' ' + angkaKeTeks(n % 1000) : '')).trim();
  if (n < 1000000000) return (angkaKeTeks(Math.floor(n / 1000000)) + ' juta' + (n % 1000000 !== 0 ? ' ' + angkaKeTeks(n % 1000000) : '')).trim();
  return String(n);
}

const DIGIT_KATA = ['nol', 'satu', 'dua', 'tiga', 'empat', 'lima', 'enam', 'tujuh', 'delapan', 'sembilan'];

function nilaiKeTerbilangPersen(nilaiInput) {
  if (nilaiInput === null || nilaiInput === undefined) return '';
  const cleaned = String(nilaiInput).trim().replace('%', '').replace(',', '.');
  if (cleaned === '') return '';
  const num = parseFloat(cleaned);
  if (isNaN(num)) return '';

  const parts = cleaned.split('.');
  const intPart = parseInt(parts[0], 10) || 0;
  let hasil = intPart === 0 ? 'nol' : angkaKeTeks(intPart);

  if (parts.length > 1 && parts[1] !== '' && parseInt(parts[1], 10) !== 0) {
    const decWords = parts[1].split('').map((d) => DIGIT_KATA[parseInt(d, 10)] || 'nol').join(' ');
    hasil += ' koma ' + decWords;
  }
  return hasil + ' persen';
}

function ReuseButton({ label, onClick }) {
  return (
    <button type="button" onClick={onClick} style={{
      display: 'block', margin: '-8px 0 15px 0', padding: '8px 12px',
      backgroundColor: '#e8f5e9', color: '#2e7d32', border: '1px dashed #66bb6a',
      borderRadius: '4px', cursor: 'pointer', width: '100%', fontSize: '12px', fontWeight: 'bold'
    }}>
      📋 {label}
    </button>
  );
}

function GDriveButton({ mimeTypes, onFile, compact }) {
  const [busy, setBusy] = useState(false);
  const handleClick = async () => {
    setBusy(true);
    try {
      const file = await GDrivePicker.pickFileFromDrive(mimeTypes);
      if (file) onFile(file);
    } catch (e) {
      alert(e.message);
    } finally {
      setBusy(false);
    }
  };
  return (
    <button type="button" onClick={handleClick} disabled={busy} title="Pilih file dari Google Drive" style={{
      padding: compact ? '6px 8px' : '8px 12px',
      fontSize: '12px', fontWeight: 'bold',
      backgroundColor: '#e8f0fe', color: '#1a73e8',
      border: '1px solid #aecbfa', borderRadius: '4px',
      cursor: busy ? 'default' : 'pointer', whiteSpace: 'nowrap',
      alignSelf: compact ? 'center' : undefined,
      marginTop: compact ? '6px' : 0,
    }}>
      {busy ? '⏳' : '📁 Drive'}
    </button>
  );
}

const MIME_GAMBAR = ['image/png', 'image/jpeg'];
const MIME_DOKUMEN = ['image/png', 'image/jpeg', 'application/pdf'];
const MIME_FORMULIR = ['image/png', 'image/jpeg', 'application/pdf', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'application/vnd.ms-excel'];

function App() {
  const [activeTab, setActiveTab] = useState(1);
  const [status, setStatus] = useState('');
  const [progressPercent, setProgressPercent] = useState(null);
  const [previewData, setPreviewData] = useState(null);
  const [liveOn, setLiveOn] = useState(false);
  const coverCacheRef = React.useRef({ key: '', blob: null });
  const [cropModal, setCropModal] = useState(null);
  const [customBlobsSingle, setCustomBlobsSingle] = useState({});

  // ==========================================
  // STATE MENU 1: DATA AWAL, COVER & LOGO
  // ==========================================
  const [jenisLhv, setJenisLhv] = useState('Produksi Sendiri');
  const [namaPerusahaan, setNamaPerusahaan] = useState('');
  const [tanggalLhv, setTanggalLhv] = useState('');
  const [fileCover, setFileCover] = useState(null);
  const [coverMode, setCoverMode] = useState('auto');
  const [coverColor, setCoverColor] = useState('#8e3d9c');
  const [templateVarian, setTemplateVarian] = useState('tkdn-1');

  useEffect(() => {
    const group = jenisLhv === 'BMP' ? 'bmp' : jenisLhv === 'Jasa' ? 'jasa' : 'tkdn';
    const validList = (typeof CoverGenerator !== 'undefined' && CoverGenerator.TEMPLATES[group]) || [];
    if (!validList.includes(templateVarian)) {
      setTemplateVarian(validList[0] || '');
    }
  }, [jenisLhv]);

  const [kbliDeskripsi, setKbliDeskripsi] = useState('');
  const [namaLembagaCover, setNamaLembagaCover] = useState('LVI BSKJI - Balai Besar Standardisasi dan Pelayanan Jasa Pencegahan Pencemaran Industri');
  const [fileFotoCover, setFileFotoCover] = useState(null);
  const [coverPreviewUrl, setCoverPreviewUrl] = useState('');
  const [coverPreviewLoading, setCoverPreviewLoading] = useState(false);
  const [fileLogo, setFileLogo] = useState(null);
  const [fileFotoBarang, setFileFotoBarang] = useState(null);
  const [fileFotoProdukUtama, setFileFotoProdukUtama] = useState(null);

  // ==========================================
  // STATE MENU 2: RINGKASAN EKSEKUTIF
  // ==========================================
  const [idBerkas, setIdBerkas] = useState('');
  const [permenperin, setPermenperin] = useState('Peraturan Menteri Perindustrian Nomor 35 Tahun 2025 tentang Ketentuan dan Tata Cara Sertifikasi Tingkat Komponen Dalam Negeri dan Bobot Manfaat Perusahaan');
  const [alamatKantor, setAlamatKantor] = useState('');
  const [alamatPabrik, setAlamatPabrik] = useState('');
  const [skalaPerusahaan, setSkalaPerusahaan] = useState('Menengah');
  const [noIzin, setNoIzin] = useState('');

  // -- STATE SKEMA KERJASAMA --
  const [namaPerusahaanIndustri, setNamaPerusahaanIndustri] = useState('');
  const [alamatPerusahaanIndustri, setAlamatPerusahaanIndustri] = useState('');
  const [skalaPerusahaanIndustri, setSkalaPerusahaanIndustri] = useState('Menengah');
  const [noIzinPerusahaanIndustri, setNoIzinPerusahaanIndustri] = useState('');

  // -- STATE SKEMA BMP --
  const [nilaiBmp, setNilaiBmp] = useState('');
  const [terbilangBmp, setTerbilangBmp] = useState('');
  const [aspekBmp, setAspekBmp] = useState([
    { id: 1, teks: 'Legalitas dan operasional perusahaan', checked: true },
    { id: 2, teks: 'Penyerapan dan penggunaan tenaga kerja dalam negeri', checked: false },
    { id: 3, teks: 'Penambahan investasi baru', checked: false },
    { id: 4, teks: 'Kontribusi terhadap rantai pasok industri dalam negeri', checked: false },
    { id: 5, teks: 'Industri pionir atau substitusi impor', checked: false },
    { id: 6, teks: 'Penggunaan mesin dan peralatan', checked: false },
    { id: 7, teks: 'Lokasi produksi', checked: false },
    { id: 8, teks: 'Penerapan industri 4.0', checked: false },
    { id: 9, teks: 'Pengembangan sumber daya manusia industri', checked: false },
    { id: 10, teks: 'Kepemilikan merek dalam negeri', checked: false },
    { id: 11, teks: 'Penerapan industri hijau', checked: false },
    { id: 12, teks: 'Nilai ekspor', checked: false },
    { id: 13, teks: 'Kepemilikan dokumen sertifikat/akreditasi', checked: false },
    { id: 14, teks: 'Penerapan Environmental, Social, and Governance (ESG)', checked: false },
    { id: 15, teks: 'Penghargaan', checked: false },
    { id: 16, teks: 'Kepatuhan pelaporan data industri di Sistem Industri Nasional (SIINas)', checked: false }
  ]);

  const [tglVerifikasiDok, setTglVerifikasiDok] = useState('');
  const [tglVerifikasiLapangan, setTglVerifikasiLapangan] = useState('');
  const [kbli, setKbli] = useState('');
  const [kapasitasProduksi, setKapasitasProduksi] = useState('');
  const [jenisBarang, setJenisBarang] = useState('');
  const [tipeBarang, setTipeBarang] = useState('');
  const [spesifikasiBarang, setSpesifikasiBarang] = useState('');
  const [kodeHs, setKodeHs] = useState('');
  const [merekBarang, setMerekBarang] = useState('');
  const [kelompokBarang, setKelompokBarang] = useState('');
  const [nilaiTkdn, setNilaiTkdn] = useState('');
  const [terbilangTkdn, setTerbilangTkdn] = useState('');
  const [nilaiBrainware, setNilaiBrainware] = useState('');
  const [terbilangBrainware, setTerbilangBrainware] = useState('');

  // --- PENGESAHAN LAPORAN ---
  const [namaVerifikator, setNamaVerifikator] = useState('');
  const [nipVerifikator, setNipVerifikator] = useState('');
  const [fileTtdVerifikator, setFileTtdVerifikator] = useState(null);
  const [pejabatMengetahui, setPejabatMengetahui] = useState('');
  const [namaPejabat, setNamaPejabat] = useState('');
  const [nipPejabat, setNipPejabat] = useState('');

  // --- ACUAN PERATURAN ---
  const [acuanPeraturan, setAcuanPeraturan] = useState([
    { id: 1, type: 'fixed', aturan: 'Peraturan Presiden Nomor 12 Tahun 2021 tentang Perubahan atas Peraturan Presiden Nomor 16 Tahun 2018 tentang Pengadaan Barang/Jasa Pemerintah' },
    { id: 2, type: 'dropdown', aturan: 'Peraturan Menteri Perindustrian Nomor 35 Tahun 2025 tentang Ketentuan dan Tata Cara Sertifikasi Tingkat Komponen Dalam Negeri dan Bobot Manfaat Perusahaan', options: [
      'Peraturan Menteri Perindustrian Nomor 35 Tahun 2025 tentang Ketentuan dan Tata Cara Sertifikasi Tingkat Komponen Dalam Negeri dan Bobot Manfaat Perusahaan',
      'Peraturan Menteri Perindustrian Nomor 31 Tahun 2022 tentang Ketentuan dan Tata Cara Penghitungan Nilai Tingkat Komponen Dalam Negeri Alat Kesehatan dan Alat Kesehatan Diagnostik In Vitro',
      'Peraturan Menteri Perindustrian Nomor 22 Tahun 2020 tentang Ketentuan dan Tata Cara Penghitungan Nilai Tingkat Komponen Dalam Negeri Produk Elektronika dan Telematika'
    ]},
    { id: 3, type: 'fixed', aturan: 'Keputusan Menteri Perindustrian Republik Indonesia Nomor 4058 Tahun 2023 tentang Penunjukan Lembaga Verifikasi Independen Pelaksana Penghitungan dan Verifikasi Besaran Nilai TKDN dan BMP' },
    { id: 4, type: 'fixed', aturan: 'Peraturan Sekretaris Jenderal Kementerian Perindustrian Nomor 5 Tahun 2025 tentang Petunjuk Teknis Penghitungan Nilai TKDN Barang dan Jasa Industri' },
    { id: 5, type: 'fixed', aturan: 'Keputusan Kepala Badan Standardisasi dan Kebijakan Jasa Industri Tahun 2026 tentang Pedoman Penyelenggaraan Layanan Penghitungan dan Verifikasi Nilai Tingkat Komponen Dalam Negeri dan Bobot Manfaat Perusahaan di Lingkungan Badan Standardisasi dan Kebijakan Jasa Industri' },
    { id: 6, type: 'dropdown', aturan: 'Peraturan Direktur Jenderal Industri Logam, Mesin, Alat Transportasi dan Elektronika Nomor 4 Tahun 2026 tentang Perubahan Kedua atas Peraturan Direktur Jenderal Industri Logam, Mesin, Alat Transportasi dan Elektronika Nomor 6 Tahun 2025 tentang Rincian Komponen Utama Barang Sektor Industri Logam, Mesin, Alat Transportasi dan Elektronika untuk Penghitungan Nilai Tingkat Komponen Dalam Negeri', options: [
      'Peraturan Direktur Jenderal Industri Kecil, Menengah, dan Aneka Nomor 186 Tahun 2026 tentang Perubahan Kedua atas Peraturan Direktur Jenderal Industri Kecil, Menengah, dan Aneka Nomor 263 Tahun 2025 tentang Rincian Komponen Utama Barang Sektor IKMA untuk Penghitungan TKDN',
      'Peraturan Direktur Jenderal Industri Kimia, Farmasi dan Tekstil Nomor 23 Tahun 2026 tentang Perubahan Ketiga atas Peraturan Direktur Jenderal Industri Kimia, Farmasi dan Tekstil Nomor 1 Tahun 2025 tentang Rincian Komponen Utama Barang Sektor IKFT untuk Penghitungan Nilai TKDN',
      'Peraturan Direktur Jenderal Industri Agro Nomor 4 Tahun 2026 tentang Perubahan Kedua atas Peraturan Direktur Jenderal Industri Agro Nomor 1 Tahun 2025 tentang Rincian Komponen Utama Barang Sektor Agro untuk Penghitungan Nilai TKDN'
    ]}
  ]);

  // ==========================================
  // STATE MENU 3: HASIL VERIFIKASI (DINAMIS)
  // ==========================================
  const [formulirVerifikasi, setFormulirVerifikasi] = useState([]);
  const [formulirTulisKet, setFormulirTulisKet] = useState(false);
  const [ketTidakAda, setKetTidakAda] = useState(true);
  const [modeFormulir, setModeFormulir] = useState('perItem');
  const [fileFormulirGabungan, setFileFormulirGabungan] = useState(null);

  // ==========================================
  // STATE MENU 4: DOKUMEN PENDUKUNG
  // ==========================================
  const [teleponKantor, setTeleponKantor] = useState(''); const [faxKantor, setFaxKantor] = useState(''); const [emailKantor, setEmailKantor] = useState(''); const [websiteKantor, setWebsiteKantor] = useState(''); const [statusKantor, setStatusKantor] = useState('PMDN'); const [picKantor, setPicKantor] = useState(''); const [aktaKantor, setAktaKantor] = useState(''); const [npwpKantor, setNpwpKantor] = useState('');
  const [teleponPabrik, setTeleponPabrik] = useState(''); const [faxPabrik, setFaxPabrik] = useState(''); const [emailPabrik, setEmailPabrik] = useState(''); const [websitePabrik, setWebsitePabrik] = useState(''); const [statusPabrik, setStatusPabrik] = useState('PMDN'); const [picPabrik, setPicPabrik] = useState(''); const [aktaPabrik, setAktaPabrik] = useState(''); const [npwpPabrik, setNpwpPabrik] = useState('');
  
  const [teleponKantorIndustri, setTeleponKantorIndustri] = useState(''); const [faxKantorIndustri, setFaxKantorIndustri] = useState(''); const [emailKantorIndustri, setEmailKantorIndustri] = useState(''); const [websiteKantorIndustri, setWebsiteKantorIndustri] = useState(''); const [statusKantorIndustri, setStatusKantorIndustri] = useState('PMDN'); const [picKantorIndustri, setPicKantorIndustri] = useState(''); const [aktaKantorIndustri, setAktaKantorIndustri] = useState(''); const [npwpKantorIndustri, setNpwpKantorIndustri] = useState('');

  const [samaDenganKantor, setSamaDenganKantor] = useState(false);

  useEffect(() => {
    if (samaDenganKantor) {
      setStatusPabrik(statusKantor);
      setAlamatPabrik(alamatKantor);
      setTeleponPabrik(teleponKantor);
      setFaxPabrik(faxKantor);
      setEmailPabrik(emailKantor);
      setWebsitePabrik(websiteKantor);
      setPicPabrik(picKantor);
      setAktaPabrik(aktaKantor);
      setNpwpPabrik(npwpKantor);
    }
  }, [samaDenganKantor, statusKantor, alamatKantor, teleponKantor, faxKantor, emailKantor, websiteKantor, picKantor, aktaKantor, npwpKantor]);

  const [fileStruktur, setFileStruktur] = useState(null);
  const [fileAlurProduksi, setFileAlurProduksi] = useState(null);
  const [fileStrukturIndustri, setFileStrukturIndustri] = useState(null);

  const [fileBuktiPabrik, setFileBuktiPabrik] = useState([{ id: 1, file: null, keterangan: '' }]);
  const [fileFotoLingkungan, setFileFotoLingkungan] = useState([{ id: 121, file: null, keterangan: 'Foto Lingkungan Pabrik' }]);
  const [fileBom, setFileBom] = useState([{ id: 2, file: null, keterangan: '' }]);
  const [fileSertifikatTkdn, setFileSertifikatTkdn] = useState([{ id: 3, file: null, keterangan: '' }]);
  const [fileBuktiBeli, setFileBuktiBeli] = useState([{ id: 4, file: null, keterangan: '' }]);
  const [fileKtp, setFileKtp] = useState([{ id: 5, file: null, keterangan: '' }]);
  const [fileBuktiKerjasama, setFileBuktiKerjasama] = useState([{ id: 6, file: null, keterangan: 'Bukti Kerjasama' }]);

  const [fileTenagaKerjaBmp, setFileTenagaKerjaBmp] = useState([{ id: 401, file: null, keterangan: 'Bukti Penyerapan Tenaga Kerja' }]);
  const [fileInvestasiBmp, setFileInvestasiBmp] = useState([{ id: 402, file: null, keterangan: 'Bukti Penambahan Investasi Baru' }]);
  const [fileKemitraanBmp, setFileKemitraanBmp] = useState([{ id: 403, file: null, keterangan: 'Bukti Kemitraan Rantai Pasok' }]);
  const [fileSubstitusiBmp, setFileSubstitusiBmp] = useState([{ id: 404, file: null, keterangan: 'Bukti Industri Pionir / Substitusi Impor' }]);
  const [fileMesinDnBmp, setFileMesinDnBmp] = useState([{ id: 405, file: null, keterangan: 'Bukti Mesin Peralatan DN' }]);
  const [fileLokasiBmp, setFileLokasiBmp] = useState([{ id: 406, file: null, keterangan: 'Bukti Lokasi Produksi' }]);
  const [fileI40Bmp, setFileI40Bmp] = useState([{ id: 407, file: null, keterangan: 'Bukti Penerapan Industri 4.0' }]);
  const [fileSdmBmp, setFileSdmBmp] = useState([{ id: 408, file: null, keterangan: 'Bukti Pengembangan SDM Industri' }]);
  const [fileSertifikatBmp, setFileSertifikatBmp] = useState([{ id: 409, file: null, keterangan: 'Bukti Kepemilikan Sertifikat/Akreditasi' }]);
  const [fileHijauBmp, setFileHijauBmp] = useState([{ id: 410, file: null, keterangan: 'Bukti Penerapan Industri Hijau' }]);
  const [fileEksporBmp, setFileEksporBmp] = useState([{ id: 411, file: null, keterangan: 'Bukti Nilai Ekspor' }]);
  const [fileMerekDnBmp, setFileMerekDnBmp] = useState([{ id: 412, file: null, keterangan: 'Bukti Kepemilikan Merek DN' }]);
  const [fileEsgBmp, setFileEsgBmp] = useState([{ id: 413, file: null, keterangan: 'Bukti Penerapan ESG' }]);
  const [fileAwardsBmp, setFileAwardsBmp] = useState([{ id: 414, file: null, keterangan: 'Bukti Penghargaan / Awards' }]);
  const [fileSiinasBmp, setFileSiinasBmp] = useState([{ id: 415, file: null, keterangan: 'Bukti Kepatuhan SIINas' }]);

  // ==========================================
  // STATE MENU 5: LAMPIRAN
  // ==========================================
  const [fileDokumenPengembangan, setFileDokumenPengembangan] = useState([{ id: 100, file: null, keterangan: 'Dokumen Pengembangan' }]);
  const [fileAktaPendirian, setFileAktaPendirian] = useState([{ id: 121, file: null, keterangan: 'Akta Pendirian/Perubahan Terakhir' }]);
  const [fileNibRba, setFileNibRba] = useState([{ id: 101, file: null, keterangan: 'NIB RBA' }]);
  const [fileNibRbaIndustri, setFileNibRbaIndustri] = useState([{ id: 131, file: null, keterangan: 'NIB RBA Perusahaan Industri' }]);
  const [fileSertifikatStandar, setFileSertifikatStandar] = useState([{ id: 102, file: null, keterangan: 'Sertifikat Standar' }]);
  const [fileIzinUsaha, setFileIzinUsaha] = useState([{ id: 103, file: null, keterangan: 'Izin Usaha' }]);
  const [fileNpwpLampiran, setFileNpwpLampiran] = useState([{ id: 104, file: null, keterangan: 'NPWP' }]);
  const [fileSertifikatMerek, setFileSertifikatMerek] = useState([{ id: 105, file: null, keterangan: 'Sertifikat Merek' }]);
  const [fileSertifikatProduk, setFileSertifikatProduk] = useState([{ id: 106, file: null, keterangan: 'Sertifikat Produk' }]);
  const [fileNie, setFileNie] = useState([{ id: 107, file: null, keterangan: 'NIE' }]);
  const [fileBpom, setFileBpom] = useState([{ id: 108, file: null, keterangan: 'BPOM' }]);

  const [fileFotoProduk, setFileFotoProduk] = useState([{ id: 109, file: null, keterangan: 'Foto Produk' }]);
  const [fileFotoBahanBaku, setFileFotoBahanBaku] = useState([{ id: 110, file: null, keterangan: 'Foto Bahan Baku' }]);
  const [fileInvoiceBahanBaku, setFileInvoiceBahanBaku] = useState([{ id: 111, file: null, keterangan: 'Invoice Bahan Baku' }]);
  const [fileAlurProsesLampiran, setFileAlurProsesLampiran] = useState([{ id: 112, file: null, keterangan: 'Alur Proses Produksi' }]);

  const [fileDaftarGaji, setFileDaftarGaji] = useState([{ id: 113, file: null, keterangan: 'Daftar Gaji' }]);
  const [fileSampelKtp, setFileSampelKtp] = useState([{ id: 114, file: null, keterangan: 'KTP Karyawan' }]);
  const [fileStrukturPabrik, setFileStrukturPabrik] = useState([{ id: 115, file: null, keterangan: 'Struktur Pabrik' }]);
  const [fileFotoMesin, setFileFotoMesin] = useState([{ id: 116, file: null, keterangan: 'Foto Mesin' }]);
  const [fileDaftarPenyusutan, setFileDaftarPenyusutan] = useState([{ id: 117, file: null, keterangan: 'Daftar Penyusutan' }]);
  const [fileBuktiListrik, setFileBuktiListrik] = useState([{ id: 118, file: null, keterangan: 'Bukti Pembayaran Listrik' }]);
  const [fileAktaSewa, setFileAktaSewa] = useState([{ id: 119, file: null, keterangan: 'Akta Sewa Tempat' }]);

  const [fileGeotagging, setFileGeotagging] = useState([{ id: 120, file: null, keterangan: 'Dokumen Kunjungan (Geotagging)' }]);
  const [rekapBahanBaku, setRekapBahanBaku] = useState([{ id: 1, nama_bahan: '', produsen: '', asal: 'DN' }]);
  const [modeRekapBahanBaku, setModeRekapBahanBaku] = useState('tabel');
  const [layoutGambar, setLayoutGambar] = useState('2');
  const [layoutBlok, setLayoutBlok] = useState({ bom: '', alur: '1' });
  const [fileRekapBahanBaku, setFileRekapBahanBaku] = useState(null);

  // ==========================================
  // FITUR SIMPAN OTOMATIS (AUTO-SAVE) KE INDEXEDDB
  // ==========================================
  const allSetters = {
    customBlobsSingle: setCustomBlobsSingle,
    jenisLhv: setJenisLhv,
    coverMode: setCoverMode,
    coverColor: setCoverColor,
    kbliDeskripsi: setKbliDeskripsi,
    namaLembagaCover: setNamaLembagaCover,
    fileFotoCover: setFileFotoCover,
    namaPerusahaan: setNamaPerusahaan,
    tanggalLhv: setTanggalLhv,
    fileCover: setFileCover,
    fileLogo: setFileLogo,
    fileFotoBarang: setFileFotoBarang,
    fileFotoProdukUtama: setFileFotoProdukUtama,
    idBerkas: setIdBerkas,
    permenperin: setPermenperin,
    alamatKantor: setAlamatKantor,
    alamatPabrik: setAlamatPabrik,
    skalaPerusahaan: setSkalaPerusahaan,
    noIzin: setNoIzin,
    namaPerusahaanIndustri: setNamaPerusahaanIndustri,
    alamatPerusahaanIndustri: setAlamatPerusahaanIndustri,
    skalaPerusahaanIndustri: setSkalaPerusahaanIndustri,
    noIzinPerusahaanIndustri: setNoIzinPerusahaanIndustri,
    nilaiBmp: setNilaiBmp,
    terbilangBmp: setTerbilangBmp,
    aspekBmp: setAspekBmp,
    tglVerifikasiDok: setTglVerifikasiDok,
    tglVerifikasiLapangan: setTglVerifikasiLapangan,
    kbli: setKbli,
    kapasitasProduksi: setKapasitasProduksi,
    jenisBarang: setJenisBarang,
    tipeBarang: setTipeBarang,
    spesifikasiBarang: setSpesifikasiBarang,
    kodeHs: setKodeHs,
    merekBarang: setMerekBarang,
    kelompokBarang: setKelompokBarang,
    nilaiTkdn: setNilaiTkdn,
    terbilangTkdn: setTerbilangTkdn,
    nilaiBrainware: setNilaiBrainware,
    terbilangBrainware: setTerbilangBrainware,
    namaVerifikator: setNamaVerifikator,
    nipVerifikator: setNipVerifikator,
    fileTtdVerifikator: setFileTtdVerifikator,
    pejabatMengetahui: setPejabatMengetahui,
    namaPejabat: setNamaPejabat,
    nipPejabat: setNipPejabat,
    acuanPeraturan: setAcuanPeraturan,
    formulirVerifikasiList: setFormulirVerifikasi,
    formulirTulisKet: setFormulirTulisKet,
    ketTidakAda: setKetTidakAda,
    templateVarian: setTemplateVarian,
    modeFormulir: setModeFormulir,
    fileFormulirGabungan: setFileFormulirGabungan,
    teleponKantor: setTeleponKantor,
    faxKantor: setFaxKantor,
    emailKantor: setEmailKantor,
    websiteKantor: setWebsiteKantor,
    statusKantor: setStatusKantor,
    picKantor: setPicKantor,
    aktaKantor: setAktaKantor,
    npwpKantor: setNpwpKantor,
    teleponPabrik: setTeleponPabrik,
    faxPabrik: setFaxPabrik,
    emailPabrik: setEmailPabrik,
    websitePabrik: setWebsitePabrik,
    statusPabrik: setStatusPabrik,
    picPabrik: setPicPabrik,
    aktaPabrik: setAktaPabrik,
    npwpPabrik: setNpwpPabrik,
    teleponKantorIndustri: setTeleponKantorIndustri,
    faxKantorIndustri: setFaxKantorIndustri,
    emailKantorIndustri: setEmailKantorIndustri,
    websiteKantorIndustri: setWebsiteKantorIndustri,
    statusKantorIndustri: setStatusKantorIndustri,
    picKantorIndustri: setPicKantorIndustri,
    aktaKantorIndustri: setAktaKantorIndustri,
    npwpKantorIndustri: setNpwpKantorIndustri,
    samaDenganKantor: setSamaDenganKantor,
    fileStruktur: setFileStruktur,
    fileAlurProduksi: setFileAlurProduksi,
    fileStrukturIndustri: setFileStrukturIndustri,
    fileBuktiPabrik: setFileBuktiPabrik,
    fileFotoLingkungan: setFileFotoLingkungan,
    fileBom: setFileBom,
    fileSertifikatTkdn: setFileSertifikatTkdn,
    fileBuktiBeli: setFileBuktiBeli,
    fileKtp: setFileKtp,
    fileBuktiKerjasama: setFileBuktiKerjasama,
    fileTenagaKerjaBmp: setFileTenagaKerjaBmp,
    fileInvestasiBmp: setFileInvestasiBmp,
    fileKemitraanBmp: setFileKemitraanBmp,
    fileSubstitusiBmp: setFileSubstitusiBmp,
    fileMesinDnBmp: setFileMesinDnBmp,
    fileLokasiBmp: setFileLokasiBmp,
    fileI40Bmp: setFileI40Bmp,
    fileSdmBmp: setFileSdmBmp,
    fileSertifikatBmp: setFileSertifikatBmp,
    fileHijauBmp: setFileHijauBmp,
    fileEksporBmp: setFileEksporBmp,
    fileMerekDnBmp: setFileMerekDnBmp,
    fileEsgBmp: setFileEsgBmp,
    fileAwardsBmp: setFileAwardsBmp,
    fileSiinasBmp: setFileSiinasBmp,
    fileDokumenPengembangan: setFileDokumenPengembangan,
    fileAktaPendirian: setFileAktaPendirian,
    fileNibRba: setFileNibRba,
    fileNibRbaIndustri: setFileNibRbaIndustri,
    fileSertifikatStandar: setFileSertifikatStandar,
    fileIzinUsaha: setFileIzinUsaha,
    fileNpwpLampiran: setFileNpwpLampiran,
    fileSertifikatMerek: setFileSertifikatMerek,
    fileSertifikatProduk: setFileSertifikatProduk,
    fileNie: setFileNie,
    fileBpom: setFileBpom,
    fileFotoProduk: setFileFotoProduk,
    fileFotoBahanBaku: setFileFotoBahanBaku,
    fileInvoiceBahanBaku: setFileInvoiceBahanBaku,
    fileAlurProsesLampiran: setFileAlurProsesLampiran,
    fileDaftarGaji: setFileDaftarGaji,
    fileSampelKtp: setFileSampelKtp,
    fileStrukturPabrik: setFileStrukturPabrik,
    fileFotoMesin: setFileFotoMesin,
    fileDaftarPenyusutan: setFileDaftarPenyusutan,
    fileBuktiListrik: setFileBuktiListrik,
    fileAktaSewa: setFileAktaSewa,
    fileGeotagging: setFileGeotagging,
    rekapBahanBaku: setRekapBahanBaku,
    modeRekapBahanBaku: setModeRekapBahanBaku,
    layoutGambar: setLayoutGambar,
    layoutBlok: setLayoutBlok,
    fileRekapBahanBaku: setFileRekapBahanBaku,
  };

  const buildFullState = () => ({
    customBlobsSingle,
    modeFormulir, fileFormulirGabungan, templateVarian,
    formulirVerifikasiList: formulirVerifikasi,
    formulirTulisKet, ketTidakAda,
    jenisLhv, namaPerusahaan, tanggalLhv, idBerkas, permenperin,
    coverMode, coverColor, kbliDeskripsi, namaLembagaCover, fileFotoCover,
    skalaPerusahaan, noIzin,
    namaPerusahaanIndustri, alamatPerusahaanIndustri, skalaPerusahaanIndustri,
    noIzinPerusahaanIndustri, teleponKantorIndustri, faxKantorIndustri,
    emailKantorIndustri, websiteKantorIndustri, statusKantorIndustri,
    picKantorIndustri, aktaKantorIndustri, npwpKantorIndustri,
    nilaiBmp, terbilangBmp, aspekBmp,
    tglVerifikasiDok, tglVerifikasiLapangan, kbli, kapasitasProduksi,
    jenisBarang, tipeBarang, spesifikasiBarang, kodeHs, merekBarang,
    kelompokBarang, nilaiTkdn, terbilangTkdn, nilaiBrainware, terbilangBrainware,
    namaVerifikator, nipVerifikator, pejabatMengetahui, namaPejabat, nipPejabat,
    alamatKantor, teleponKantor, faxKantor, emailKantor, websiteKantor,
    statusKantor, picKantor, aktaKantor, npwpKantor,
    alamatPabrik, teleponPabrik, faxPabrik, emailPabrik, websitePabrik,
    statusPabrik, picPabrik, aktaPabrik, npwpPabrik,
    rekapBahanBaku, modeRekapBahanBaku,
    fileRekapBahanBaku,
    customBlobsRekap: customBlobsSingle.rekapBahanBaku?.blobs || null,
    widthOverrides: Object.fromEntries(Object.entries(customBlobsSingle || {}).map(([k, v]) => [k, v && v.rectMeta && v.rectMeta[0] ? v.rectMeta[0].widthMm || null : null])),
    layoutGambar, layoutBlok, acuanPeraturan, samaDenganKantor,
    fileCover, fileLogo, fileTtdVerifikator,
    customBlobsTtd: customBlobsSingle.ttd?.blobs || null,
    fileStruktur, customBlobsStruktur: customBlobsSingle.struktur?.blobs || null,
    fileAlurProduksi, customBlobsAlurProduksi: customBlobsSingle.alurProduksi?.blobs || null,
    fileFotoBarang, fileFotoProdukUtama,
    fileStrukturIndustri, customBlobsStrukturIndustri: customBlobsSingle.strukturIndustri?.blobs || null,
    formulirVerifikasi: modeFormulir === 'gabungan'
      ? [{
          id: 1,
          judul: 'Formulir Verifikasi (Dokumen Gabungan)',
          file: fileFormulirGabungan,
          customBlobs: customBlobsSingle.formulirGabungan?.blobs || null,
          cropRects: customBlobsSingle.formulirGabungan?.rectMeta || null,
          tanpaKeterangan: !formulirTulisKet
        }]
      : formulirVerifikasi.map((f) => ({ ...f, tanpaKeterangan: !formulirTulisKet })),
    fileBuktiPabrik, fileFotoLingkungan, fileBom, fileSertifikatTkdn, fileBuktiBeli, fileKtp,
    fileBuktiKerjasama,
    fileTenagaKerjaBmp, fileInvestasiBmp, fileKemitraanBmp, fileSubstitusiBmp,
    fileMesinDnBmp, fileLokasiBmp, fileI40Bmp, fileSdmBmp, fileSertifikatBmp,
    fileHijauBmp, fileEksporBmp, fileMerekDnBmp, fileEsgBmp, fileAwardsBmp,
    fileSiinasBmp,
    fileDokumenPengembangan, fileAktaPendirian, fileNibRba, fileNibRbaIndustri, fileSertifikatStandar, fileIzinUsaha, fileNpwpLampiran,
    fileSertifikatMerek, fileSertifikatProduk, fileNie, fileBpom,
    fileFotoProduk, fileFotoBahanBaku, fileInvoiceBahanBaku,
    fileAlurProsesLampiran, fileDaftarGaji, fileSampelKtp, fileStrukturPabrik,
    fileFotoMesin, fileDaftarPenyusutan, fileBuktiListrik, fileAktaSewa,
    fileGeotagging
  });

  const latestStateRef = React.useRef(null);
  latestStateRef.current = buildFullState();

  const [draftInfo, setDraftInfo] = useState(null);
  const draftSavingRef = React.useRef(0);

  const saveDraft = async () => {
    if (window.isResetting) return;
    // Lewati jika masih ada penyimpanan yang berjalan (tetapi lepas otomatis setelah 30 dtk agar tidak macet selamanya)
    if (draftSavingRef.current && Date.now() - draftSavingRef.current < 30000) return;
    draftSavingRef.current = Date.now();
    try {
      const r = await LHVLogic.dbSaveDraft(latestStateRef.current);
      if (!r.skipped) {
        setDraftInfo({ savedAt: r.savedAt, textOk: r.textOk, filesOk: r.filesOk, error: r.error });
      }
    } catch (e) {
      console.warn('Gagal auto-save draft:', e);
      setDraftInfo({ savedAt: Date.now(), textOk: false, filesOk: false, error: (e && e.message) || String(e) });
    } finally {
      draftSavingRef.current = 0;
    }
  };

  // Simpan seluruh isian + berkas ke satu file (cadangan di luar browser)
  const simpanKeFile = async () => {
    try {
      const blob = await LHVLogic.exportProjectZip(latestStateRef.current);
      const nama = (namaPerusahaan || 'LHV').replace(/[\\/:*?"<>|]/g, '-').trim() || 'LHV';
      const tgl = new Date().toISOString().slice(0, 10);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `Draft LHV - ${nama} - ${tgl}.zip`;
      document.body.appendChild(a);
      a.click();
      setTimeout(() => { document.body.removeChild(a); URL.revokeObjectURL(url); }, 1500);
    } catch (e) {
      alert('Gagal menyimpan ke file: ' + (e && e.message ? e.message : e));
    }
  };

  const bukaDariFile = async (ev) => {
    const file = ev.target.files && ev.target.files[0];
    ev.target.value = '';
    if (!file) return;
    if (!window.confirm('Membuka file draft akan mengganti isian yang sedang tampil di layar. Lanjutkan?')) return;
    try {
      const rec = await LHVLogic.importProjectZip(file);
      const info = applyStateObject(rec.state);
      if (!info.hasSavedForms) generateDefaultForms(info.loadedPermenperin || permenperin);
      setDraftInfo({ savedAt: Date.now(), textOk: true, filesOk: true, error: null, fromFile: true });
      setTimeout(saveDraft, 500);
    } catch (e) {
      alert('Gagal membuka file draft: ' + (e && e.message ? e.message : e));
    }
  };

  const hapusDraft = () => {
    if (window.confirm("Yakin ingin mulai laporan baru? Semua isian & foto yang sudah diupload di sesi ini akan dihapus.")) {
      window.isResetting = true;
      LHVLogic.dbClearDraft().finally(() => {
        window.location.replace(window.location.pathname);
      });
    }
  };

  const generateDefaultForms = (aturan) => {
    let jumlah = aturan.includes('31 Tahun 2022') ? 15 : aturan.includes('22 Tahun 2020') ? 12 : 4;
    setFormulirVerifikasi((prev) => {
      const defaults = Array.from({ length: jumlah }, (_, i) => ({ id: Date.now() + i, judul: `Formulir 1.${i + 1}`, file: null }));
      const kept = (prev || []).map((f, i) => ({ f, i })).filter(({ f }) => f && f.file);
      const extras = [];
      kept.forEach(({ f, i }) => { if (i < jumlah) defaults[i] = f; else extras.push(f); });
      return [...defaults, ...extras];
    });
  };

  // Terapkan objek state (dari draft browser maupun dari file) ke seluruh isian formulir
  const applyStateObject = (d) => {
    let loadedPermenperin = null;
    let hasSavedForms = false;
    Object.keys(allSetters).forEach((key) => {
      if (d[key] === undefined || d[key] === null) return;
      try {
        if (key === 'acuanPeraturan' && Array.isArray(d[key])) {
          // Teks regulasi & daftar pilihan dropdown SELALU diambil dari kode terbaru (app.jsx),
          // bukan dari draft lama. Dari draft hanya dipulihkan: pilihan dropdown
          // (jika masih ada di daftar baru) dan butir acuan tambahan yang ditambah manual.
          const saved = d[key];
          setAcuanPeraturan((defaults) => {
            const merged = defaults.map((def) => {
              if (def.type !== 'dropdown') return def;
              const sv = saved.find((x) => x && x.id === def.id);
              const keep = sv && Array.isArray(def.options) && def.options.includes(sv.aturan);
              return keep ? { ...def, aturan: sv.aturan } : def;
            });
            const extras = saved.filter((x) => x && x.type === 'dynamic');
            return [...merged, ...extras];
          });
          return;
        }
        allSetters[key](d[key]);
      } catch (e) {
        // Satu isian bermasalah tidak boleh menggagalkan pemulihan isian lainnya
        console.warn('Gagal memulihkan isian "' + key + '":', e);
      }
    });
    if (d.permenperin) loadedPermenperin = d.permenperin;
    if (Array.isArray(d.formulirVerifikasiList) && d.formulirVerifikasiList.length > 0) hasSavedForms = true;
    return { loadedPermenperin, hasSavedForms };
  };

  useEffect(() => {
    let loadedPermenperin = permenperin;
    let hasSavedForms = false;
    (async () => {
      try { LHVLogic.requestPersistentStorage(); } catch (e) { /* abaikan */ }
      try {
        const rec = await LHVLogic.dbLoadDraft();
        if (rec && rec.state) {
          const info = applyStateObject(rec.state);
          if (info.loadedPermenperin) loadedPermenperin = info.loadedPermenperin;
          hasSavedForms = info.hasSavedForms;
          if (rec.filesRestored) {
            setDraftInfo({ savedAt: rec.savedAt, textOk: true, filesOk: true, error: null });
          } else {
            setDraftInfo({
              savedAt: rec.savedAt, textOk: true, filesOk: false, restoredTextOnly: true,
              error: 'foto/berkas dari sesi sebelumnya tidak sempat tersimpan'
            });
          }
        }
      } catch (e) {
        console.warn('Gagal memuat draft tersimpan:', e);
      }
      if (!hasSavedForms) generateDefaultForms(loadedPermenperin);
    })();

    const intervalId = setInterval(saveDraft, 15000);
    const flush = () => { saveDraft(); };
    const onVisibility = () => { if (document.visibilityState === 'hidden') saveDraft(); };
    window.addEventListener('beforeunload', flush);
    window.addEventListener('pagehide', flush);
    document.addEventListener('visibilitychange', onVisibility);
    return () => {
      clearInterval(intervalId);
      window.removeEventListener('beforeunload', flush);
      window.removeEventListener('pagehide', flush);
      document.removeEventListener('visibilitychange', onVisibility);
    };
  }, []);

  const handlePermenperinChange = (e) => {
    const val = e.target.value;
    setPermenperin(val);
    generateDefaultForms(val);
    setAcuanPeraturan(prev => prev.map(item => item.id === 2 ? { ...item, aturan: val } : item));
  };

  const handlePejabatChange = (e) => {
    const jabatan = e.target.value;
    setPejabatMengetahui(jabatan);
    if (jabatan === 'Kepala BBSPJPPI') {
      setNamaPejabat('Sofyari Rahman'); setNipPejabat('198403252009111001');
    } else if (jabatan === 'Plh. Kepala BBSPJPPI') {
      setNamaPejabat('Tri Ligayanti'); setNipPejabat('197908052003122002');
    } else {
      setNamaPejabat(''); setNipPejabat('');
    }
  };

  const addDynamic = (state, setState) => setState([...state, { id: Date.now(), file: null, keterangan: '', tanpaKeterangan: !!(state[0] && state[0].tanpaKeterangan) }]);
  // Pilihan "tulis keterangan?" berlaku untuk seluruh dokumen dalam satu blok
  const setTanpaKeterangan = (setState, off) => setState((prev) => prev.map((it) => ({ ...it, tanpaKeterangan: off })));
  const removeDynamic = (state, setState, id) => setState(state.filter(item => item.id !== id));
  const updateDynamic = (state, setState, id, field, value) =>
    setState(state.map(item =>
      item.id === id
        ? (field === 'file' ? { ...item, file: value, customBlobs: null, cropRects: null } : { ...item, [field]: value })
        : item
    ));

  const updateSingleFile = (key, setter, file) => {
    setter(file);
    setCustomBlobsSingle((prev) => {
      const next = { ...prev };
      delete next[key];
      return next;
    });
  };

  const addRekap = () => setRekapBahanBaku([...rekapBahanBaku, { id: Date.now(), nama_bahan: '', produsen: '', asal: 'DN' }]);
  const removeRekap = (id) => setRekapBahanBaku(rekapBahanBaku.filter(item => item.id !== id));
  const updateRekap = (id, field, val) => setRekapBahanBaku(rekapBahanBaku.map(item => item.id === id ? { ...item, [field]: val } : item));

  // ==========================================
  // SALIN FILE DARI FIELD LAIN
  // ==========================================
  const salinFileTunggal = (sourceFile, singleKey, setTargetList, sourceLabel) => {
    if (!sourceFile) { alert(`Belum ada file "${sourceLabel}" yang diupload sebelumnya untuk disalin.`); return; }
    const savedSingle = customBlobsSingle[singleKey];
    setTargetList((prev) => [
      {
        id: Date.now(),
        file: sourceFile,
        keterangan: prev[0]?.keterangan || sourceLabel,
        customBlobs: savedSingle?.blobs || null,
        cropRects: savedSingle?.rectMeta || null,
      },
      ...prev.filter((it) => it.file)
    ]);
  };

  const salinDariDaftar = (sourceList, setTargetList, sourceLabel) => {
    const filled = (sourceList || []).filter((it) => it.file);
    if (filled.length === 0) { alert(`Belum ada file "${sourceLabel}" yang diupload sebelumnya untuk disalin.`); return; }
    setTargetList((prev) => [
      ...filled.map((it, i) => ({
        id: Date.now() + i,
        file: it.file,
        keterangan: it.keterangan || prev[0]?.keterangan || sourceLabel,
        customBlobs: it.customBlobs || null,
        cropRects: it.cropRects || null,
      })),
      ...prev.filter((it) => it.file),
    ]);
  };

  const addAcuan = () => setAcuanPeraturan([...acuanPeraturan, { id: Date.now(), type: 'dynamic', aturan: '' }]);
  const removeAcuan = (id) => setAcuanPeraturan(acuanPeraturan.filter(item => item.id !== id));
  const updateAcuan = (id, val) => setAcuanPeraturan(acuanPeraturan.map(item => item.id === id ? { ...item, aturan: val } : item));

  const handleCheckAspekBmp = (id) => {
    setAspekBmp(prev => prev.map(item => item.id === id ? { ...item, checked: !item.checked } : item));
  };
  const addAspekBmpBaru = () => {
    const teksInput = prompt("Masukkan Aspek BMP Tambahan:");
    if (teksInput) {
      setAspekBmp([...aspekBmp, { id: Date.now(), teks: teksInput, checked: true }]);
    }
  };

  // ==========================================
  // GENERATE COVER OTOMATIS
  // ==========================================
  const buildCoverOptions = () => {
    const categoryKey = jenisLhv === 'BMP' ? 'bmp'
      : jenisLhv === 'Kerjasama' ? 'tkdn_kerjasama'
      : jenisLhv === 'Jasa' ? 'tkdn_jasa'
      : 'tkdn_sendiri';
    return {
      categoryKey,
      templateId: templateVarian,
      noLhv: LHVLogic.buildNoLhv({ jenisLhv, tanggalLhv, idBerkas, namaVerifikator }),
      namaPerusahaan,
      namaPerusahaanIndustri: jenisLhv === 'Kerjasama' ? namaPerusahaanIndustri : '',
      bidangUsaha: kbliDeskripsi,
      namaProduk: jenisBarang,
      fotoProdukBlob: fileFotoCover,
      tahun: (String(tanggalLhv || '').split('-')[0] || '').match(/^\d{4}$/) ? String(tanggalLhv).split('-')[0] : String(new Date().getFullYear()),
    };
  };

  const handlePreviewCover = async () => {
    setCoverPreviewLoading(true);
    try {
      const blob = await CoverGenerator.generateCoverImage(buildCoverOptions());
      const url = URL.createObjectURL(blob);
      setCoverPreviewUrl(url);
    } catch (e) {
      console.error(e);
      setStatus('Gagal membuat pratinjau cover: ' + e.message);
    } finally {
      setCoverPreviewLoading(false);
    }
  };

  // Unduh cover saja (PNG) tanpa menyusun seluruh dokumen LHV
  const handleDownloadCover = async () => {
    if (!String(namaPerusahaan || '').trim()) {
      setStatus('Isi Nama Perusahaan terlebih dahulu sebelum membuat cover.');
      return;
    }
    setCoverPreviewLoading(true);
    try {
      const blob = await CoverGenerator.generateCoverImage(buildCoverOptions());
      setCoverPreviewUrl(URL.createObjectURL(blob));
      const bersih = (t) => String(t || '').replace(/[\\/:*?"<>|]+/g, '-').replace(/\s+/g, ' ').trim();
      const nama = ['Cover LHV', bersih(idBerkas), bersih(namaPerusahaan)].filter(Boolean).join(' - ') + '.png';
      LHVLogic.downloadBlob(blob, nama);
      setStatus('Cover berhasil dibuat dan diunduh: ' + nama);
    } catch (e) {
      console.error(e);
      setStatus('Gagal membuat cover: ' + (e && e.message ? e.message : e));
    } finally {
      setCoverPreviewLoading(false);
    }
  };

  // Lampiran R&D bersifat opsional (tergantung klaim pengembangan dari perusahaan), jadi tidak ada peringatan wajib.
  const peringatanLampiran = () => [];

  // Menyusun dokumen Word dari isian saat ini (dipakai tombol Pratinjau & panel langsung)
  const buildPreviewDoc = async (onProgress) => {
    const state = buildFullState();
    if (coverMode === 'auto') {
      const opts = buildCoverOptions();
      let key = '';
      try { key = JSON.stringify(opts, (k, v) => (typeof Blob !== 'undefined' && v instanceof Blob) ? ('B:' + v.size) : v); } catch (e) { key = String(Math.random()); }
      if (coverCacheRef.current.key === key && coverCacheRef.current.blob) {
        state.fileCover = coverCacheRef.current.blob;
      } else {
        try { state.fileCover = await CoverGenerator.generateCoverImage(opts); }
        catch (coverErr) { throw new Error('Gagal membuat cover otomatis: ' + coverErr.message); }
        coverCacheRef.current = { key, blob: state.fileCover };
      }
    }
    return LHVLogic.generateDocxFile(state, onProgress);
  };

  const daftarKekurangan = () => {
    const bmp = String(jenisLhv || '').includes('BMP');
    const cek = [
      ['Nama perusahaan', namaPerusahaan], ['ID Berkas', idBerkas], ['Tanggal LHV', tanggalLhv],
      ['Nama verifikator', namaVerifikator], ['Tanggal verifikasi dokumen', tglVerifikasiDok],
      ['Alamat pabrik', alamatPabrik], [bmp ? 'Nilai BMP' : 'Nilai TKDN', bmp ? nilaiBmp : nilaiTkdn],
    ];
    if (!bmp) cek.push(['Jenis barang', jenisBarang]);
    return cek.filter(([, v]) => !String(v == null ? '' : v).trim()).map(([k]) => k);
  };

  const handlePreview = async () => {
    setStatus('Menyusun pratinjau LHV, mohon tunggu...');
    setProgressPercent(0);
    try {
      const { blob, filename } = await buildPreviewDoc((msg, percent) => {
        setStatus(msg);
        if (percent != null) setProgressPercent(percent);
      });
      setPreviewData({ blob, filename, warnings: peringatanLampiran() });
      setStatus('Pratinjau siap. Periksa letak dokumen, lalu unduh bila sudah rapi.');
      setProgressPercent(null);
    } catch (err) {
      console.error(err);
      setStatus('Error: ' + (err && err.message ? err.message : String(err)));
      setProgressPercent(null);
    }
  };

  const handleSubmit = async (e) => {
    e.preventDefault();
    const peringatan = peringatanLampiran();
    if (peringatan.length && !window.confirm(peringatan.join('\n\n') + '\n\nTetap generate tanpa lampiran tersebut?')) return;
    setStatus('Memproses data & gambar, mohon tunggu...');
    setProgressPercent(0);
    try {
      const state = buildFullState();

      if (coverMode === 'auto') {
        setStatus('Menggambar cover otomatis...');
        try {
          state.fileCover = await CoverGenerator.generateCoverImage(buildCoverOptions());
        } catch (coverErr) {
          console.error(coverErr);
          throw new Error('Gagal membuat cover otomatis: ' + coverErr.message);
        }
      }

      const filename = await LHVLogic.generateAndDownload(state, (msg, percent) => {
        console.log('[LHV]', msg, percent != null ? `(${percent}%)` : '');
        setStatus(msg);
        if (percent != null) setProgressPercent(percent);
      });

      try {
        await LHVLogic.dbSaveProject({
          jenisLhv, namaPerusahaan, idBerkas,
          updatedAt: Date.now(),
          state
        });
      } catch (dbErr) {
        console.warn('Gagal menyimpan ke IndexedDB (tidak fatal):', dbErr);
      }

      setStatus('Sukses! File ' + filename + ' berhasil dibuat & diunduh. (Isian form masih tersimpan sebagai draft kalau perlu generate ulang/perbaikan.)');
      setProgressPercent(100);
      setTimeout(() => setProgressPercent(null), 2500);
      await saveDraft();
    } catch (err) {
      console.error(err);
      setStatus('Error: ' + (err && err.message ? err.message : String(err)) + (err && err.stack ? ('\n\n' + err.stack.split('\n').slice(0, 3).join('\n')) : ''));
      setProgressPercent(null);
    }
  };

  // Layout Styles
  const inputStyle = { width: '100%', padding: '9px', marginTop: '6px', borderRadius: '4px', border: '1px solid #ccc', boxSizing: 'border-box' };
  const readOnlyStyle = { ...inputStyle, backgroundColor: '#e9ecef', color: '#555', cursor: 'not-allowed' };
  const sectionStyle = { border: '1px solid #e0e0e0', padding: '20px', borderRadius: '6px', marginBottom: '20px', backgroundColor: '#fafafa' };
  const sectionTitle = { color: '#0d47a1', marginTop: 0, marginBottom: '15px', fontSize: '15px', borderBottom: '1px solid #ddd', paddingBottom: '8px' };
  const grid2Col = { display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '15px' };
  const tabStyle = (n) => ({ padding: '10px 15px', cursor: 'pointer', borderBottom: activeTab === n ? '3px solid #1976d2' : '3px solid transparent', color: activeTab === n ? '#1976d2' : '#555', fontWeight: activeTab === n ? 'bold' : 'normal', backgroundColor: activeTab === n ? '#f0f7ff' : 'transparent', transition: '0.3s', whiteSpace: 'nowrap' });

  // Render Blok Dinamis dengan penyematan ImagePreview + Tombol Crop PDF
  // Pilihan susunan 1 / 2 kolom di Word untuk satu blok dokumen (BoM, alur proses)
  const renderKolomPilihan = (kunci, bolehIkutUmum) => {
    const nilai = (layoutBlok && layoutBlok[kunci]) || '';
    const set = (v) => setLayoutBlok({ ...(layoutBlok || {}), [kunci]: v });
    const opsi = [['1', '1 kolom', 'gambar besar satu per baris'], ['2', '2 kolom', 'dua gambar per baris']];
    if (bolehIkutUmum) opsi.push(['', 'Ikut layout umum', 'sesuai pilihan di tab 5']);
    return (
      <div style={{ margin: '4px 0 10px', padding: '8px 12px', backgroundColor: '#f1f8e9', border: '1px solid #c5e1a5', borderRadius: '6px', fontSize: '13px', display: 'flex', flexWrap: 'wrap', gap: '6px 16px', alignItems: 'center' }}>
        <strong style={{ color: '#33691e' }}>Susunan di Word:</strong>
        {opsi.map(([v, label, ket]) => (
          <label key={v || 'umum'} style={{ cursor: 'pointer' }} title={ket}>
            <input type="radio" name={'kolom-' + kunci} checked={nilai === v} onChange={() => set(v)} /> {label}
            <span style={{ color: '#777', fontSize: '11px' }}> ({ket})</span>
          </label>
        ))}
      </div>
    );
  };

  const renderDynamicBlock = (title, state, setState) => (
    <div style={{ ...sectionStyle, backgroundColor: '#fff' }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '10px', flexWrap: 'wrap', margin: '0 0 10px 0' }}>
        <h4 style={{ margin: 0, color: '#1976d2' }}>{title}</h4>
        <label style={{ display: 'flex', alignItems: 'center', gap: '5px', fontSize: '12px', color: '#555', cursor: 'pointer' }}>
          <input
            type="checkbox"
            checked={!(state.length > 0 && state.every((it) => it.tanpaKeterangan))}
            onChange={(e) => setTanpaKeterangan(setState, !e.target.checked)}
          />
          Tulis keterangan di LHV
        </label>
      </div>
      {state.map((item, index) => (
        <div key={item.id} style={{ display: 'flex', flexDirection: 'column', gap: '4px', marginBottom: '12px', paddingBottom: '12px', borderBottom: '1px dashed #eee' }}>
          <div style={{ display: 'flex', gap: '10px' }}>
            {item.tanpaKeterangan
              ? <div style={{ ...inputStyle, display: 'flex', alignItems: 'center', color: '#999', backgroundColor: '#f5f5f5', fontSize: '12px' }}>Tanpa keterangan (centang "Tulis keterangan di LHV" untuk mengisi)</div>
              : <input type="text" value={item.keterangan} onChange={(e) => updateDynamic(state, setState, item.id, 'keterangan', e.target.value)} placeholder={`Keterangan ${index + 1}`} style={inputStyle} />}
            <input type="file" accept="image/png, image/jpeg, application/pdf" onChange={(e) => updateDynamic(state, setState, item.id, 'file', e.target.files[0])} style={{ alignSelf: 'center', marginTop: '6px' }} />
            <GDriveButton compact mimeTypes={MIME_DOKUMEN} onFile={(f) => updateDynamic(state, setState, item.id, 'file', f)} />
            <button type="button" onClick={() => removeDynamic(state, setState, item.id)} style={{ padding: '8px', marginTop: '6px', backgroundColor: '#ffebee', color: '#c62828', border: 'none', borderRadius: '4px', cursor: 'pointer' }}>X</button>
          </div>
          <ImagePreview
            file={item.file}
            targetWidth="7 cm"
            uniform={true}
            customBlobs={item.customBlobs}
            cropRects={item.cropRects}
            onOpenCrop={() => setCropModal({
              file: item.file,
              isFormulir: false,
              initialRects: item.cropRects,
              onApply: (blobs, rectMeta) => {
                setState((prev) => prev.map((it) => it.id === item.id ? { ...it, customBlobs: blobs, cropRects: rectMeta } : it));
                setCropModal(null);
              }
            })}
          />
        </div>
      ))}
      <button type="button" onClick={() => addDynamic(state, setState)} style={{ padding: '8px 15px', backgroundColor: '#e3f2fd', color: '#1565c0', border: '1px dashed #1e88e5', borderRadius: '4px', cursor: 'pointer', width: '100%', fontWeight: 'bold' }}>+ Tambah Dokumen</button>
    </div>
  );

  return (
    <div style={liveOn && window.innerWidth >= 1000 ? { fontFamily: 'Arial', padding: '30px', marginRight: '50vw', maxWidth: 'none' } : { fontFamily: 'Arial', padding: '30px', maxWidth: '900px', margin: 'auto' }}>
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '25px', marginBottom: '15px' }}>
        <img src={logoKemenperin} alt="Logo Kemenperin" style={{ height: '70px', objectFit: 'contain' }} />
        <div style={{ textAlign: 'center' }}>
          <h2 style={{ color: '#0d47a1', margin: '0 0 5px 0', fontSize: '24px' }}>Sistem Generator LHV TKDN & BMP</h2>
          <p style={{ margin: 0, fontWeight: 'bold', color: '#555', fontSize: '14px' }}>
            Balai Besar Standardisasi Pelayanan Jasa Pencegahan Pencemaran Industri (BBSPJPPI)
          </p>
        </div>
        <img src={logoBBS} alt="Logo BBSPJPPI" style={{ height: '70px', objectFit: 'contain' }} />
      </div>

      {status && (
        <p style={{
          textAlign: 'center',
          fontWeight: 'bold',
          padding: '12px 16px',
          borderRadius: status.startsWith('Error') ? '6px' : (progressPercent != null ? '6px 6px 0 0' : '6px'),
          margin: '0 0 ' + (progressPercent != null && !status.startsWith('Error') ? '0' : '15px') + ' 0',
          backgroundColor: status.startsWith('Error') ? '#ffebee' : status.startsWith('Sukses') ? '#e8f5e9' : '#fff3e0',
          color: status.startsWith('Error') ? '#c62828' : status.startsWith('Sukses') ? '#2e7d32' : '#e65100',
          border: '1px solid ' + (status.startsWith('Error') ? '#ef9a9a' : status.startsWith('Sukses') ? '#a5d6a7' : '#ffcc80'),
          borderBottom: (progressPercent != null && !status.startsWith('Error')) ? 'none' : undefined,
          whiteSpace: 'pre-wrap'
        }}>{status}</p>
      )}

      {progressPercent != null && !status.startsWith('Error') && (
        <div style={{ marginBottom: '15px' }}>
          <div style={{
            width: '100%',
            height: '22px',
            backgroundColor: '#fff3e0',
            border: '1px solid #ffcc80',
            borderTop: 'none',
            borderRadius: '0 0 6px 6px',
            overflow: 'hidden',
            position: 'relative'
          }}>
            <div style={{
              width: progressPercent + '%',
              height: '100%',
              backgroundColor: progressPercent >= 100 ? '#2e7d32' : '#1976d2',
              transition: 'width 0.3s ease, background-color 0.3s ease',
              borderRadius: progressPercent >= 100 ? '0 0 6px 6px' : '0'
            }} />
            <span style={{
              position: 'absolute',
              top: 0, left: 0, right: 0, bottom: 0,
              display: 'flex', alignItems: 'center', justifyContent: 'center',
              fontSize: '12px', fontWeight: 'bold',
              color: progressPercent > 50 ? '#fff' : '#333',
              textShadow: progressPercent > 50 ? '0 1px 1px rgba(0,0,0,0.3)' : 'none'
            }}>
              {progressPercent}%
            </span>
          </div>
        </div>
      )}

      <div style={{ textAlign: 'center', margin: '0 0 10px 0' }}>
        {draftInfo && (() => {
          const jam = new Date(draftInfo.savedAt).toLocaleTimeString('id-ID');
          if (draftInfo.textOk === false) {
            return (
              <div style={{ fontSize: '12px', color: '#b71c1c', backgroundColor: '#ffebee', border: '1px solid #ef9a9a', borderRadius: '4px', padding: '8px 12px', marginBottom: '8px' }}>
                ⚠ Draft TIDAK tersimpan di browser{draftInfo.error ? ` (${draftInfo.error})` : ''}. Klik <strong>Simpan ke File</strong> agar isian tidak hilang saat aplikasi ditutup.
              </div>
            );
          }
          if (draftInfo.filesOk === false) {
            return (
              <div style={{ fontSize: '12px', color: '#8a5300', backgroundColor: '#fff8e1', border: '1px solid #ffe082', borderRadius: '4px', padding: '8px 12px', marginBottom: '8px' }}>
                {draftInfo.restoredTextOnly
                  ? `⚠ Isian teks dipulihkan, tetapi ${draftInfo.error}. Unggah ulang foto/berkas yang diperlukan.`
                  : `⚠ Isian teks tersimpan (${jam}), tetapi foto/berkas TIDAK ikut tersimpan${draftInfo.error ? ` (${draftInfo.error})` : ''}. Klik Simpan ke File untuk mengamankan semuanya.`}
              </div>
            );
          }
          return (
            <p style={{ fontSize: '12px', color: '#888', margin: '0 0 8px 0' }}>
              💾 {draftInfo.fromFile ? 'Draft dibuka dari file' : 'Draft tersimpan otomatis'} (termasuk foto & hasil crop) — terakhir: {jam}
            </p>
          );
        })()}
        <div style={{ display: 'flex', gap: '8px', justifyContent: 'center', flexWrap: 'wrap' }}>
          <button type="button" onClick={() => { saveDraft(); }} style={{ padding: '6px 12px', fontSize: '12px', backgroundColor: '#fff', color: '#1565c0', border: '1px solid #90caf9', borderRadius: '4px', cursor: 'pointer' }}>
            💾 Simpan Sekarang
          </button>
          <button type="button" onClick={simpanKeFile} style={{ padding: '6px 12px', fontSize: '12px', backgroundColor: '#1976d2', color: '#fff', border: 'none', borderRadius: '4px', cursor: 'pointer', fontWeight: 'bold' }}>
            ⬇ Simpan ke File
          </button>
          <label style={{ padding: '6px 12px', fontSize: '12px', backgroundColor: '#fff', color: '#1565c0', border: '1px solid #90caf9', borderRadius: '4px', cursor: 'pointer' }}>
            📂 Buka dari File
            <input type="file" accept=".zip,application/zip" onChange={bukaDariFile} style={{ display: 'none' }} />
          </label>
        </div>
      </div>

      {/* NAVIGASI MENU UTAMA */}
      <div style={{ display: 'flex', borderBottom: '1px solid #ddd', marginBottom: '25px', overflowX: 'auto' }}>
        <div onClick={() => { saveDraft(); setActiveTab(1); }} style={tabStyle(1)}>1. Cover & Logo</div>
        <div onClick={() => { saveDraft(); setActiveTab(2); }} style={tabStyle(2)}>2. Ringkasan Eksekutif</div>
        <div onClick={() => { saveDraft(); setActiveTab(3); }} style={tabStyle(3)}>3. Hasil Verifikasi</div>
        <div onClick={() => { saveDraft(); setActiveTab(4); }} style={tabStyle(4)}>4. Dokumen Pendukung</div>
        <div onClick={() => { saveDraft(); setActiveTab(5); }} style={tabStyle(5)}>5. Lampiran</div>
      </div>

      <form onSubmit={handleSubmit} onBlur={saveDraft} style={{ backgroundColor: '#fff', padding: '25px', borderRadius: '8px', boxShadow: '0 2px 10px rgba(0,0,0,0.05)' }}>

        {/* ========================================== */}
        {/* MENU 1: DATA AWAL, COVER & LOGO */}
        {/* ========================================== */}
        {activeTab === 1 && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: '15px' }}>
            <h3 style={{ color: '#333', marginTop: 0, borderBottom: '2px solid #eee', paddingBottom: '10px' }}>1. Data Awal & Skema LHV</h3>

            <div style={{ padding: '15px', backgroundColor: '#e8f5e9', border: '1px solid #c8e6c9', borderRadius: '6px' }}>
              <label style={{ fontWeight: 'bold', color: '#2e7d32' }}>Pilih Skema LHV yang akan dibuat:</label>
              <select value={jenisLhv} onChange={(e) => setJenisLhv(e.target.value)} style={{ ...inputStyle, fontWeight: 'bold', fontSize: '15px' }}>
                <option value="Produksi Sendiri">LHV TKDN Produksi Sendiri</option>
                <option value="Kerjasama">LHV TKDN Kerjasama</option>
                <option value="BMP">LHV BMP (Bobot Manfaat Perusahaan)</option>
                <option value="Jasa">LHV TKDN Jasa</option>
                <option value="Gabungan">LHV TKDN Gabungan (Barang & Jasa)</option>
              </select>
            </div>

            <div><label style={{ fontWeight: 'bold' }}>{jenisLhv === 'Kerjasama' ? 'Nama Pelaku Usaha (Pemohon):' : 'Nama Perusahaan (Klien):'}</label><input type="text" value={namaPerusahaan} onChange={(e) => setNamaPerusahaan(e.target.value)} required style={inputStyle} /></div>
            <div><label style={{ fontWeight: 'bold' }}>Tanggal LHV (Tanggal Terbit Laporan):</label><input type="date" value={tanggalLhv} onChange={(e) => setTanggalLhv(e.target.value)} required style={inputStyle} /></div>

            <div style={{ padding: '20px', backgroundColor: '#e3f2fd', borderRadius: '6px' }}>
              <label style={{ fontWeight: 'bold' }}>Cover Laporan:</label><br />
              <div style={{ display: 'flex', gap: '15px', margin: '10px 0' }}>
                <label style={{ fontWeight: 'normal', cursor: 'pointer' }}>
                  <input type="radio" checked={coverMode === 'auto'} onChange={() => setCoverMode('auto')} /> ✨ Buat Otomatis
                </label>
                <label style={{ fontWeight: 'normal', cursor: 'pointer' }}>
                  <input type="radio" checked={coverMode === 'upload'} onChange={() => setCoverMode('upload')} /> 📤 Upload File Cover Sendiri
                </label>
              </div>

              {coverMode === 'upload' ? (
                <>
                  <div style={{ display: 'flex', gap: '8px', alignItems: 'center', marginTop: '10px' }}>
                    <input type="file" accept="image/png, image/jpeg" onChange={(e) => setFileCover(e.target.files[0])} style={{ flex: 1 }} />
                    <GDriveButton mimeTypes={MIME_GAMBAR} onFile={setFileCover} />
                  </div>
                  <ImagePreview file={fileCover} targetWidth="Bebas (Original)" />
                </>
              ) : (
                <div style={{ marginTop: '10px' }}>
                  <p style={{ fontSize: '12px', color: '#555', marginBottom: '12px' }}>
                    Cover akan digambar otomatis (No. LHV, nama perusahaan, bidang usaha, jenis barang diambil dari isian di form ini &amp; tab lain). Cukup pilih warna &amp; unggah foto produk.
                  </p>
                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                    <div>
                      <label style={{ fontWeight: 'bold', fontSize: '13px' }}>Varian Desain Cover:</label><br />
                      <select value={templateVarian} onChange={(e) => setTemplateVarian(e.target.value)} style={inputStyle}>
                        {((typeof CoverGenerator !== 'undefined' && CoverGenerator.TEMPLATES[jenisLhv === 'BMP' ? 'bmp' : jenisLhv === 'Jasa' ? 'jasa' : 'tkdn']) || []).map(id => (
                          <option key={id} value={id}>{id}</option>
                        ))}
                      </select>
                    </div>
                    <div>
                      <label style={{ fontWeight: 'bold', fontSize: '13px' }}>Foto Produk untuk Cover:</label><br />
                      <div style={{ display: 'flex', gap: '8px', alignItems: 'center', marginTop: '6px' }}>
                        <input type="file" accept="image/png, image/jpeg" onChange={(e) => setFileFotoCover(e.target.files[0])} style={{ flex: 1 }} />
                        <GDriveButton mimeTypes={MIME_GAMBAR} onFile={setFileFotoCover} />
                      </div>
                    </div>
                  </div>
                  <div style={{ marginTop: '12px' }}>
                    <label style={{ fontWeight: 'bold', fontSize: '13px' }}>Deskripsi KBLI (untuk cover, opsional):</label>
                    <input type="text" value={kbliDeskripsi} onChange={(e) => setKbliDeskripsi(e.target.value)} placeholder="Contoh: Industri Alat Kesehatan Dalam Subgolongan 2101" style={inputStyle} />
                    <span style={{ fontSize: '11px', color: '#888', display: 'block', marginTop: '4px' }}>Isi nama/deskripsinya saja, TANPA mengulang kode KBLI (kode sudah otomatis ditampilkan dari field "KBLI" di atas)</span>
                  </div>
                  <div style={{ marginTop: '12px' }}>
                    <label style={{ fontWeight: 'bold', fontSize: '13px' }}>Nama Lembaga (subjudul cover):</label>
                    <textarea rows="2" value={namaLembagaCover} onChange={(e) => setNamaLembagaCover(e.target.value)} style={inputStyle}></textarea>
                  </div>

                  <button type="button" onClick={handlePreviewCover} disabled={coverPreviewLoading}
                    style={{ marginTop: '14px', padding: '10px 18px', backgroundColor: '#0d47a1', color: '#fff', border: 'none', borderRadius: '4px', cursor: 'pointer', fontWeight: 'bold' }}>
                    {coverPreviewLoading ? 'Membuat cover...' : '🔍 Lihat Pratinjau Cover'}
                  </button>
                  <button type="button" onClick={handleDownloadCover} disabled={coverPreviewLoading}
                    title="Buat dan unduh cover saja (PNG), tanpa menyusun seluruh dokumen LHV"
                    style={{ marginTop: '14px', marginLeft: '8px', padding: '10px 18px', backgroundColor: '#1b5e20', color: '#fff', border: 'none', borderRadius: '4px', cursor: 'pointer', fontWeight: 'bold' }}>
                    ⬇ Generate Cover Saja (PNG)
                  </button>

                  {coverPreviewUrl && (
                    <div style={{ marginTop: '15px', textAlign: 'center' }}>
                      <img src={coverPreviewUrl} alt="Pratinjau Cover" style={{ maxWidth: '320px', width: '100%', border: '1px solid #ccc', borderRadius: '4px', boxShadow: '0 2px 8px rgba(0,0,0,0.15)' }} />
                    </div>
                  )}
                </div>
              )}
            </div>
            <div style={{ padding: '20px', backgroundColor: '#fff3e0', borderRadius: '6px' }}>
              <label style={{ fontWeight: 'bold' }}>Unggah Logo Perusahaan (Klien):</label><br />
              <div style={{ display: 'flex', gap: '8px', alignItems: 'center', marginTop: '10px' }}>
                <input type="file" accept="image/png, image/jpeg" onChange={(e) => setFileLogo(e.target.files[0])} style={{ flex: 1 }} />
                <GDriveButton mimeTypes={MIME_GAMBAR} onFile={setFileLogo} />
              </div>
              <ImagePreview file={fileLogo} targetWidth="2 cm" />
            </div>
          </div>
        )}

        {/* ========================================== */}
        {/* MENU 2: RINGKASAN EKSEKUTIF & ACUAN */}
        {/* ========================================== */}
        {activeTab === 2 && (
          <div>
            <h3 style={{ color: '#333', marginTop: 0, marginBottom: '20px' }}>Tabel Ringkasan Eksekutif & Bab Pendahuluan</h3>

            {jenisLhv !== 'BMP' && (
              <div style={{ ...sectionStyle, borderColor: '#1976d2', backgroundColor: '#f0f7ff' }}>
                <h4 style={{ ...sectionTitle, color: '#1976d2', borderBottom: '1px solid #bbdefb' }}>Acuan Peraturan (Bab Pendahuluan LHV)</h4>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '10px' }}>
                  {acuanPeraturan
                    .filter(item => {
                      if (item.id === 6 && !permenperin.includes('35 Tahun 2025')) return false;
                      return true;
                    })
                    .map((item, index) => (
                      <div key={item.id} style={{ display: 'flex', gap: '10px' }}>
                        <div style={{ padding: '10px', backgroundColor: '#e3f2fd', border: '1px solid #90caf9', borderRadius: '4px', fontWeight: 'bold', color: '#1565c0' }}>{index + 1}.</div>
                        {item.type === 'dropdown' ? (
                          <select
                            value={item.aturan}
                            onChange={(e) => {
                              if (item.id === 2) {
                                handlePermenperinChange(e);
                              } else {
                                updateAcuan(item.id, e.target.value);
                              }
                            }}
                            style={{ ...inputStyle, marginTop: 0, flex: 1, backgroundColor: '#fff', color: '#333' }}
                          >
                            {(item.options.includes(item.aturan) ? item.options : [item.aturan, ...item.options]).map((opt, i) => <option key={i} value={opt}>{opt}</option>)}
                          </select>
                        ) : item.type === 'fixed' ? (
                          <textarea rows="2" value={item.aturan} readOnly style={{ ...readOnlyStyle, marginTop: 0, flex: 1, resize: 'none' }}></textarea>
                        ) : (
                          <textarea rows="2" value={item.aturan} onChange={(e) => updateAcuan(item.id, e.target.value)} style={{ ...inputStyle, marginTop: 0, flex: 1 }} placeholder="Masukkan nama peraturan tambahan..."></textarea>
                        )}
                        {item.type === 'dynamic' ? (
                          <button type="button" onClick={() => removeAcuan(item.id)} style={{ padding: '10px', backgroundColor: '#ffebee', color: '#c62828', border: '1px solid #ffcdd2', borderRadius: '4px', cursor: 'pointer' }}>X</button>
                        ) : (
                          <button type="button" disabled style={{ padding: '10px', backgroundColor: '#f5f5f5', color: '#ccc', border: '1px solid #ddd', borderRadius: '4px', cursor: 'not-allowed' }}>X</button>
                        )}
                      </div>
                    ))}
                </div>
                <button type="button" onClick={addAcuan} style={{ marginTop: '15px', padding: '10px 15px', backgroundColor: '#fff', color: '#1976d2', border: '1px dashed #1976d2', borderRadius: '4px', cursor: 'pointer', width: '100%', fontWeight: 'bold' }}>+ Tambah Acuan Peraturan Baru</button>
              </div>
            )}

            {jenisLhv === 'BMP' && (
              <div style={{ ...sectionStyle, borderColor: '#673ab7', backgroundColor: '#f3e5f5' }}>
                <h4 style={{ ...sectionTitle, color: '#512da8', borderColor: '#d1c4e9' }}>Aspek BMP yang Diverifikasi (Checklist)</h4>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr', gap: '10px', maxHeight: '300px', overflowY: 'auto', padding: '10px', backgroundColor: '#fff', borderRadius: '4px', border: '1px solid #ddd' }}>
                  {aspekBmp.map((aspek) => (
                    <label key={aspek.id} style={{ display: 'flex', alignItems: 'center', gap: '10px', fontSize: '13px', cursor: 'pointer', padding: '4px 0' }}>
                      <input type="checkbox" checked={aspek.checked} onChange={() => handleCheckAspekBmp(aspek.id)} style={{ transform: 'scale(1.2)' }} />
                      {aspek.teks}
                    </label>
                  ))}
                </div>
                <button type="button" onClick={addAspekBmpBaru} style={{ marginTop: '12px', padding: '8px 12px', backgroundColor: '#673ab7', color: '#fff', border: 'none', borderRadius: '4px', cursor: 'pointer', fontWeight: 'bold', fontSize: '12px' }}>+ Tambah Kriteria Aspek Custom</button>
              </div>
            )}

            <div style={sectionStyle}>
              <h4 style={sectionTitle}>A. Data Administrasi LHV</h4>
              <div style={grid2Col}>
                <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>1. ID Berkas:</label><input type="text" value={idBerkas} onChange={(e) => setIdBerkas(e.target.value)} style={inputStyle} /></div>
                <div>
                  <label style={{ fontWeight: 'bold', fontSize: '13px' }}>2. Dasar Hukum (Permenperin):</label>
                  <select value={permenperin} onChange={handlePermenperinChange} style={inputStyle}>
                    <option value="Peraturan Menteri Perindustrian Nomor 35 Tahun 2025 tentang Ketentuan dan Tata Cara Sertifikasi Tingkat Komponen Dalam Negeri dan Bobot Manfaat Perusahaan">Permenperin No. 35 Tahun 2025</option>
                    <option value="Peraturan Menteri Perindustrian Nomor 31 Tahun 2022 tentang Ketentuan dan Tata Cara Penghitungan Nilai Tingkat Komponen Dalam Negeri Alat Kesehatan dan Alat Kesehatan Diagnostik In Vitro">Permenperin No. 31 Tahun 2022</option>
                    <option value="Peraturan Menteri Perindustrian Nomor 22 Tahun 2020 tentang Ketentuan dan Tata Cara Penghitungan Nilai Tingkat Komponen Dalam Negeri Produk Elektronika dan Telematika">Permenperin No. 22 Tahun 2020</option>
                  </select>
                </div>
                <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>7. Tgl. Verifikasi Dokumen:</label><input type="date" value={tglVerifikasiDok} onChange={(e) => setTglVerifikasiDok(e.target.value)} style={inputStyle} /></div>
                <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>8. Tgl. Verifikasi Proses (On-Site):</label><input type="date" value={tglVerifikasiLapangan} onChange={(e) => setTglVerifikasiLapangan(e.target.value)} style={inputStyle} /></div>
              </div>
            </div>

            <div style={sectionStyle}>
              <h4 style={sectionTitle}>B. Identitas Perusahaan</h4>
              <div style={grid2Col}>
                <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>{jenisLhv === 'Kerjasama' ? 'Nama Pelaku Usaha:' : 'Nama Perusahaan:'}</label><input type="text" value={namaPerusahaan} readOnly style={readOnlyStyle} /></div>

                {jenisLhv === 'Kerjasama' && (
                  <>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px', color: '#d84315' }}>Nama Perusahaan Industri:</label><input type="text" value={namaPerusahaanIndustri} onChange={(e) => setNamaPerusahaanIndustri(e.target.value)} style={inputStyle} /></div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px', color: '#d84315' }}>Alamat Perusahaan Industri (Kantor):</label><textarea rows="2" value={alamatPerusahaanIndustri} onChange={(e) => setAlamatPerusahaanIndustri(e.target.value)} style={inputStyle}></textarea></div>
                  </>
                )}

                <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>{jenisLhv === 'Kerjasama' ? 'Alamat Kantor Pelaku Usaha:' : 'Alamat Kantor Perusahaan:'}</label><textarea rows="2" value={alamatKantor} onChange={(e) => setAlamatKantor(e.target.value)} style={inputStyle}></textarea></div>
                <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>{jenisLhv === 'Kerjasama' ? 'Alamat Pabrik Perusahaan Industri:' : 'Alamat Lokasi Pabrik:'}</label><textarea rows="2" value={alamatPabrik} onChange={(e) => setAlamatPabrik(e.target.value)} style={inputStyle}></textarea></div>

                <div>
                  <label style={{ fontWeight: 'bold', fontSize: '13px' }}>{jenisLhv === 'Kerjasama' ? 'Skala Pelaku Usaha:' : 'Skala Perusahaan:'}</label>
                  <select value={skalaPerusahaan} onChange={(e) => setSkalaPerusahaan(e.target.value)} style={inputStyle}>
                    <option value="Perorangan">Perorangan</option>
                    <option value="Mikro">Mikro</option>
                    <option value="Kecil">Kecil</option>
                    <option value="Menengah">Menengah</option>
                    <option value="Besar">Besar</option>
                  </select>
                </div>

                {jenisLhv === 'Kerjasama' && (
                  <div>
                    <label style={{ fontWeight: 'bold', fontSize: '13px', color: '#d84315' }}>Skala Perusahaan Industri:</label>
                    <select value={skalaPerusahaanIndustri} onChange={(e) => setSkalaPerusahaanIndustri(e.target.value)} style={inputStyle}>
                      <option value="Perorangan">Perorangan</option>
                      <option value="Mikro">Mikro</option>
                      <option value="Kecil">Kecil</option>
                      <option value="Menengah">Menengah</option>
                      <option value="Besar">Besar</option>
                    </select>
                  </div>
                )}

                <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>{jenisLhv === 'Kerjasama' ? 'Nomor Izin Pelaku Usaha:' : 'Nomor Perizinan Berusaha (NIB):'}</label><input type="text" value={noIzin} onChange={(e) => setNoIzin(e.target.value)} style={inputStyle} /></div>

                {jenisLhv === 'Kerjasama' && (
                  <div><label style={{ fontWeight: 'bold', fontSize: '13px', color: '#d84315' }}>Nomor Izin Perusahaan Industri:</label><input type="text" value={noIzinPerusahaanIndustri} onChange={(e) => setNoIzinPerusahaanIndustri(e.target.value)} style={inputStyle} /></div>
                )}
              </div>
            </div>

            {jenisLhv !== 'BMP' && (
              <div style={sectionStyle}>
                <h4 style={sectionTitle}>C. Spesifikasi Barang</h4>
                <div style={grid2Col}>
                  <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Kelompok Barang:</label>
                    <select value={kelompokBarang} onChange={(e) => setKelompokBarang(e.target.value)} style={inputStyle}>
                      <option value="">-- Pilih Kelompok Barang --</option>
                      {KELOMPOK_BARANG_OPTIONS.map((opt) => (
                        <option key={opt} value={opt}>{opt}</option>
                      ))}
                    </select>
                  </div>
                  <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Jenis Barang:</label><input type="text" value={jenisBarang} onChange={(e) => setJenisBarang(e.target.value)} style={inputStyle} /></div>
                  <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Merek Barang:</label><input type="text" value={merekBarang} onChange={(e) => setMerekBarang(e.target.value)} style={inputStyle} /></div>
                  <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Tipe Barang:</label><input type="text" value={tipeBarang} onChange={(e) => setTipeBarang(e.target.value)} style={inputStyle} /></div>
                  <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>{jenisLhv === 'Kerjasama' ? 'KBLI Perusahaan Industri:' : 'KBLI:'}</label><input type="text" value={kbli} onChange={(e) => setKbli(e.target.value)} placeholder="Contoh: 28130" style={inputStyle} /></div>
                  <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Kode HS:</label><input type="text" value={kodeHs} onChange={(e) => setKodeHs(e.target.value)} style={inputStyle} /></div>
                  <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>{jenisLhv === 'Kerjasama' ? 'Kapasitas Produksi Perusahaan Industri:' : 'Kapasitas Produksi:'}</label><input type="text" value={kapasitasProduksi} onChange={(e) => setKapasitasProduksi(e.target.value)} style={inputStyle} /></div>
                  <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Spesifikasi Barang:</label><textarea rows="2" value={spesifikasiBarang} onChange={(e) => setSpesifikasiBarang(e.target.value)} style={inputStyle}></textarea></div>
                  <div style={{ gridColumn: '1 / -1', padding: '15px', backgroundColor: '#f3f8ff', borderRadius: '6px' }}>
                    <label style={{ fontWeight: 'bold', fontSize: '13px' }}>
                      {jenisLhv === 'Kerjasama' ? 'Unggah Foto Produk (tampil di Ringkasan Eksekutif, tag {{ foto_produk }}):' : 'Unggah Foto Barang (tampil di Ringkasan Eksekutif, tag {{ foto_barang }}):'}
                    </label><br />
                    {jenisLhv === 'Kerjasama' ? (
                      <>
                        <div style={{ display: 'flex', gap: '8px', alignItems: 'center', marginTop: '10px' }}>
                          <input type="file" accept="image/png, image/jpeg" onChange={(e) => setFileFotoProdukUtama(e.target.files[0])} style={{ flex: 1 }} />
                          <GDriveButton mimeTypes={MIME_GAMBAR} onFile={setFileFotoProdukUtama} />
                        </div>
                        <ImagePreview file={fileFotoProdukUtama} targetWidth="7 cm" />
                        <p style={{ fontSize: '12px', color: '#777', marginTop: '5px' }}>Catatan: kalau tidak diisi, foto pertama dari galeri "Foto Produk" di tab Dokumen Pendukung akan dipakai sebagai gantinya.</p>
                      </>
                    ) : (
                      <>
                        <div style={{ display: 'flex', gap: '8px', alignItems: 'center', marginTop: '10px' }}>
                          <input type="file" accept="image/png, image/jpeg" onChange={(e) => setFileFotoBarang(e.target.files[0])} style={{ flex: 1 }} />
                          <GDriveButton mimeTypes={MIME_GAMBAR} onFile={setFileFotoBarang} />
                        </div>
                        <ImagePreview file={fileFotoBarang} targetWidth="7 cm" />
                      </>
                    )}
                  </div>
                </div>
              </div>
            )}

            {jenisLhv === 'BMP' ? (
              <div style={{ ...sectionStyle, borderColor: '#009688', backgroundColor: '#e0f2f1' }}>
                <h4 style={{ ...sectionTitle, color: '#004d40', borderColor: '#b2dfdb' }}>D. Capaian Nilai Bobot Manfaat Perusahaan (BMP)</h4>
                <div style={grid2Col}>
                  <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Total Nilai BMP Akhir (%):</label><input type="number" step="0.01" value={nilaiBmp} onChange={(e) => setNilaiBmp(e.target.value)} onBlur={(e) => setTerbilangBmp(nilaiKeTerbilangPersen(e.target.value))} style={inputStyle} /></div>
                  <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Terbilang (Nilai BMP):</label><input type="text" value={terbilangBmp} onChange={(e) => setTerbilangBmp(e.target.value)} style={inputStyle} /></div>
                </div>
              </div>
            ) : (
              <div style={sectionStyle}>
                <h4 style={sectionTitle}>D. Hasil Nilai TKDN & Brainware</h4>
                <div style={grid2Col}>
                  <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Nilai TKDN (%):</label><input type="number" step="0.01" value={nilaiTkdn} onChange={(e) => setNilaiTkdn(e.target.value)} onBlur={(e) => setTerbilangTkdn(nilaiKeTerbilangPersen(e.target.value))} style={inputStyle} /></div>
                  <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Terbilang (TKDN):</label><input type="text" value={terbilangTkdn} onChange={(e) => setTerbilangTkdn(e.target.value)} style={inputStyle} /></div>
                  <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Nilai Brainware (%):</label><input type="number" step="0.01" value={nilaiBrainware} onChange={(e) => setNilaiBrainware(e.target.value)} onBlur={(e) => setTerbilangBrainware(nilaiKeTerbilangPersen(e.target.value))} style={inputStyle} /></div>
                  <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Terbilang (Brainware):</label><input type="text" value={terbilangBrainware} onChange={(e) => setTerbilangBrainware(e.target.value)} style={inputStyle} /></div>
                </div>
              </div>
            )}

            <div style={{ ...sectionStyle, backgroundColor: '#fdf8e4', borderColor: '#f2c97d' }}>
              <h4 style={{ ...sectionTitle, color: '#8a6d3b', borderColor: '#faebcc' }}>E. Pengesahan Laporan</h4>
              <div style={grid2Col}>
                <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Nama Verifikator:</label><input type="text" value={namaVerifikator} onChange={(e) => setNamaVerifikator(e.target.value)} style={inputStyle} /></div>
                <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>NIP Verifikator:</label><input type="text" value={nipVerifikator} onChange={(e) => setNipVerifikator(e.target.value)} style={inputStyle} /></div>
                <div style={{ gridColumn: '1 / -1', padding: '10px', backgroundColor: '#fff', borderRadius: '4px', border: '1px dashed #ccc' }}>
                  <label style={{ fontWeight: 'bold', fontSize: '13px' }}>Scan Tanda Tangan Verifikator (PNG):</label>
                  <div style={{ display: 'flex', gap: '8px', alignItems: 'center', marginTop: '5px' }}>
                    <input type="file" accept="image/png, image/jpeg" onChange={(e) => updateSingleFile('ttd', setFileTtdVerifikator, e.target.files[0])} style={{ flex: 1 }} />
                    <GDriveButton mimeTypes={['image/png', 'image/jpeg']} onFile={(f) => updateSingleFile('ttd', setFileTtdVerifikator, f)} />
                  </div>
                  <ImagePreview
                    file={fileTtdVerifikator}
                    targetWidth="2 cm"
                    customBlobs={customBlobsSingle.ttd?.blobs}
                    cropRects={customBlobsSingle.ttd?.rectMeta}
                    onOpenCrop={() => setCropModal({
                      file: fileTtdVerifikator,
                      isFormulir: false,
                      initialRects: customBlobsSingle.ttd?.rectMeta,
                      onApply: (blobs, rectMeta) => {
                        setCustomBlobsSingle((prev) => ({ ...prev, ttd: { blobs: (blobs || []).slice(0, 1), rectMeta: (rectMeta || []).slice(0, 1) } }));
                        setCropModal(null);
                      }
                    })}
                  />
                  <div style={{ fontSize: '11px', color: '#777', marginTop: '4px' }}>Klik <strong>✂️ Pratinjau &amp; Crop</strong> untuk memangkas area kosong di sekitar tanda tangan dan mengatur lebarnya di Word.</div>
                </div>
                <div>
                  <label style={{ fontWeight: 'bold', fontSize: '13px' }}>Pejabat yang Mengetahui:</label>
                  <select value={pejabatMengetahui} onChange={handlePejabatChange} style={inputStyle}>
                    <option value="">-- Pilih Pejabat --</option>
                    <option value="Kepala BBSPJPPI">Kepala BBSPJPPI</option>
                    <option value="Plh. Kepala BBSPJPPI">Plh. Kepala BBSPJPPI</option>
                  </select>
                </div>
                <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Nama Pejabat:</label><input type="text" value={namaPejabat} onChange={(e) => setNamaPejabat(e.target.value)} style={inputStyle} /></div>
                <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>NIP Pejabat:</label><input type="text" value={nipPejabat} onChange={(e) => setNipPejabat(e.target.value)} style={inputStyle} /></div>
              </div>
            </div>
          </div>
        )}

        {/* ========================================== */}
        {/* MENU 3: HASIL VERIFIKASI */}
        {/* ========================================== */}
        {activeTab === 3 && (
          <div>
            <h3 style={{ color: '#333', marginTop: 0, marginBottom: '5px' }}>Rincian Hasil Verifikasi</h3>

            <label style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', margin: '0 0 12px 0', padding: '6px 12px', backgroundColor: '#f1f8e9', border: '1px solid #c5e1a5', borderRadius: '6px', fontSize: '13px', cursor: 'pointer' }}>
              <input type="checkbox" checked={formulirTulisKet} onChange={(e) => setFormulirTulisKet(e.target.checked)} />
              <span><strong>Tulis keterangan di LHV</strong> (mis. "Formulir 1.1" di atas tiap formulir)</span>
            </label>

            <div style={{ display: 'flex', gap: '15px', margin: '0 0 15px 0' }}>
              <label style={{ fontWeight: 'normal', cursor: 'pointer', fontSize: '13px' }}>
                <input type="radio" checked={modeFormulir === 'perItem'} onChange={() => setModeFormulir('perItem')} /> 📑 Upload Satu per Satu
              </label>
              <label style={{ fontWeight: 'normal', cursor: 'pointer', fontSize: '13px' }}>
                <input type="radio" checked={modeFormulir === 'gabungan'} onChange={() => setModeFormulir('gabungan')} /> 📚 Upload 1 Dokumen Gabungan (Otomatis Dipecah)
              </label>
            </div>

            {modeFormulir === 'gabungan' ? (
              <div style={{ padding: '15px', border: '1px solid #e0e0e0', borderRadius: '6px', backgroundColor: '#fafafa' }}>
                <p style={{ color: '#666', fontSize: '13px', marginTop: 0 }}>
                  Upload 1 file PDF yang berisi SEMUA formulir sekaligus — sistem akan otomatis memangkas margin kosong/footer, atau klik <strong>✂️ Pratinjau &amp; Crop</strong> untuk mengatur area potongan tiap halaman secara manual.
                </p>
                <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
                  <input type="file" accept="application/pdf,image/png,image/jpeg" onChange={(e) => updateSingleFile('formulirGabungan', setFileFormulirGabungan, e.target.files[0])} style={{ flex: 1 }} />
                  <GDriveButton mimeTypes={MIME_DOKUMEN} onFile={(f) => updateSingleFile('formulirGabungan', setFileFormulirGabungan, f)} />
                </div>
                <ImagePreview
                  file={fileFormulirGabungan}
                  targetWidth="16,5 cm (penuh lebar)"
                  customBlobs={customBlobsSingle.formulirGabungan?.blobs}
                    cropRects={customBlobsSingle.formulirGabungan?.rectMeta}
                  onOpenCrop={() => setCropModal({
                    file: fileFormulirGabungan,
                    isFormulir: true,
                    initialRects: customBlobsSingle.formulirGabungan?.rectMeta,
                    onApply: (blobs, rectMeta) => {
                      setCustomBlobsSingle((prev) => ({ ...prev, formulirGabungan: { blobs, rectMeta } }));
                      setCropModal(null);
                    }
                  })}
                />
              </div>
            ) : (
              <>
                <p style={{ color: '#666', fontSize: '14px', marginBottom: '20px' }}>
                  Sistem otomatis menyediakan <strong>{formulirVerifikasi.length} baris</strong> sesuai dasar hukum yang Anda pilih di Menu 2. Klik <strong>✂️ Pratinjau &amp; Crop</strong> jika mengunggah PDF agar area tabel terpotong presisi.
                </p>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '15px' }}>
                  {formulirVerifikasi.map((form) => (
                    <div key={form.id} style={{ display: 'flex', flexDirection: 'column', gap: '10px', padding: '15px', border: '1px solid #e0e0e0', borderRadius: '6px', backgroundColor: '#fafafa' }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '15px' }}>
                        <div style={{ flex: '1' }}>
                          <label style={{ fontWeight: 'bold', fontSize: '12px' }}>Judul Formulir:</label>
                          <input type="text" value={form.judul} onChange={(e) => setFormulirVerifikasi(formulirVerifikasi.map(f => f.id === form.id ? { ...f, judul: e.target.value } : f))} style={inputStyle} />
                        </div>
                        <div style={{ flex: '2' }}>
                          <label style={{ fontWeight: 'bold', fontSize: '12px' }}>Unggah Hasil Formulir (PNG/JPG/PDF/Excel):</label>
                          <div style={{ display: 'flex', gap: '8px', alignItems: 'center', marginTop: '8px' }}>
                            <input
                              type="file"
                              accept="image/png, image/jpeg, application/pdf, .xlsx, .xls"
                              onChange={(e) => setFormulirVerifikasi(formulirVerifikasi.map(f => f.id === form.id ? { ...f, file: e.target.files[0], customBlobs: null, cropRects: null } : f))}
                              style={{ flex: 1 }}
                            />
                            <GDriveButton
                              mimeTypes={MIME_FORMULIR}
                              onFile={(fl) => setFormulirVerifikasi(formulirVerifikasi.map(f => f.id === form.id ? { ...f, file: fl, customBlobs: null, cropRects: null } : f))}
                            />
                          </div>
                          <span style={{ fontSize: '11px', color: '#888', display: 'block', marginTop: '4px' }}>Bisa gambar (PNG/JPG), PDF (bisa di-crop manual per halaman), atau Excel (.xlsx/.xls)</span>
                        </div>
                        <button type="button" onClick={() => setFormulirVerifikasi(formulirVerifikasi.filter(f => f.id !== form.id))} style={{ padding: '8px 12px', backgroundColor: '#ffebee', color: '#c62828', border: 'none', borderRadius: '4px', cursor: 'pointer', marginTop: '20px' }}>X</button>
                      </div>
                      <ImagePreview
                        file={form.file}
                        targetWidth="16,5 cm (penuh lebar)"
                        customBlobs={form.customBlobs}
                        cropRects={form.cropRects}
                        onOpenCrop={() => setCropModal({
                          file: form.file,
                          isFormulir: true,
                          initialRects: form.cropRects,
                          onApply: (blobs, rectMeta) => {
                            setFormulirVerifikasi((prev) => prev.map((f) => f.id === form.id ? { ...f, customBlobs: blobs, cropRects: rectMeta } : f));
                            setCropModal(null);
                          }
                        })}
                      />
                    </div>
                  ))}
                </div>
                <button type="button" onClick={() => setFormulirVerifikasi([...formulirVerifikasi, { id: Date.now(), judul: 'Formulir Tambahan', file: null }])} style={{ marginTop: '20px', padding: '10px 15px', backgroundColor: '#e3f2fd', color: '#1565c0', border: '1px dashed #1e88e5', borderRadius: '4px', cursor: 'pointer', width: '100%', fontWeight: 'bold' }}>+ Tambah Formulir Baru</button>
              </>
            )}
          </div>
        )}

        {/* ========================================== */}
        {/* MENU 4: DOKUMEN PENDUKUNG */}
        {/* ========================================== */}
        {activeTab === 4 && (
          <div>
            <h3 style={{ color: '#333', marginTop: 0, marginBottom: '20px' }}>Dokumen Pendukung ({jenisLhv})</h3>

            <label style={{ display: 'flex', alignItems: 'flex-start', gap: '8px', margin: '0 0 15px 0', padding: '10px 14px', backgroundColor: '#f1f8e9', border: '1px solid #c5e1a5', borderRadius: '6px', fontSize: '13px', cursor: 'pointer' }}>
              <input type="checkbox" checked={ketTidakAda} onChange={(e) => setKetTidakAda(e.target.checked)} style={{ marginTop: '3px' }} />
              <span><strong>Cetak keterangan "Tidak ada ..." bila dokumen tidak diunggah.</strong> Mis. jika Sertifikat Produk atau BPOM kosong, LHV menulis "Tidak ada sertifikat produk." / "Tidak ada BPOM." di bagian tersebut. Matikan bila bagian kosong tidak perlu diberi keterangan.</span>
            </label>

            <div style={{ padding: '15px', backgroundColor: '#fff8e1', border: '1px solid #ffe082', borderRadius: '6px', marginBottom: '20px' }}>
              <label style={{ fontWeight: 'bold', fontSize: '13px' }}>🖼️ Tata Letak Galeri Foto (berlaku untuk semua bagian di tab ini):</label>
              <div style={{ display: 'flex', gap: '15px', marginTop: '8px', flexWrap: 'wrap' }}>
                <label style={{ fontWeight: 'normal', cursor: 'pointer', fontSize: '13px' }}>
                  <input type="radio" checked={layoutGambar === '1'} onChange={() => setLayoutGambar('1')} /> 1 foto besar per baris
                </label>
                <label style={{ fontWeight: 'normal', cursor: 'pointer', fontSize: '13px' }}>
                  <input type="radio" checked={layoutGambar === '2'} onChange={() => setLayoutGambar('2')} /> 2 foto per baris (bawaan)
                </label>
                <label style={{ fontWeight: 'normal', cursor: 'pointer', fontSize: '13px' }}>
                  <input type="radio" checked={layoutGambar === '4'} onChange={() => setLayoutGambar('4')} /> 4 foto kecil (hemat halaman)
                </label>
              </div>
              <p style={{ fontSize: '11px', color: '#777', margin: '8px 0 0 0' }}>
                Catatan: struktur tabel di template tetap 2 kolom. "1 foto besar" menampilkan 1 foto per baris (kolom sebelahnya kosong).
                "4 foto kecil" tetap 2 kolom tapi ukuran foto diperkecil, sehingga lebih banyak baris (dan foto) yang muat dalam 1 halaman cetak.
              </p>
            </div>

            {jenisLhv === 'BMP' ? (
              <>
                <p style={{ fontSize: '13px', color: '#666', marginTop: '-10px', marginBottom: '20px' }}>* Silakan unggah bukti administrasi pendukung untuk setiap aspek indikator penilaian BMP berikut (Format dapat berupa Gambar maupun PDF).</p>

                <div style={sectionStyle}>
                  <h4 style={sectionTitle}>1.a. Profil Perusahaan (Kantor)</h4>
                  <div style={grid2Col}>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Nama Perusahaan:</label><input type="text" value={namaPerusahaan} readOnly style={readOnlyStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Status Perusahaan:</label>
                      <select value={statusKantor} onChange={(e) => setStatusKantor(e.target.value)} style={inputStyle}><option value="PMDN">PMDN</option><option value="PMA">PMA</option></select>
                    </div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Alamat Kantor:</label><textarea rows="2" value={alamatKantor} onChange={(e) => setAlamatKantor(e.target.value)} style={inputStyle}></textarea></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Telepon:</label><input type="text" value={teleponKantor} onChange={(e) => setTeleponKantor(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Fax:</label><input type="text" value={faxKantor} onChange={(e) => setFaxKantor(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Email:</label><input type="email" value={emailKantor} onChange={(e) => setEmailKantor(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Website:</label><input type="text" value={websiteKantor} onChange={(e) => setWebsiteKantor(e.target.value)} style={inputStyle} /></div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Narahubung (PIC):</label><input type="text" value={picKantor} onChange={(e) => setPicKantor(e.target.value)} style={inputStyle} /></div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Akta Pendirian/Perusahaan:</label><textarea rows="2" value={aktaKantor} onChange={(e) => setAktaKantor(e.target.value)} style={inputStyle}></textarea></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>NPWP:</label><input type="text" value={npwpKantor} onChange={(e) => setNpwpKantor(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>IUI / NIB:</label><input type="text" value={noIzin} onChange={(e) => setNoIzin(e.target.value)} style={inputStyle} /></div>
                  </div>
                </div>

                <div style={sectionStyle}>
                  <h4 style={{ ...sectionTitle, display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px' }}>
                    <span>1.b. Profil Perusahaan (Pabrik)</span>
                    <label style={{ fontSize: '13px', fontWeight: 'normal', color: '#1565c0', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '5px', backgroundColor: '#e3f2fd', padding: '5px 10px', borderRadius: '4px', border: '1px solid #90caf9' }}>
                      <input type="checkbox" checked={samaDenganKantor} onChange={(e) => setSamaDenganKantor(e.target.checked)} style={{ transform: 'scale(1.2)' }} />
                      <b>Data pabrik sama dengan data kantor</b>
                    </label>
                  </h4>
                  <div style={grid2Col}>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Nama Perusahaan:</label><input type="text" value={namaPerusahaan} readOnly style={readOnlyStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Status Perusahaan:</label>
                      <select value={statusPabrik} onChange={(e) => setStatusPabrik(e.target.value)} disabled={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle}><option value="PMDN">PMDN</option><option value="PMA">PMA</option></select>
                    </div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Alamat Pabrik:</label><textarea rows="2" value={alamatPabrik} onChange={(e) => setAlamatPabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle}></textarea></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Telepon:</label><input type="text" value={teleponPabrik} onChange={(e) => setTeleponPabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Fax:</label><input type="text" value={faxPabrik} onChange={(e) => setFaxPabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Email:</label><input type="email" value={emailPabrik} onChange={(e) => setEmailPabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Website:</label><input type="text" value={websitePabrik} onChange={(e) => setWebsitePabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle} /></div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Narahubung (PIC):</label><input type="text" value={picPabrik} onChange={(e) => setPicPabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle} /></div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Akta Pendirian/Perusahaan:</label><textarea rows="2" value={aktaPabrik} onChange={(e) => setAktaPabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle}></textarea></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>NPWP:</label><input type="text" value={npwpPabrik} onChange={(e) => setNpwpPabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>IUI / NIB:</label><input type="text" value={noIzin} onChange={(e) => setNoIzin(e.target.value)} style={inputStyle} /></div>
                  </div>
                </div>

                <div style={{ marginBottom: '15px', padding: '10px', backgroundColor: '#e3f2fd', borderRadius: '4px' }}>
                  <label style={{ fontWeight: 'bold', fontSize: '13px' }}>Struktur Organisasi Perusahaan (Gambar/PDF):</label>
                  <div style={{ display: 'flex', gap: '8px', alignItems: 'center', marginTop: '5px' }}>
                    <input type="file" accept="image/png, image/jpeg, application/pdf" onChange={(e) => updateSingleFile('struktur', setFileStruktur, e.target.files[0])} style={{ flex: 1 }} />
                    <GDriveButton mimeTypes={MIME_DOKUMEN} onFile={(f) => updateSingleFile('struktur', setFileStruktur, f)} />
                  </div>
                  <ImagePreview
                    file={fileStruktur}
                    targetWidth="16 cm"
                    customBlobs={customBlobsSingle.struktur?.blobs}
                    cropRects={customBlobsSingle.struktur?.rectMeta}
                    onOpenCrop={() => setCropModal({
                      file: fileStruktur,
                      isFormulir: false,
                      initialRects: customBlobsSingle.struktur?.rectMeta,
                      onApply: (blobs, rectMeta) => {
                        setCustomBlobsSingle((prev) => ({ ...prev, struktur: { blobs, rectMeta } }));
                        setCropModal(null);
                      }
                    })}
                  />
                </div>
                {aspekBmp.find(a => a.id === 2)?.checked && renderDynamicBlock("1. Bukti Penyerapan Tenaga Kerja", fileTenagaKerjaBmp, setFileTenagaKerjaBmp)}
                {aspekBmp.find(a => a.id === 3)?.checked && renderDynamicBlock("2. Bukti Penambahan Investasi Baru", fileInvestasiBmp, setFileInvestasiBmp)}
                {aspekBmp.find(a => a.id === 4)?.checked && renderDynamicBlock("3. Bukti Kemitraan dan Penguatan Rantai Pasok", fileKemitraanBmp, setFileKemitraanBmp)}
                {aspekBmp.find(a => a.id === 5)?.checked && renderDynamicBlock("4. Bukti Industri Pionir atau Substitusi Impor", fileSubstitusiBmp, setFileSubstitusiBmp)}
                {aspekBmp.find(a => a.id === 6)?.checked && renderDynamicBlock("5. Bukti Penggunaan Mesin & Peralatan Produksi DN", fileMesinDnBmp, setFileMesinDnBmp)}
                {aspekBmp.find(a => a.id === 7)?.checked && renderDynamicBlock("6. Bukti Lokasi Pembuatan", fileLokasiBmp, setFileLokasiBmp)}
                {aspekBmp.find(a => a.id === 8)?.checked && renderDynamicBlock("7. Bukti Penerapan Industri 4.0", fileI40Bmp, setFileI40Bmp)}
                {aspekBmp.find(a => a.id === 9)?.checked && renderDynamicBlock("8. Bukti Pengembangan Sumber Daya Manusia Industri", fileSdmBmp, setFileSdmBmp)}
                {aspekBmp.find(a => a.id === 13)?.checked && renderDynamicBlock("9. Bukti Kepemilikan Sertifikat/Akreditasi", fileSertifikatBmp, setFileSertifikatBmp)}
                {aspekBmp.find(a => a.id === 11)?.checked && renderDynamicBlock("10. Bukti Penerapan Industri Hijau", fileHijauBmp, setFileHijauBmp)}
                {aspekBmp.find(a => a.id === 12)?.checked && renderDynamicBlock("11. Bukti Nilai Ekspor", fileEksporBmp, setFileEksporBmp)}
                {aspekBmp.find(a => a.id === 10)?.checked && renderDynamicBlock("12. Bukti Kepemilikan Produk/Merek Dalam Negeri", fileMerekDnBmp, setFileMerekDnBmp)}
                {aspekBmp.find(a => a.id === 14)?.checked && renderDynamicBlock("13. Bukti Penerapan ESG (Environmental Social Governance)", fileEsgBmp, setFileEsgBmp)}
                {aspekBmp.find(a => a.id === 15)?.checked && renderDynamicBlock("14. Bukti Penghargaan/Awards", fileAwardsBmp, setFileAwardsBmp)}
                {aspekBmp.find(a => a.id === 16)?.checked && renderDynamicBlock("15. Bukti Kepatuhan Pelaporan Data Industri pada SIINas", fileSiinasBmp, setFileSiinasBmp)}
              </>
            ) : jenisLhv === 'Kerjasama' ? (
              <>
                <div style={sectionStyle}>
                  <h4 style={sectionTitle}>1. Profil Pelaku Usaha (Kantor)</h4>
                  <div style={grid2Col}>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Nama Pelaku Usaha:</label><input type="text" value={namaPerusahaan} readOnly style={readOnlyStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Status Perusahaan:</label>
                      <select value={statusKantor} onChange={(e) => setStatusKantor(e.target.value)} style={inputStyle}><option value="PMDN">PMDN</option><option value="PMA">PMA</option></select>
                    </div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Alamat Kantor:</label><textarea rows="2" value={alamatKantor} readOnly style={readOnlyStyle}></textarea></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Telepon:</label><input type="text" value={teleponKantor} onChange={(e) => setTeleponKantor(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Fax:</label><input type="text" value={faxKantor} onChange={(e) => setFaxKantor(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Email:</label><input type="email" value={emailKantor} onChange={(e) => setEmailKantor(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Website:</label><input type="text" value={websiteKantor} onChange={(e) => setWebsiteKantor(e.target.value)} style={inputStyle} /></div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Pejabat Penghubung (PIC):</label><input type="text" value={picKantor} onChange={(e) => setPicKantor(e.target.value)} style={inputStyle} /></div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Akta Perubahan/Pendirian:</label><textarea rows="2" value={aktaKantor} onChange={(e) => setAktaKantor(e.target.value)} style={inputStyle}></textarea></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>NPWP:</label><input type="text" value={npwpKantor} onChange={(e) => setNpwpKantor(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>IUI / NIB:</label><input type="text" value={noIzin} readOnly style={readOnlyStyle} /></div>
                    <div style={{ gridColumn: '1 / -1', padding: '10px', backgroundColor: '#e3f2fd', borderRadius: '4px', marginTop: '10px' }}>
                      <label style={{ fontWeight: 'bold', fontSize: '13px' }}>Struktur Organisasi Pelaku Usaha (Gambar/PDF):</label>
                      <div style={{ display: 'flex', gap: '8px', alignItems: 'center', marginTop: '5px' }}>
                        <input type="file" accept="image/png, image/jpeg, application/pdf" onChange={(e) => updateSingleFile('struktur', setFileStruktur, e.target.files[0])} style={{ flex: 1 }} />
                        <GDriveButton mimeTypes={MIME_DOKUMEN} onFile={(f) => updateSingleFile('struktur', setFileStruktur, f)} />
                      </div>
                      <ImagePreview
                        file={fileStruktur}
                        targetWidth="16 cm"
                        customBlobs={customBlobsSingle.struktur?.blobs}
                    cropRects={customBlobsSingle.struktur?.rectMeta}
                        onOpenCrop={() => setCropModal({
                          file: fileStruktur,
                          isFormulir: false,
                          initialRects: customBlobsSingle.struktur?.rectMeta,
                          onApply: (blobs, rectMeta) => {
                            setCustomBlobsSingle((prev) => ({ ...prev, struktur: { blobs, rectMeta } }));
                            setCropModal(null);
                          }
                        })}
                      />
                    </div>
                  </div>
                </div>

                <div style={{ ...sectionStyle, borderColor: '#ff9800', backgroundColor: '#fff3e0' }}>
                  <h4 style={{ ...sectionTitle, color: '#e65100', borderColor: '#ffcc80' }}>2.a. Profil Perusahaan Industri (Kantor)</h4>
                  <div style={grid2Col}>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Nama Perusahaan Industri:</label><input type="text" value={namaPerusahaanIndustri} readOnly style={readOnlyStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Status Perusahaan:</label>
                      <select value={statusKantorIndustri} onChange={(e) => setStatusKantorIndustri(e.target.value)} style={inputStyle}><option value="PMDN">PMDN</option><option value="PMA">PMA</option></select>
                    </div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Alamat Kantor:</label><textarea rows="2" value={alamatPerusahaanIndustri} readOnly style={readOnlyStyle}></textarea></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Telepon:</label><input type="text" value={teleponKantorIndustri} onChange={(e) => setTeleponKantorIndustri(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Fax:</label><input type="text" value={faxKantorIndustri} onChange={(e) => setFaxKantorIndustri(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Email:</label><input type="email" value={emailKantorIndustri} onChange={(e) => setEmailKantorIndustri(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Website:</label><input type="text" value={websiteKantorIndustri} onChange={(e) => setWebsiteKantorIndustri(e.target.value)} style={inputStyle} /></div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Pejabat Penghubung (PIC):</label><input type="text" value={picKantorIndustri} onChange={(e) => setPicKantorIndustri(e.target.value)} style={inputStyle} /></div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Akta Perubahan/Pendirian:</label><textarea rows="2" value={aktaKantorIndustri} onChange={(e) => setAktaKantorIndustri(e.target.value)} style={inputStyle}></textarea></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>NPWP:</label><input type="text" value={npwpKantorIndustri} onChange={(e) => setNpwpKantorIndustri(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>IUI / NIB:</label><input type="text" value={noIzinPerusahaanIndustri} readOnly style={readOnlyStyle} /></div>
                  </div>
                </div>

                <div style={{ ...sectionStyle, borderColor: '#ff9800', backgroundColor: '#fff3e0' }}>
                  <h4 style={{ ...sectionTitle, color: '#e65100', borderColor: '#ffcc80' }}>2.b. Profil Perusahaan Industri (Pabrik)</h4>
                  <div style={grid2Col}>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Nama Perusahaan Industri:</label><input type="text" value={namaPerusahaanIndustri} readOnly style={readOnlyStyle} /></div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Alamat Pabrik:</label><textarea rows="2" value={alamatPabrik} readOnly style={readOnlyStyle}></textarea></div>
                  </div>
                  <div style={grid2Col}>
                    <div style={{ padding: '10px', backgroundColor: '#ffe0b2', borderRadius: '4px', marginTop: '15px' }}>
                      <label style={{ fontWeight: 'bold', fontSize: '13px', color: '#e65100' }}>Struktur Organisasi Perusahaan Industri (Gambar/PDF):</label>
                      <div style={{ display: 'flex', gap: '8px', alignItems: 'center', marginTop: '5px' }}>
                        <input type="file" accept="image/png, image/jpeg, application/pdf" onChange={(e) => updateSingleFile('strukturIndustri', setFileStrukturIndustri, e.target.files[0])} style={{ flex: 1 }} />
                        <GDriveButton mimeTypes={MIME_DOKUMEN} onFile={(f) => updateSingleFile('strukturIndustri', setFileStrukturIndustri, f)} />
                      </div>
                      <ImagePreview
                        file={fileStrukturIndustri}
                        targetWidth="16 cm"
                        customBlobs={customBlobsSingle.strukturIndustri?.blobs}
                    cropRects={customBlobsSingle.strukturIndustri?.rectMeta}
                        onOpenCrop={() => setCropModal({
                          file: fileStrukturIndustri,
                          isFormulir: false,
                          initialRects: customBlobsSingle.strukturIndustri?.rectMeta,
                          onApply: (blobs, rectMeta) => {
                            setCustomBlobsSingle((prev) => ({ ...prev, strukturIndustri: { blobs, rectMeta } }));
                            setCropModal(null);
                          }
                        })}
                      />
                    </div>
                    <div style={{ padding: '10px', backgroundColor: '#fff3e0', borderRadius: '4px', marginTop: '15px' }}>
                      <label style={{ fontWeight: 'bold', fontSize: '13px' }}>Diagram Alur Proses Produksi (Gambar/PDF):</label>
                      <div style={{ display: 'flex', gap: '8px', alignItems: 'center', marginTop: '5px' }}>
                        <input type="file" accept="image/png, image/jpeg, application/pdf" onChange={(e) => updateSingleFile('alurProduksi', setFileAlurProduksi, e.target.files[0])} style={{ flex: 1 }} />
                        <GDriveButton mimeTypes={MIME_DOKUMEN} onFile={(f) => updateSingleFile('alurProduksi', setFileAlurProduksi, f)} />
                      </div>
                      <ImagePreview
                        file={fileAlurProduksi}
                        targetWidth="7 cm"
                        customBlobs={customBlobsSingle.alurProduksi?.blobs}
                    cropRects={customBlobsSingle.alurProduksi?.rectMeta}
                        onOpenCrop={() => setCropModal({
                          file: fileAlurProduksi,
                          isFormulir: false,
                          initialRects: customBlobsSingle.alurProduksi?.rectMeta,
                          onApply: (blobs, rectMeta) => {
                            setCustomBlobsSingle((prev) => ({ ...prev, alurProduksi: { blobs, rectMeta } }));
                            setCropModal(null);
                          }
                        })}
                      />
                    </div>
                  </div>
                </div>

                {renderDynamicBlock("Bukti Kerja Sama", fileBuktiKerjasama, setFileBuktiKerjasama)}
                {renderKolomPilihan('bom', true)}
                {renderDynamicBlock("Data Rincian Kebutuhan/Gambar Teknik/BoM", fileBom, setFileBom)}
                {renderDynamicBlock("Sertifikat TKDN Komponen Utama", fileSertifikatTkdn, setFileSertifikatTkdn)}
                {renderDynamicBlock("Kartu Identitas Kewarganegaraan (KTP)", fileKtp, setFileKtp)}
                {renderDynamicBlock("Bukti Kepemilikan Pabrik / Fasilitas Produksi", fileBuktiPabrik, setFileBuktiPabrik)}
              </>
            ) : (
              <>
                <div style={sectionStyle}>
                  <h4 style={sectionTitle}>1.a. Profil Perusahaan (Kantor)</h4>
                  <div style={grid2Col}>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Nama Perusahaan:</label><input type="text" value={namaPerusahaan} readOnly style={readOnlyStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Status Perusahaan:</label>
                      <select value={statusKantor} onChange={(e) => setStatusKantor(e.target.value)} style={inputStyle}><option value="PMDN">PMDN</option><option value="PMA">PMA</option></select>
                    </div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Alamat Kantor:</label><textarea rows="2" value={alamatKantor} onChange={(e) => setAlamatKantor(e.target.value)} style={inputStyle}></textarea></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Telepon:</label><input type="text" value={teleponKantor} onChange={(e) => setTeleponKantor(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Fax:</label><input type="text" value={faxKantor} onChange={(e) => setFaxKantor(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Email:</label><input type="email" value={emailKantor} onChange={(e) => setEmailKantor(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Website:</label><input type="text" value={websiteKantor} onChange={(e) => setWebsiteKantor(e.target.value)} style={inputStyle} /></div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Narahubung (PIC):</label><input type="text" value={picKantor} onChange={(e) => setPicKantor(e.target.value)} style={inputStyle} /></div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Akta Pendirian/Perusahaan:</label><textarea rows="2" value={aktaKantor} onChange={(e) => setAktaKantor(e.target.value)} style={inputStyle}></textarea></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>NPWP:</label><input type="text" value={npwpKantor} onChange={(e) => setNpwpKantor(e.target.value)} style={inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>IUI / NIB:</label><input type="text" value={noIzin} onChange={(e) => setNoIzin(e.target.value)} style={inputStyle} /></div>
                  </div>
                </div>

                <div style={sectionStyle}>
                  <h4 style={{ ...sectionTitle, display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '10px' }}>
                    <span>1.b. Profil Perusahaan (Pabrik)</span>
                    <label style={{ fontSize: '13px', fontWeight: 'normal', color: '#1565c0', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '5px', backgroundColor: '#e3f2fd', padding: '5px 10px', borderRadius: '4px', border: '1px solid #90caf9' }}>
                      <input type="checkbox" checked={samaDenganKantor} onChange={(e) => setSamaDenganKantor(e.target.checked)} style={{ transform: 'scale(1.2)' }} />
                      <b>Data pabrik sama dengan data kantor</b>
                    </label>
                  </h4>
                  <div style={grid2Col}>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Nama Perusahaan:</label><input type="text" value={namaPerusahaan} readOnly style={readOnlyStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Status Perusahaan:</label>
                      <select value={statusPabrik} onChange={(e) => setStatusPabrik(e.target.value)} disabled={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle}><option value="PMDN">PMDN</option><option value="PMA">PMA</option></select>
                    </div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Alamat Pabrik:</label><textarea rows="2" value={alamatPabrik} onChange={(e) => setAlamatPabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle}></textarea></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Telepon:</label><input type="text" value={teleponPabrik} onChange={(e) => setTeleponPabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Fax:</label><input type="text" value={faxPabrik} onChange={(e) => setFaxPabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Email:</label><input type="email" value={emailPabrik} onChange={(e) => setEmailPabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Website:</label><input type="text" value={websitePabrik} onChange={(e) => setWebsitePabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle} /></div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Narahubung (PIC):</label><input type="text" value={picPabrik} onChange={(e) => setPicPabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle} /></div>
                    <div style={{ gridColumn: '1 / -1' }}><label style={{ fontWeight: 'bold', fontSize: '13px' }}>Akta Pendirian/Perusahaan:</label><textarea rows="2" value={aktaPabrik} onChange={(e) => setAktaPabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle}></textarea></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>NPWP:</label><input type="text" value={npwpPabrik} onChange={(e) => setNpwpPabrik(e.target.value)} readOnly={samaDenganKantor} style={samaDenganKantor ? readOnlyStyle : inputStyle} /></div>
                    <div><label style={{ fontWeight: 'bold', fontSize: '13px' }}>IUI / NIB:</label><input type="text" value={noIzin} onChange={(e) => setNoIzin(e.target.value)} style={inputStyle} /></div>
                  </div>
                </div>

                <div style={sectionStyle}>
                  <h4 style={sectionTitle}>2 &amp; 3. Berkas Struktur Organisasi &amp; Alur Produksi</h4>
                  <div style={grid2Col}>
                    <div style={{ padding: '10px', backgroundColor: '#e3f2fd', borderRadius: '4px' }}>
                      <label style={{ fontWeight: 'bold', fontSize: '13px' }}>2. Struktur Organisasi Perusahaan (Gambar/PDF):</label>
                      <div style={{ display: 'flex', gap: '8px', alignItems: 'center', marginTop: '5px' }}>
                        <input type="file" accept="image/png, image/jpeg, application/pdf" onChange={(e) => updateSingleFile('struktur', setFileStruktur, e.target.files[0])} style={{ flex: 1 }} />
                        <GDriveButton mimeTypes={MIME_DOKUMEN} onFile={(f) => updateSingleFile('struktur', setFileStruktur, f)} />
                      </div>
                      <ImagePreview
                        file={fileStruktur}
                        targetWidth="16 cm"
                        customBlobs={customBlobsSingle.struktur?.blobs}
                    cropRects={customBlobsSingle.struktur?.rectMeta}
                        onOpenCrop={() => setCropModal({
                          file: fileStruktur,
                          isFormulir: false,
                          initialRects: customBlobsSingle.struktur?.rectMeta,
                          onApply: (blobs, rectMeta) => {
                            setCustomBlobsSingle((prev) => ({ ...prev, struktur: { blobs, rectMeta } }));
                            setCropModal(null);
                          }
                        })}
                      />
                    </div>
                    <div style={{ padding: '10px', backgroundColor: '#fff3e0', borderRadius: '4px' }}>
                      <label style={{ fontWeight: 'bold', fontSize: '13px' }}>3. Diagram Alur Proses Produksi (Gambar/PDF):</label>
                      <div style={{ display: 'flex', gap: '8px', alignItems: 'center', marginTop: '5px' }}>
                        <input type="file" accept="image/png, image/jpeg, application/pdf" onChange={(e) => updateSingleFile('alurProduksi', setFileAlurProduksi, e.target.files[0])} style={{ flex: 1 }} />
                        <GDriveButton mimeTypes={MIME_DOKUMEN} onFile={(f) => updateSingleFile('alurProduksi', setFileAlurProduksi, f)} />
                      </div>
                      <ImagePreview
                        file={fileAlurProduksi}
                        targetWidth="7 cm"
                        customBlobs={customBlobsSingle.alurProduksi?.blobs}
                    cropRects={customBlobsSingle.alurProduksi?.rectMeta}
                        onOpenCrop={() => setCropModal({
                          file: fileAlurProduksi,
                          isFormulir: false,
                          initialRects: customBlobsSingle.alurProduksi?.rectMeta,
                          onApply: (blobs, rectMeta) => {
                            setCustomBlobsSingle((prev) => ({ ...prev, alurProduksi: { blobs, rectMeta } }));
                            setCropModal(null);
                          }
                        })}
                      />
                    </div>
                  </div>
                </div>

                {renderDynamicBlock("4. Bukti Kepemilikan Pabrik / Fasilitas Produksi", fileBuktiPabrik, setFileBuktiPabrik)}
                {renderKolomPilihan('bom', true)}
                {renderDynamicBlock("5. Data Rincian BoM / Gambar Teknik", fileBom, setFileBom)}
                {renderDynamicBlock("6. Sertifikat TKDN Komponen Utama", fileSertifikatTkdn, setFileSertifikatTkdn)}
                {renderDynamicBlock("7. Bukti Pembelian Komponen Utama", fileBuktiBeli, setFileBuktiBeli)}
                {renderDynamicBlock("8. Kartu Identitas Kewarganegaraan (KTP)", fileKtp, setFileKtp)}
              </>
            )}
          </div>
        )}

        {/* ========================================== */}
        {/* MENU 5: LAMPIRAN */}
        {/* ========================================== */}
        {activeTab === 5 && (
          <div>
            <h3 style={{ borderBottom: '2px solid #ddd', paddingBottom: '10px' }}>Berkas Lampiran LHV Dokumen</h3>

            <h4 style={{ backgroundColor: '#f3e5f5', padding: '10px', borderRadius: '4px', color: '#6a1b9a' }}>0. Dokumen Pengembangan / R&amp;D</h4>
            <div style={{ padding: '8px 12px', marginBottom: '10px', borderRadius: '6px', fontSize: '12px', backgroundColor: LHVLogic.rndWajib(permenperin, nilaiBrainware) ? '#e3f2fd' : '#f5f5f5', border: LHVLogic.rndWajib(permenperin, nilaiBrainware) ? '1px solid #90caf9' : 'none', color: '#455a64' }}>
              <strong>Opsional.</strong> Unggah dokumen R&amp;D hanya jika perusahaan mengklaim ada pengembangan produk
              {LHVLogic.rndWajib(permenperin, nilaiBrainware) ? ' (berlaku untuk ' + permenperin + ' dengan nilai brainware terisi)' : ''}.
              Jika tidak ada dokumen yang diunggah, bagian lampiran R&amp;D tidak dicetak di LHV.
            </div>
            {renderDynamicBlock("Dokumen Pengembangan", fileDokumenPengembangan, setFileDokumenPengembangan)}

            <h4 style={{ backgroundColor: '#e3f2fd', padding: '10px', borderRadius: '4px', color: '#0d47a1' }}>1. Legalitas Perusahaan</h4>
            {renderDynamicBlock("a. Akta Pendirian/Perubahan Terakhir", fileAktaPendirian, setFileAktaPendirian)}
            {renderDynamicBlock(jenisLhv === 'Kerjasama' ? "b. NIB RBA Pelaku Usaha" : "b. NIB RBA", fileNibRba, setFileNibRba)}
            {jenisLhv === 'Kerjasama' && renderDynamicBlock("b2. NIB RBA Perusahaan Industri", fileNibRbaIndustri, setFileNibRbaIndustri)}
            {renderDynamicBlock("c. Sertifikat Standar", fileSertifikatStandar, setFileSertifikatStandar)}
            {renderDynamicBlock("d. Surat Izin Operasional / IZIN", fileIzinUsaha, setFileIzinUsaha)}
            {renderKolomPilihan('npwp', true)}
            {renderDynamicBlock("e. NPWP Perusahaan", fileNpwpLampiran, setFileNpwpLampiran)}

            {renderDynamicBlock("f. Sertifikat Merek", fileSertifikatMerek, setFileSertifikatMerek)}
            {renderDynamicBlock("g. Sertifikat Produk", fileSertifikatProduk, setFileSertifikatProduk)}
            {renderDynamicBlock("h. NIE", fileNie, setFileNie)}
            {renderDynamicBlock("i. BPOM", fileBpom, setFileBpom)}

            <h4 style={{ backgroundColor: '#e3f2fd', padding: '10px', borderRadius: '4px', color: '#0d47a1', marginTop: '30px' }}>2. Foto Produk &amp; Lampiran Teknis</h4>
            {renderDynamicBlock("a. Foto Produk Akhir", fileFotoProduk, setFileFotoProduk)}

            {jenisLhv !== 'BMP' && (
              <div style={{ marginBottom: '15px', padding: '15px', border: '1px solid #ddd', borderRadius: '6px', backgroundColor: '#fff' }}>
                <h4 style={{ margin: '0 0 10px 0', color: '#1976d2' }}>b. Rekapitulasi Bahan Baku</h4>

                <div style={{ display: 'flex', gap: '15px', margin: '0 0 15px 0' }}>
                  <label style={{ fontWeight: 'normal', cursor: 'pointer', fontSize: '13px' }}>
                    <input type="radio" checked={modeRekapBahanBaku === 'tabel'} onChange={() => setModeRekapBahanBaku('tabel')} /> 📝 Input Tabel Dinamis
                  </label>
                  <label style={{ fontWeight: 'normal', cursor: 'pointer', fontSize: '13px' }}>
                    <input type="radio" checked={modeRekapBahanBaku === 'upload'} onChange={() => setModeRekapBahanBaku('upload')} /> 📤 Upload Dokumen (PDF/Gambar)
                  </label>
                </div>

                {modeRekapBahanBaku === 'tabel' ? (
                  <>
                    <table style={{ width: '100%', borderCollapse: 'collapse', marginBottom: '10px' }}>
                      <thead>
                        <tr style={{ backgroundColor: '#f5f5f5', textAlign: 'left' }}>
                          <th style={{ padding: '8px', border: '1px solid #ccc', width: '40px', textAlign: 'center' }}>No</th>
                          <th style={{ padding: '8px', border: '1px solid #ccc' }}>Bahan Baku</th>
                          <th style={{ padding: '8px', border: '1px solid #ccc' }}>Produsen/Pemasok</th>
                          <th style={{ padding: '8px', border: '1px solid #ccc', width: '90px' }}>Asal</th>
                          <th style={{ padding: '8px', border: '1px solid #ccc', width: '60px', textAlign: 'center' }}>Aksi</th>
                        </tr>
                      </thead>
                      <tbody>
                        {rekapBahanBaku.map((item, index) => (
                          <tr key={item.id}>
                            <td style={{ padding: '8px', border: '1px solid #ccc', textAlign: 'center' }}>{index + 1}</td>
                            <td style={{ padding: '8px', border: '1px solid #ccc' }}><input type="text" value={item.nama_bahan} onChange={(e) => updateRekap(item.id, 'nama_bahan', e.target.value)} style={{ width: '100%', padding: '5px', boxSizing: 'border-box' }} /></td>
                            <td style={{ padding: '8px', border: '1px solid #ccc' }}><input type="text" value={item.produsen} onChange={(e) => updateRekap(item.id, 'produsen', e.target.value)} style={{ width: '100%', padding: '5px', boxSizing: 'border-box' }} /></td>
                            <td style={{ padding: '8px', border: '1px solid #ccc' }}>
                              <select value={item.asal} onChange={(e) => updateRekap(item.id, 'asal', e.target.value)} style={{ padding: '5px', width: '100%' }}>
                                <option value="DN">DN</option><option value="LN">LN</option>
                              </select>
                            </td>
                            <td style={{ padding: '8px', border: '1px solid #ccc', textAlign: 'center' }}><button type="button" onClick={() => removeRekap(item.id)} style={{ color: '#c62828', backgroundColor: 'transparent', border: 'none', cursor: 'pointer', fontWeight: 'bold' }}>X</button></td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                    <button type="button" onClick={addRekap} style={{ padding: '8px 15px', backgroundColor: '#e3f2fd', color: '#1565c0', border: '1px dashed #1e88e5', borderRadius: '4px', cursor: 'pointer', width: '100%', fontWeight: 'bold' }}>+ Tambah Baris Bahan Baku</button>
                  </>
                ) : (
                  <div>
                    <p style={{ fontSize: '12px', color: '#555', marginBottom: '10px' }}>Upload dokumen rekapitulasi bahan baku yang sudah tersedia dari perusahaan (PDF akan otomatis dipangkas atau dapat di-crop manual per halaman).</p>
                    <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
                      <input type="file" accept="image/png, image/jpeg, application/pdf" onChange={(e) => updateSingleFile('rekapBahanBaku', setFileRekapBahanBaku, e.target.files[0])} style={{ flex: 1 }} />
                      <GDriveButton mimeTypes={MIME_DOKUMEN} onFile={(f) => updateSingleFile('rekapBahanBaku', setFileRekapBahanBaku, f)} />
                    </div>
                    <ImagePreview
                      file={fileRekapBahanBaku}
                      targetWidth="Lebar penuh tabel (16,5 cm)"
                      customBlobs={customBlobsSingle.rekapBahanBaku?.blobs}
                    cropRects={customBlobsSingle.rekapBahanBaku?.rectMeta}
                      onOpenCrop={() => setCropModal({
                        file: fileRekapBahanBaku,
                        isFormulir: true,
                        initialRects: customBlobsSingle.rekapBahanBaku?.rectMeta,
                        onApply: (blobs, rectMeta) => {
                          setCustomBlobsSingle((prev) => ({ ...prev, rekapBahanBaku: { blobs, rectMeta } }));
                          setCropModal(null);
                        }
                      })}
                    />
                  </div>
                )}
              </div>
            )}

            {jenisLhv !== 'BMP' && renderDynamicBlock("c. Foto Bahan Baku", fileFotoBahanBaku, setFileFotoBahanBaku)}
            {jenisLhv !== 'BMP' && (
              <>
                <ReuseButton label='Gunakan file yang sama dari "Bukti Pembelian Komponen Utama" (kalau dokumennya sama)' onClick={() => salinDariDaftar(fileBuktiBeli, setFileInvoiceBahanBaku, 'Invoice Pembelian Bahan Baku')} />
                {renderDynamicBlock("d. Invoice Pembelian Bahan Baku", fileInvoiceBahanBaku, setFileInvoiceBahanBaku)}
              </>
            )}
            {jenisLhv !== 'BMP' && (
              <>
                <ReuseButton label='Gunakan file yang sama dari "Diagram Alur Proses Produksi" (Dokumen Pendukung)' onClick={() => salinFileTunggal(fileAlurProduksi, 'alurProduksi', setFileAlurProsesLampiran, 'Alur Proses Produksi')} />
                {renderKolomPilihan('alur', false)}
                {renderDynamicBlock("e. Alur Proses Produksi Pabrik", fileAlurProsesLampiran, setFileAlurProsesLampiran)}
              </>
            )}

            <h4 style={{ backgroundColor: '#e3f2fd', padding: '10px', borderRadius: '4px', color: '#0d47a1', marginTop: '30px' }}>3. Fasilitas Produksi (Pabrik)</h4>
            {renderDynamicBlock("a. Foto Lingkungan Pabrik / Fasilitas Produksi", fileFotoLingkungan, setFileFotoLingkungan)}
            {renderDynamicBlock("b. Foto Alat Kerja / Mesin Peralatan Produksi", fileFotoMesin, setFileFotoMesin)}

            {jenisLhv !== 'BMP' && (
              <>
                {renderDynamicBlock("c. Daftar Gaji Tenaga Kerja dan Kewarganegaraan", fileDaftarGaji, setFileDaftarGaji)}
                <ReuseButton label='Gunakan file yang sama dari "Kartu Identitas Kewarganegaraan (KTP)" yang sudah diupload' onClick={() => salinDariDaftar(fileKtp, setFileSampelKtp, 'KTP Karyawan')} />
                {renderDynamicBlock("d. Sampel Dokumen Identitas Tenaga Kerja (KTP)", fileSampelKtp, setFileSampelKtp)}
                <ReuseButton label='Gunakan file yang sama dari "Struktur Organisasi" yang sudah diupload' onClick={() => salinFileTunggal(fileStruktur, 'struktur', setFileStrukturPabrik, 'Struktur Pabrik')} />
                {renderDynamicBlock("e. Struktur Organisasi Pabrik", fileStrukturPabrik, setFileStrukturPabrik)}
                {renderDynamicBlock("f. Daftar Penyusutan Alat Mesin", fileDaftarPenyusutan, setFileDaftarPenyusutan)}
                {renderDynamicBlock("g. Bukti Pembayaran Token/Listrik", fileBuktiListrik, setFileBuktiListrik)}
                {renderDynamicBlock("h. Akta Sewa / Kepemilikan Tempat", fileAktaSewa, setFileAktaSewa)}
              </>
            )}

            <h4 style={{ backgroundColor: '#e3f2fd', padding: '10px', borderRadius: '4px', color: '#0d47a1', marginTop: '30px' }}>4. Dokumen Kunjungan Verifikasi Lapangan</h4>
            {renderDynamicBlock("Foto Kunjungan On-Site (Geotagging)", fileGeotagging, setFileGeotagging)}
          </div>
        )}

        {/* NAVIGASI TOMBOL FOOTER */}
        <style>{`
          .lhv-foot{margin-top:40px;border-top:2px solid #eee;padding-top:18px;display:flex;flex-direction:column;gap:14px}
          .lhv-foot-tools{display:flex;flex-wrap:wrap;align-items:center;gap:8px}
          .lhv-foot-tools .sp{flex:1 1 auto}
          .lhv-foot-nav{display:flex;align-items:center;justify-content:space-between;gap:12px}
          .lhv-btn{display:inline-flex;align-items:center;justify-content:center;gap:7px;height:40px;padding:0 16px;border-radius:8px;border:1px solid transparent;font-size:14px;font-weight:600;line-height:1;cursor:pointer;white-space:nowrap;transition:background-color .15s,box-shadow .15s,transform .05s}
          .lhv-btn:hover:not(:disabled){box-shadow:0 2px 6px rgba(0,0,0,.15)}
          .lhv-btn:active:not(:disabled){transform:translateY(1px)}
          .lhv-btn:disabled{opacity:.45;cursor:not-allowed}
          .lhv-btn-ghost{background:#fff;color:#37474f;border-color:#cfd8dc}
          .lhv-btn-ghost:hover:not(:disabled){background:#f5f7f8}
          .lhv-btn-tool{background:#eef2fb;color:#283593;border-color:#c5cae9}
          .lhv-btn-tool:hover:not(:disabled){background:#e3e9f8}
          .lhv-btn-live{background:#e8f5f3;color:#00695c;border-color:#a7d7d0}
          .lhv-btn-live.on{background:#00897b;color:#fff;border-color:#00897b}
          .lhv-btn-danger{background:transparent;color:#c62828;border-color:#ef9a9a;font-weight:500}
          .lhv-btn-danger:hover:not(:disabled){background:#ffebee}
          .lhv-btn-primary{background:#1976d2;color:#fff}
          .lhv-btn-primary:hover:not(:disabled){background:#1565c0}
          .lhv-btn-go{background:#2e7d32;color:#fff;height:46px;padding:0 26px;font-size:15px}
          .lhv-btn-go:hover:not(:disabled){background:#27692b}
          @media (max-width:640px){.lhv-foot-tools .lhv-btn{flex:1 1 calc(50% - 8px)}.lhv-foot-tools .sp{display:none}.lhv-foot-nav{flex-direction:column-reverse;align-items:stretch}.lhv-foot-nav .lhv-btn{width:100%}}
        `}</style>
        <div className="lhv-foot">
          <div className="lhv-foot-tools">
            <button type="button" className="lhv-btn lhv-btn-tool" onClick={handlePreview} title="Susun LHV lalu tampilkan layar penuh sebelum diunduh">
              <span>👁️</span> Pratinjau LHV
            </button>
            <button type="button" className={'lhv-btn lhv-btn-live' + (liveOn ? ' on' : '')} onClick={() => setLiveOn(!liveOn)} title="Tampilkan LHV di samping formulir dan perbarui otomatis saat Anda mengisi">
              <span>🖥️</span> {liveOn ? 'Pratinjau Langsung: Aktif' : 'Pratinjau Langsung'}
            </button>
            <span className="sp" />
            <button type="button" className="lhv-btn lhv-btn-danger" onClick={hapusDraft} title="Menghapus seluruh isian dan draft tersimpan">
              <span>🗑️</span> Mulai Laporan Baru
            </button>
          </div>

          <div className="lhv-foot-nav">
            <button
              type="button"
              className="lhv-btn lhv-btn-ghost"
              onClick={() => { saveDraft(); setActiveTab(prev => prev > 1 ? prev - 1 : prev); }}
              disabled={activeTab === 1}
            >
              &laquo; Sebelumnya
            </button>

            {activeTab < 5 ? (
              <button
                type="button"
                className="lhv-btn lhv-btn-primary"
                onClick={() => { saveDraft(); setActiveTab(activeTab + 1); }}
              >
                Selanjutnya &raquo;
              </button>
            ) : (
              <button type="submit" className="lhv-btn lhv-btn-go">
                <span>💾</span> Simpan &amp; Generate Word LHV
              </button>
            )}
          </div>
        </div>
      </form>

      {liveOn && (
        <LhvLivePane
          build={{ make: () => buildPreviewDoc(() => {}), signatureOf: () => buildFullState() }}
          kekurangan={daftarKekurangan()}
          peringatan={peringatanLampiran()}
          onClose={() => setLiveOn(false)}
        />
      )}

      {previewData && (
        <LhvPreviewModal
          data={previewData}
          onClose={() => setPreviewData(null)}
          onDownload={() => LHVLogic.downloadBlob(previewData.blob, previewData.filename)}
        />
      )}

      {/* MODAL PRATINJAU & CROP PDF */}
      {cropModal && (
        <PdfCropModal
          file={cropModal.file}
          isFormulir={cropModal.isFormulir}
          initialRects={cropModal.initialRects}
          onSave={cropModal.onApply}
          onClose={() => setCropModal(null)}
        />
      )}
    </div>
  );
}
