/* Nút tải riêng từng đề (Word, PDF) ở trang cuối mỗi đề và mỗi đáp án trong sách lật.
   Gắn sau đoạn mã chính của sách:
   <script src="tai-tung-de.js" data-ma="t9ck" data-ten="Toan 9 cuoi HKII"></script>
   - PDF: ghép ngay trên máy người xem từ chính ảnh các trang của đề (khổ A4).
   - Word: lấy đúng đoạn của đề đó trong gói word-<mã>-<k>.bin theo mục lục word-<mã>.json. */
(() => {
  const the = document.currentScript, MA = the.dataset.ma, TEN = the.dataset.ten;
  const WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

  const css = document.createElement('style');
  css.textContent = `
/* chừa một dải riêng dưới trang cuối để nút không che chữ */
.page:has(>.tai-de) .scan{height:calc(100% - 36px)}
.tai-de{position:absolute;left:50%;bottom:5px;transform:translateX(-50%);z-index:4;display:flex;gap:5px;align-items:center;white-space:nowrap;font:700 12px "Segoe UI",Arial,sans-serif;background:rgba(255,255,255,.96);border:1.5px solid #c9ced8;border-radius:20px;padding:3px 8px;box-shadow:0 2px 8px rgba(0,0,0,.18)}
.tai-de span{color:#444;font-weight:600}
.tai-de button{border:0;border-radius:12px;padding:4px 9px;cursor:pointer;color:#fff;font:700 12px "Segoe UI",Arial,sans-serif;background:#1d5fbf}
.tai-de button.pdf{background:#b3261e}
.tai-de button[disabled]{opacity:.55;cursor:wait}
#modal .tai-de{position:static;transform:none;width:max-content;max-width:100%;flex-wrap:wrap;justify-content:center;margin:12px auto 30px;font-size:15px;white-space:normal;padding:8px 12px}
#modal .tai-de button{position:static;font-size:15px;padding:9px 14px}
@media print{.tai-de{display:none}}`;
  document.head.appendChild(css);

  const nut = (loai, kieu, i, chu) =>
    `<button type="button" class="${kieu}" data-tai="${loai}:${kieu}:${i}">${chu}</button>`;
  const khung = p => `<div class="tai-de"><span>⬇ Đề ${p.de + 1}:</span>` +
    nut('de', 'word', p.de, 'Đề Word') + nut('de', 'pdf', p.de, 'Đề PDF') + '</div>';

  // Sách gọi noi(trang) cả khi dựng trang lẫn khi phóng to, nên chỉ cần bọc hàm này.
  const noiCu = noi;
  noi = p => {
    let h = noiCu(p);
    if (p && p.k === 'de' && p.j === DE[p.de].length - 1) h += khung(p);
    return h;
  };

  const tenTep = (loai, i, duoi) =>
    `${loai === 'de' ? 'De so' : 'Dap an de so'} ${String(i + 1).padStart(2, '0')} - ${TEN}.${duoi}`;

  function luu(blob, ten) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = ten;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  }

  let mucLuc;
  const goi = {};
  async function taiWord(loai, i) {
    // Sách đề tuyển sinh 10 đã có sẵn Word từng đề (10 đề một tệp, dạng base64).
    if (MA === 'ts10') {
      const r = await fetch(`ts10-w${loai === 'de' ? 'd' : 'a'}${Math.floor(i / 10)}.json`);
      if (!r.ok) throw 0;
      const b = atob((await r.json())[i % 10]);
      return luu(new Blob([Uint8Array.from(b, c => c.charCodeAt(0))], { type: WORD }), tenTep(loai, i, 'docx'));
    }
    mucLuc ??= fetch(`word-${MA}.json`).then(r => { if (!r.ok) throw 0; return r.json(); })
      .catch(e => { mucLuc = null; throw e; });
    const [k, dau, dai] = (await mucLuc)[loai][i];
    const url = `word-${MA}-${k}.bin`;
    let buf = goi[url];
    if (!buf) {
      const r = await fetch(url, { headers: { Range: `bytes=${dau}-${dau + dai - 1}` } });
      if (!r.ok) throw 0;
      buf = await r.arrayBuffer();
      // Máy chủ bỏ qua Range thì trả cả gói: giữ lại để lần sau khỏi tải nữa.
      if (r.status !== 206) goi[url] = buf;
    }
    if (buf.byteLength !== dai) buf = buf.slice(dau, dau + dai);
    if (buf.byteLength !== dai) throw 0;
    luu(new Blob([buf], { type: WORD }), tenTep(loai, i, 'docx'));
  }

  // Ảnh trang: sách để dạng "tai:…" rồi nạp dần bằng napAnh().
  function layAnh(src) {
    return new Promise((xong, loi) => {
      const img = new Image();
      const hen = setTimeout(loi, 60000);
      img.onload = () => { clearTimeout(hen); xong(img); };
      img.onerror = () => { clearTimeout(hen); loi(); };
      img.setAttribute('src', src);
      if (src.startsWith('tai:')) napAnh(img);
    });
  }

  async function sangJpeg(img) {
    const c = document.createElement('canvas');
    c.width = img.naturalWidth; c.height = img.naturalHeight;
    const g = c.getContext('2d');
    g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0);
    const b = await new Promise(x => c.toBlob(x, 'image/jpeg', 0.92));
    return { w: c.width, h: c.height, byte: new Uint8Array(await b.arrayBuffer()) };
  }

  // Tệp PDF tối giản: mỗi trang A4 chứa một ảnh JPEG, giữ đúng tỉ lệ.
  function ghepPdf(anh) {
    const A4W = 595.28, A4H = 841.89;
    const ma = s => new TextEncoder().encode(s);
    const phan = [], vitri = [];
    let dai = 0;
    const them = x => { const b = typeof x === 'string' ? ma(x) : x; phan.push(b); dai += b.length; };
    const doiTuong = (so, ...noidung) => { vitri[so] = dai; them(`${so} 0 obj\n`); noidung.forEach(them); them('\nendobj\n'); };
    them('%PDF-1.4\n');
    const n = anh.length;
    doiTuong(1, '<< /Type /Catalog /Pages 2 0 R >>');
    doiTuong(2, `<< /Type /Pages /Count ${n} /Kids [${anh.map((_, i) => `${3 + i * 3} 0 R`).join(' ')}] >>`);
    anh.forEach((a, i) => {
      const t = 3 + i * 3, ti = Math.min(A4W / a.w, A4H / a.h), w = a.w * ti, h = a.h * ti;
      const ve = `q ${w.toFixed(2)} 0 0 ${h.toFixed(2)} ${((A4W - w) / 2).toFixed(2)} ${((A4H - h) / 2).toFixed(2)} cm /A Do Q`;
      doiTuong(t, `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${A4W} ${A4H}] /Resources << /XObject << /A ${t + 2} 0 R >> >> /Contents ${t + 1} 0 R >>`);
      doiTuong(t + 1, `<< /Length ${ve.length} >>\nstream\n${ve}\nendstream`);
      doiTuong(t + 2, `<< /Type /XObject /Subtype /Image /Width ${a.w} /Height ${a.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${a.byte.length} >>\nstream\n`, a.byte, '\nendstream');
    });
    const goc = dai, tong = 3 + n * 3;
    them(`xref\n0 ${tong}\n0000000000 65535 f \n`);
    for (let so = 1; so < tong; so++) them(String(vitri[so]).padStart(10, '0') + ' 00000 n \n');
    them(`trailer\n<< /Size ${tong} /Root 1 0 R >>\nstartxref\n${goc}\n%%EOF\n`);
    return new Blob(phan, { type: 'application/pdf' });
  }

  async function taiPdf(loai, i) {
    const anh = [];
    for (const src of (loai === 'de' ? DE : DA)[i]) anh.push(await sangJpeg(await layAnh(src)));
    luu(ghepPdf(anh), tenTep(loai, i, 'pdf'));
  }

  // Bắt ở pha "capture" để bấm nút không làm lật trang hay đóng khung phóng to.
  addEventListener('click', async e => {
    const b = e.target.closest && e.target.closest('[data-tai]');
    if (!b) return;
    e.stopPropagation(); e.preventDefault();
    if (b.disabled) return;
    const [loai, kieu, i] = b.dataset.tai.split(':'), chu = b.textContent;
    b.disabled = true; b.textContent = 'Đang tạo…';
    try { await (kieu === 'word' ? taiWord : taiPdf)(loai, +i); b.textContent = '✓ Đã tải'; }
    catch (_) { b.textContent = 'Lỗi, bấm lại'; }
    setTimeout(() => { b.textContent = chu; b.disabled = false; }, 2000);
  }, true);

  render();
})();
