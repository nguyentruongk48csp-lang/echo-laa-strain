'use strict';
// Builds the one-record PDF on the device. Nothing is sent anywhere.
(() => {
  const base = new URL('.', document.currentScript.src).href;
  let ready = null;
  function script(src) {
    return new Promise((ok, no) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => no(new Error('Không tải được bộ tạo PDF. Kiểm tra mạng rồi thử lại.')); document.head.append(s); });
  }
  async function font(name) {
    const r = await fetch(base + name); if (!r.ok) throw new Error('Không tải được phông chữ PDF. Kiểm tra mạng rồi thử lại.');
    const b = new Uint8Array(await r.arrayBuffer()); let s = '';
    for (let i = 0; i < b.length; i += 8192) s += String.fromCharCode.apply(null, b.subarray(i, i + 8192));
    return btoa(s);
  }
  function load() {
    return ready ??= Promise.all([window.jspdf ? null : script(base + 'jspdf.umd.min.js'), font('BeVietnamPro-Regular.ttf'), font('BeVietnamPro-Bold.ttf')])
      .then(([, r, b]) => ({ r, b })).catch(e => { ready = null; throw e; });
  }
  const clean = s => String(s ?? '').normalize('NFC').replace(/′/g, '’');

  // d: { code, date, saved, sections: [{ title, rows: [[label, value]] }], notes, outcome: [[label, value, positive]] }
  async function make(d) {
    const f = await load(), { jsPDF } = window.jspdf;
    const doc = new jsPDF({ unit: 'mm', format: 'a4', compress: true });
    doc.addFileToVFS('r.ttf', f.r); doc.addFont('r.ttf', 'BVP', 'normal');
    doc.addFileToVFS('b.ttf', f.b); doc.addFont('b.ttf', 'BVP', 'bold');
    doc.setProperties({ title: 'Phiếu ' + d.code + ' - Nghiên cứu sức căng tiểu nhĩ trái', subject: d.code });
    const L = 15, W = 180, BOTTOM = 280, GAP = 8, CW = (W - GAP) / 2, LH = 4.3;
    const INK = [19, 42, 47], MUT = [79, 106, 112], ACC = [6, 105, 95], POS = [184, 18, 79], LINE = [211, 225, 223];
    let y = 18;
    const set = (size, bold, col) => { doc.setFont('BVP', bold ? 'bold' : 'normal'); doc.setFontSize(size); doc.setTextColor(...col); };
    const room = h => { if (y + h > BOTTOM) { doc.addPage(); y = 18; } };

    set(15, true, INK); doc.text('Nghiên cứu sức căng tiểu nhĩ trái', L, y);
    set(9.5, false, MUT); doc.text('Phiếu thu thập số liệu · Echo Checklist', L, y + 5.5);
    y += 9; doc.setDrawColor(...ACC); doc.setLineWidth(0.6); doc.line(L, y, L + W, y); y += 7;

    const measure = ([label, value]) => {
      set(9, false, INK); const lw = Math.min(doc.getTextWidth(clean(label)) + 3, CW * 0.6), a = doc.splitTextToSize(clean(label), lw - 0.5);
      set(9, true, INK); const b = doc.splitTextToSize(clean(value) || '—', CW - lw);
      return { a, b, h: Math.max(a.length, b.length) * LH + 1.7 };
    };
    for (const s of d.sections) {
      const cells = s.rows.map(measure), rows = [];
      for (let i = 0; i < cells.length; i += 2) rows.push(cells.slice(i, i + 2));
      const hs = rows.map(r => Math.max(...r.map(c => c.h)));
      room(6 + hs.reduce((a, b) => a + b, 0)); // keep a section on one page
      set(10.5, true, ACC); doc.text(clean(s.title), L, y); y += 5.6;
      rows.forEach((r, i) => {
        room(hs[i]);
        r.forEach((c, j) => {
          const x = L + j * (CW + GAP);
          set(9, false, MUT); doc.text(c.a, x, y);
          const none = c.b.length === 1 && c.b[0] === '—';
          set(9, !none, none ? MUT : INK); doc.text(c.b, x + CW, y, { align: 'right' });
          doc.setDrawColor(...LINE); doc.setLineWidth(0.15); doc.line(x, y + hs[i] - LH + 0.5, x + CW, y + hs[i] - LH + 0.5);
        });
        y += hs[i];
      });
      y += 3.6;
    }
    if (d.notes) {
      set(9, false, INK); const lines = doc.splitTextToSize(clean(d.notes), W);
      room(6 + LH * Math.min(lines.length, 3));
      set(10.5, true, ACC); doc.text('Ghi chú', L, y); y += 5.6;
      for (const t of lines) { room(LH); set(9, false, INK); doc.text(t, L, y); y += LH; }
      y += 3.6;
    }
    room(18);
    set(10.5, true, ACC); doc.text('Phân nhóm kết cục nghiên cứu', L, y); y += 5.6;
    d.outcome.forEach(([label, value, pos], i) => {
      const x = L + i * (CW + GAP);
      set(9, false, MUT); doc.text(label, x, y); set(9, true, pos ? POS : INK); doc.text(clean(value), x + CW, y, { align: 'right' });
    });
    y += 5; set(8, false, MUT); doc.text('LAA-TM dương tính khi có SEC độ 3–4 hoặc huyết khối.', L, y);

    const n = doc.getNumberOfPages();
    for (let i = 1; i <= n; i++) {
      doc.setPage(i); set(8, false, MUT);
      doc.text('Mã bệnh nhân: ' + d.code + ' · ' + d.saved, L, 289); doc.text(i + '/' + n, L + W, 289, { align: 'right' });
    }
    return doc.output('blob');
  }
  window.EchoPdf = { load, make };
})();
