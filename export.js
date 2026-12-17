/* Sổ hiện trường – xuất biên bản PDF (chữ chọn được) và Word (.docx). Chạy hoàn toàn trên máy. */
(() => {
  const W = window;
  const $ = s => document.querySelector(s);
  const ROMAN = ['', 'I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII'];

  function loadScript(src) {
    return new Promise((ok, no) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => no(new Error('Không nạp được ' + src)); document.head.appendChild(s); });
  }
  let pdfmakeP = null, docxP = null;
  const pdfmakeLib = () => pdfmakeP || (pdfmakeP = loadScript('./lib/pdfmake.min.js').then(() => {
    const abs = p => new URL(p, location.href).href;
    W.pdfMake.fonts = {Tinos: {normal: abs('fonts/Tinos-Regular.ttf'), bold: abs('fonts/Tinos-Bold.ttf'), italics: abs('fonts/Tinos-Italic.ttf'), bolditalics: abs('fonts/Tinos-BoldItalic.ttf')}};
    return W.pdfMake;
  }).catch(e => { pdfmakeP = null; throw e; }));
  const docxLib = () => docxP || (docxP = loadScript('./lib/docx.umd.js').then(() => W.docx).catch(e => { docxP = null; throw e; }));

  /* ---------- gom nội dung biên bản ---------- */
  async function jpeg(c, q = .82) {
    const b = await new Promise((ok, no) => c.toBlob(x => x ? ok(x) : no(new Error('Không tạo được hình')), 'image/jpeg', q));
    const bytes = new Uint8Array(await b.arrayBuffer());
    let bin = ''; for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return {bytes, url: 'data:image/jpeg;base64,' + btoa(bin), w: c.width, h: c.height};
  }
  async function model() {
    const X = W.__shtCtx; const f = $('#rForm'); const fv = n => f.elements[n].value;
    const p = X.proj(); const items = X.repSel();
    const opt = {grp: fv('grp'), ov: f.elements.ov.checked, crop: f.elements.crop.checked, ph: f.elements.ph.checked};
    const dt = fv('date') || X.today(); const [yy, mm, dd] = dt.split('-');
    const pids = [...new Set(items.map(o => o.planId))];
    const us = [...new Set(items.map(o => o.unit || 'Chưa giao'))];
    const M = {
      owner: p.owner || '', title: fv('title') || 'BIÊN BẢN KIỂM TRA HIỆN TRƯỜNG', no: fv('no'), loc: fv('loc'), projName: p.name || '',
      dateLine: `${fv('loc') ? fv('loc') + ', ' : ''}ngày ${dd} tháng ${mm} năm ${yy}`, dateText: X.fmtD(dt),
      scope: 'Phạm vi: ' + (fv('plan') ? X.planName(fv('plan')) : pids.length + ' bản vẽ') + (fv('unit') ? '; đơn vị ' + fv('unit') : '') + '; ' + items.length + ' tồn tại.',
      att: fv('att').split('\n').map(s => s.trim()).filter(Boolean), concl: fv('concl') || '',
      sig: [['ĐẠI DIỆN CHỦ ĐẦU TƯ', p.owner], ['ĐẠI DIỆN TƯ VẤN GIÁM SÁT', p.supervisor], ['ĐẠI DIỆN NHÀ THẦU THI CÔNG', p.contractor]],
      res: !!(f.elements.res && f.elements.res.checked), resDate: f.elements.resDate ? X.fmtD(f.elements.resDate.value) : '', resText: f.elements.resText ? f.elements.resText.value.trim() : '',
      stat: (() => { const n = k => items.filter(o => (o.status || 'new') === k).length; return {all: items.length, check: n('check'), closed: n('closed'), doing: n('doing'), nw: n('new')}; })(),
      head: ['Đơn vị phụ trách', 'Tổng', ...X.ST.map(s => s.t), 'Quá hạn'], rows: [], plans: [], groups: [], empty: !items.length, miss: 0
    };
    for (const u of us) { const a = items.filter(o => (o.unit || 'Chưa giao') === u); M.rows.push([u, a.length, ...X.ST.map(s => a.filter(o => (o.status || 'new') === s.k).length), a.filter(X.overdue).length]); }
    M.rows.push(['Cộng', items.length, ...X.ST.map(s => items.filter(o => (o.status || 'new') === s.k).length), items.filter(X.overdue).length]);
    const img = async id => { if (!id) return null; const r = await X.getImg(id); if (!r) M.miss++; return r; };
    if (opt.ov && items.length) for (const pid of pids) {
      const pl = X.S.plans.find(q => q.id === pid); if (!pl) continue;
      X.busy('Đang vẽ sơ đồ ' + (pl.name || '') + '…');
      const im = await img(pl.assetId); if (!im) continue;
      const pw = +pl.w || 1000, ph = +pl.h || 700, k = Math.min(1, 2000 / Math.max(pw, ph));
      const c = X.mk(Math.round(pw * k), Math.round(ph * k)), x = c.getContext('2d');
      x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.drawImage(im, 0, 0, c.width, c.height);
      const r = Math.max(14, Math.round(c.width / 70));
      for (const o of items.filter(q => q.planId === pid)) X.drawPin(x, (+o.x || 0) * c.width, (+o.y || 0) * c.height, +o.no || 0, X.stc(o.status), r);
      M.plans.push({name: pl.name || '', img: await jpeg(c)});
      c.width = c.height = 1;
    }
    const groups = [];
    if (opt.grp === 'unit') for (const u of us) groups.push([u, items.filter(o => (o.unit || 'Chưa giao') === u)]);
    else if (opt.grp === 'plan') for (const pid of pids) groups.push(['Bản vẽ: ' + X.planName(pid), items.filter(o => o.planId === pid)]);
    else groups.push(['', items]);
    let done = 0;
    for (const [name, list] of groups) {
      const g = {name: name ? name + ' (' + list.length + ')' : '', items: []};
      for (const o of list) {
        X.busy(`Đang chuẩn bị mục ${++done}/${items.length}…`);
        const pl = X.S.plans.find(q => q.id === o.planId);
        const it = {
          head: '#' + (+o.no || 0) + '. ' + (o.title || ''),
          meta: ['Hạng mục: ' + (o.cat || '—') + ' · Bản vẽ: ' + (pl ? pl.name : '—'),
            'Đơn vị phụ trách: ' + (o.unit || 'Chưa giao') + ' · Mức độ: ' + X.prt(o.prio),
            'Hạn xử lý: ' + (X.fmtD(o.due) || 'chưa đặt') + (X.overdue(o) ? ' (quá hạn)' : '') + ' · Trạng thái: ' + X.stt(o.status)],
          desc: o.desc || '', note: '', crop: null, photos: [], color: X.stc(o.status),
          no: +o.no || 0, title: o.title || '', due: X.fmtD(o.due) || '', late: X.overdue(o), done: X.fmtD(o.done) || '', st: X.stt(o.status),
          meta2: [(o.cat || '') && 'Hạng mục: ' + o.cat, pl ? 'Bản vẽ: ' + pl.name : '', 'Phụ trách: ' + (o.unit || 'Chưa giao'), 'Mức độ: ' + X.prt(o.prio), 'Trạng thái: ' + X.stt(o.status)].filter(Boolean).join(' · ')
        };
        const cs = Array.isArray(o.comments) ? o.comments : [];
        if (cs.length) it.note = 'Trao đổi gần nhất (' + X.fmtT(cs[cs.length - 1].at) + '): ' + cs[cs.length - 1].text;
        if (opt.crop && pl) {
          const im = await img(pl.assetId);
          if (im) {
            const pw = +pl.w || 1000, ph = +pl.h || 700, side = Math.max(240, Math.max(pw, ph) * .13), sw0 = side * 4 / 3;
            let sx = (+o.x || 0) * pw - sw0 / 2, sy = (+o.y || 0) * ph - side / 2;
            sx = Math.max(0, Math.min(pw - sw0, sx)); sy = Math.max(0, Math.min(ph - side, sy));
            const sW = Math.min(sw0, pw), sH = Math.min(side, ph), CS = 480, k2 = CS / Math.max(sW, sH);
            const c = X.mk(Math.round(sW * k2), Math.round(sH * k2)), x = c.getContext('2d');
            x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height);
            x.drawImage(im, sx, sy, sW, sH, 0, 0, c.width, c.height);
            X.drawPin(x, ((+o.x || 0) * pw - sx) * k2, ((+o.y || 0) * ph - sy) * k2, +o.no || 0, X.stc(o.status), 26);
            it.crop = await jpeg(c); c.width = c.height = 1;
          }
        }
        if (opt.ph) for (const ph of (Array.isArray(o.photos) ? o.photos : []).slice(0, 2)) {
          const im = await img(ph.id); if (!im) continue;
          const c = X.mk(800, 600), x = c.getContext('2d'); X.coverDraw(x, im, 0, 0, 800, 600);
          it.photos.push(await jpeg(c, .8)); c.width = c.height = 1;
        }
        g.items.push(it);
      }
      M.groups.push(g);
    }
    return M;
  }

  /* ---------- PDF ---------- */
  async function toPdf(M) {
    const pm = await pdfmakeLib();
    const CW = 595.28 - 85 - 57; // vùng chữ: lề trái 3 cm, lề phải 2 cm
    const content = [];
    let pend = null; // tiêu đề chờ gắn với khối đi sau, để không bị bỏ trơ ở cuối trang
    const put = n => { if (pend) { content.push({stack: [pend, n], unbreakable: true}); pend = null; } else content.push(n); };
    const h = t => { if (pend) content.push(pend); pend = {text: t, bold: true, fontSize: 13, margin: [0, 12, 0, 6], headlineLevel: 1}; };
    content.push({columns: [
      {width: '42%', stack: [{text: (M.owner || 'CHỦ ĐẦU TƯ').toUpperCase(), bold: true, fontSize: 12, alignment: 'center'}]},
      {width: '58%', stack: [{text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', bold: true, fontSize: 12, alignment: 'center'}, {text: 'Độc lập – Tự do – Hạnh phúc', bold: true, fontSize: 13, alignment: 'center', decoration: 'underline'}]}
    ], columnGap: 8});
    content.push({text: M.dateLine, italics: true, alignment: 'right', margin: [0, 10, 0, 14]});
    content.push({text: M.title, bold: true, fontSize: 15, alignment: 'center'});
    if (M.no) content.push({text: 'Số: ' + M.no, alignment: 'center'});
    content.push({text: [{text: 'Dự án: ', bold: true}, {text: M.projName, bold: true}], margin: [0, 10, 0, 0]});
    if (M.loc) content.push('Địa điểm: ' + M.loc);
    content.push('Thời gian kiểm tra: ngày ' + M.dateText);
    content.push(M.scope);
    h('I. THÀNH PHẦN THAM DỰ');
    for (const t of M.att) put({text: '– ' + t});
    h('II. TỔNG HỢP TÌNH HÌNH XỬ LÝ');
    const hd = M.head.map(t => ({text: t, bold: true, fontSize: 10.5, alignment: 'center', fillColor: '#ececE8'}));
    put({table: {headerRows: 1, widths: ['*', ...M.head.slice(1).map(() => 44)], body: [hd, ...M.rows.map((r, i) => r.map((c, j) => ({text: String(c), bold: i === M.rows.length - 1, alignment: j ? 'center' : 'left', fontSize: 11.5})))]}, layout: {hLineColor: '#444', vLineColor: '#444'}});
    let sec = 3;
    if (M.plans.length) {
      h(ROMAN[sec++] + '. SƠ ĐỒ VỊ TRÍ CÁC TỒN TẠI');
      for (const pl of M.plans) {
        const k = Math.min(CW / pl.img.w, 560 / pl.img.h);
        put({stack: [{text: 'Bản vẽ: ' + pl.name, italics: true, margin: [0, 4, 0, 4]}, {image: pl.img.url, width: pl.img.w * k, alignment: 'center'}], unbreakable: true, margin: [0, 0, 0, 8]});
      }
    }
    h(ROMAN[sec++] + '. DANH MỤC TỒN TẠI VÀ YÊU CẦU XỬ LÝ');
    if (M.empty) put({text: 'Không có tồn tại nào trong phạm vi đã chọn.', italics: true});
    else {
      const IW = 150, DW = 62, hcell = t => ({text: t, bold: true, fontSize: 11, alignment: 'center', fillColor: '#ececE8'});
      const head = [hcell('Hình ảnh'), hcell('Mô tả tồn tại, yêu cầu xử lý'), hcell('Thời hạn xử lý'), hcell('Ngày xử lý')];
      if (pend) { content.push(pend); pend = null; }
      for (const g of M.groups) {
        const body = [head];
        if (g.name) body.push([{text: g.name, colSpan: 4, bold: true, fontSize: 11.5, fillColor: '#f6f6f3'}, {}, {}, {}]);
        for (const it of g.items) {
          const ims = [];
          if (it.crop) ims.push({image: it.crop.url, width: IW, margin: [0, 0, 0, 4]});
          if (it.photos.length) ims.push({columns: it.photos.map(ph => ({image: ph.url, width: (IW - 4) / 2})), columnGap: 4});
          const txt = [{text: '#' + it.no + '. ' + it.title, bold: true}];
          if (it.desc) txt.push({text: it.desc, margin: [0, 3, 0, 0]});
          txt.push({text: it.meta2, fontSize: 9.5, color: '#555', margin: [0, 4, 0, 0]});
          if (it.note) txt.push({text: it.note, italics: true, fontSize: 9.5, color: '#333', margin: [0, 3, 0, 0]});
          body.push([
            ims.length ? {stack: ims, margin: [0, 2, 0, 0]} : {text: '', fontSize: 10},
            {stack: txt, fontSize: 11.5},
            {stack: [{text: it.due || 'Chưa đặt', alignment: 'center', fontSize: 11.5}, ...(it.late ? [{text: '(quá hạn)', alignment: 'center', fontSize: 9.5, color: '#b00020'}] : [])]},
            {text: it.done, alignment: 'center', fontSize: 11.5}
          ]);
        }
        content.push({table: {headerRows: g.name ? 2 : 1, keepWithHeaderRows: 1, dontBreakRows: true, widths: [IW, '*', DW, DW], body}, layout: {hLineColor: '#444', vLineColor: '#444', paddingLeft: () => 4, paddingRight: () => 4, paddingTop: () => 4, paddingBottom: () => 4}, margin: [0, 0, 0, 8]});
      }
    }
    if (pend) { content.push(pend); pend = null; }
    const sigCols = () => ({columns: M.sig.map(([t, n]) => ({stack: [{text: t, bold: true, fontSize: 11.5}, ...(n ? [{text: n, fontSize: 11}] : []), {text: '(Ký, ghi rõ họ tên)', italics: true, fontSize: 11}, {text: ' ', margin: [0, 70, 0, 0]}], alignment: 'center'})), columnGap: 10, margin: [0, 22, 0, 0]});
    content.push({stack: [{text: ROMAN[sec++] + '. KẾT LUẬN VÀ YÊU CẦU', bold: true, fontSize: 13, margin: [0, 12, 0, 6]}, {text: M.concl},
      {text: 'Biên bản được lập tại hiện trường, các bên thống nhất nội dung nêu trên.', italics: true, margin: [0, 8, 0, 0]},
      sigCols()], unbreakable: true});
    if (M.res) {
      const st = M.stat, dots = n => Array.from({length: n}, () => ({canvas: [{type: 'line', x1: 0, y1: 0, x2: CW, y2: 0, lineWidth: .7, dash: {length: 1.2, space: 2.5}, lineColor: '#555'}], margin: [0, 19, 0, 0]}));
      content.push({stack: [
        {text: ROMAN[sec++] + '. KẾT QUẢ XỬ LÝ', bold: true, fontSize: 13, margin: [0, 18, 0, 6]},
        {text: 'Ngày kiểm tra lại: ' + (M.resDate || '……/……/………')},
        {text: `Tình trạng theo dõi trên ứng dụng khi xuất biên bản: ${st.all} tồn tại; đã xử lý xong ${st.check + st.closed} (chờ kiểm tra ${st.check}, đã đóng ${st.closed}); đang khắc phục ${st.doing}; chưa khắc phục ${st.nw}.`, margin: [0, 2, 0, 0]},
        {text: 'Kết quả xử lý, ý kiến của các bên:', margin: [0, 6, 0, 0]},
        ...(M.resText ? [{text: M.resText, margin: [0, 2, 0, 0]}, ...dots(2)] : dots(5)),
        {text: 'Các bên thống nhất xác nhận tình trạng xử lý các tồn tại nêu tại biên bản này.', italics: true, margin: [0, 10, 0, 0]},
        sigCols()
      ], unbreakable: true});
    }
    const dd = {
      pageSize: 'A4', pageMargins: [85, 57, 57, 62],
      pageBreakBefore: (node, after) => node.headlineLevel === 1 && after.length === 0,
      defaultStyle: {font: 'Tinos', fontSize: 13, lineHeight: 1.15},
      info: {title: M.title + ' – ' + M.projName, creator: 'Sổ hiện trường'},
      content,
      footer: (cur, n) => ({columns: [{text: (M.projName.length > 80 ? M.projName.slice(0, 79) + '…' : M.projName), fontSize: 9, color: '#666'}, {text: 'Trang ' + cur + '/' + n, fontSize: 9, color: '#666', alignment: 'right', width: 70}], margin: [85, 20, 57, 0]}),
    };
    return await new Promise((ok, no) => { try { pm.createPdf(dd).getBlob(b => ok(b)); } catch (e) { no(e); } });
  }

  /* ---------- Word ---------- */
  async function toDocx(M) {
    const D = await docxLib();
    const {Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType, ImageRun, BorderStyle, Footer, PageNumber, ShadingType, VerticalAlign, TabStopType, LeaderType} = D;
    const TW = 11906 - 1701 - 1134; // khổ A4 trừ lề, đơn vị twip
    const PX = TW / 15; // chiều rộng vùng chữ quy ra điểm ảnh (96 dpi)
    const P = (t, o = {}) => new Paragraph({alignment: o.al, spacing: {before: o.before || 0, after: o.after ?? 60}, keepNext: o.keepNext, children: (Array.isArray(t) ? t : [t]).map(r => typeof r === 'string' ? new TextRun({text: r, bold: o.b, italics: o.i, size: o.sz, color: o.color, underline: o.u ? {} : undefined}) : r)});
    const none = {style: BorderStyle.NONE, size: 0, color: 'FFFFFF'};
    const noB = {top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none};
    const cellNB = {top: none, bottom: none, left: none, right: none};
    const img = (im, w) => new ImageRun({type: 'jpg', data: im.bytes, transformation: {width: Math.round(w), height: Math.round(w * im.h / im.w)}});
    const kids = [];
    const h = t => kids.push(P(t, {b: true, before: 200, after: 100, keepNext: true}));
    kids.push(new Table({width: {size: TW, type: WidthType.DXA}, columnWidths: [Math.round(TW * .42), Math.round(TW * .58)], borders: noB, rows: [new TableRow({children: [
      new TableCell({borders: cellNB, width: {size: Math.round(TW * .42), type: WidthType.DXA}, children: [P((M.owner || 'CHỦ ĐẦU TƯ').toUpperCase(), {b: true, al: AlignmentType.CENTER, sz: 24})]}),
      new TableCell({borders: cellNB, width: {size: Math.round(TW * .58), type: WidthType.DXA}, children: [P('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', {b: true, al: AlignmentType.CENTER, sz: 24, after: 0}), P('Độc lập – Tự do – Hạnh phúc', {b: true, u: true, al: AlignmentType.CENTER})]})
    ]})]}));
    kids.push(P(M.dateLine, {i: true, al: AlignmentType.RIGHT, before: 160, after: 200}));
    kids.push(P(M.title, {b: true, sz: 30, al: AlignmentType.CENTER, after: 0}));
    if (M.no) kids.push(P('Số: ' + M.no, {al: AlignmentType.CENTER}));
    kids.push(P('Dự án: ' + M.projName, {b: true, before: 160}));
    if (M.loc) kids.push(P('Địa điểm: ' + M.loc));
    kids.push(P('Thời gian kiểm tra: ngày ' + M.dateText));
    kids.push(P(M.scope));
    h('I. THÀNH PHẦN THAM DỰ');
    for (const a of M.att) kids.push(P('– ' + a));
    h('II. TỔNG HỢP TÌNH HÌNH XỬ LÝ');
    const nc = M.head.length - 1, wN = 900, w0 = TW - nc * wN;
    const cell = (t, o = {}) => new TableCell({width: {size: o.w, type: WidthType.DXA}, verticalAlign: VerticalAlign.CENTER, shading: o.fill ? {type: ShadingType.CLEAR, fill: o.fill, color: 'auto'} : undefined, margins: {left: 80, right: 80, top: 40, bottom: 40}, children: [P(String(t), {b: o.b, al: o.al, sz: o.sz, after: 0})]});
    kids.push(new Table({width: {size: TW, type: WidthType.DXA}, columnWidths: [w0, ...Array(nc).fill(wN)], rows: [
      new TableRow({tableHeader: true, children: M.head.map((t, j) => cell(t, {w: j ? wN : w0, b: true, al: AlignmentType.CENTER, sz: 21, fill: 'ECECE8'}))}),
      ...M.rows.map((r, i) => new TableRow({children: r.map((c, j) => cell(c, {w: j ? wN : w0, b: i === M.rows.length - 1, al: j ? AlignmentType.CENTER : AlignmentType.LEFT, sz: 23}))}))
    ]}));
    let sec = 3;
    if (M.plans.length) {
      h(ROMAN[sec++] + '. SƠ ĐỒ VỊ TRÍ CÁC TỒN TẠI');
      for (const pl of M.plans) {
        kids.push(P('Bản vẽ: ' + pl.name, {i: true, keepNext: true}));
        const w = Math.min(PX, 760 * pl.img.w / pl.img.h);
        kids.push(new Paragraph({alignment: AlignmentType.CENTER, spacing: {after: 160}, children: [img(pl.img, w)]}));
      }
    }
    h(ROMAN[sec++] + '. DANH MỤC TỒN TẠI VÀ YÊU CẦU XỬ LÝ');
    if (M.empty) kids.push(P('Không có tồn tại nào trong phạm vi đã chọn.', {i: true}));
    else {
      const wI = 2700, wD = 1300, wM = TW - wI - 2 * wD, imgW = Math.round(wI / 15) - 12;
      const c4 = (children, w, o = {}) => new TableCell({width: {size: w, type: WidthType.DXA}, columnSpan: o.span, verticalAlign: o.va, shading: o.fill ? {type: ShadingType.CLEAR, fill: o.fill, color: 'auto'} : undefined, margins: {left: 80, right: 80, top: 60, bottom: 60}, children});
      const rows = [new TableRow({tableHeader: true, cantSplit: true, children: [['Hình ảnh', wI], ['Mô tả tồn tại, yêu cầu xử lý', wM], ['Thời hạn xử lý', wD], ['Ngày xử lý', wD]].map(([t, w]) => c4([P(t, {b: true, al: AlignmentType.CENTER, sz: 22, after: 0})], w, {fill: 'ECECE8', va: VerticalAlign.CENTER}))})];
      for (const g of M.groups) {
        if (g.name) rows.push(new TableRow({cantSplit: true, children: [c4([P(g.name, {b: true, sz: 23, after: 0, keepNext: true})], TW, {span: 4, fill: 'F6F6F3'})]}));
        for (const it of g.items) {
          const ims = [...(it.crop ? [new Paragraph({spacing: {after: 60}, children: [img(it.crop, imgW)]})] : []), ...(it.photos.length ? [new Paragraph({spacing: {after: 0}, children: it.photos.flatMap((ph, i) => i ? [new TextRun(' '), img(ph, imgW / 2 - 4)] : [img(ph, imgW / 2 - 4)])})] : [])];
          const txt = [P('#' + it.no + '. ' + it.title, {b: true, sz: 23, after: 40})];
          if (it.desc) txt.push(P(it.desc, {sz: 23, after: 40}));
          txt.push(P(it.meta2, {sz: 19, color: '555555', after: 20}));
          if (it.note) txt.push(P(it.note, {i: true, sz: 19, color: '333333', after: 0}));
          rows.push(new TableRow({cantSplit: true, children: [
            c4(ims.length ? ims : [P('', {after: 0})], wI),
            c4(txt, wM),
            c4([P(it.due || 'Chưa đặt', {al: AlignmentType.CENTER, sz: 23, after: 0}), ...(it.late ? [P('(quá hạn)', {al: AlignmentType.CENTER, sz: 19, color: 'B00020', after: 0})] : [])], wD),
            c4([P(it.done, {al: AlignmentType.CENTER, sz: 23, after: 0})], wD)
          ]}));
        }
      }
      kids.push(new Table({width: {size: TW, type: WidthType.DXA}, columnWidths: [wI, wM, wD, wD], rows}));
    }
    const sw = Math.floor(TW / 3);
    const sigTable = () => new Table({width: {size: TW, type: WidthType.DXA}, columnWidths: [sw, sw, TW - 2 * sw], borders: noB, rows: [new TableRow({cantSplit: true, children: M.sig.map(([t, n], i) => new TableCell({borders: cellNB, width: {size: i < 2 ? sw : TW - 2 * sw, type: WidthType.DXA}, children: [
      P(t, {b: true, al: AlignmentType.CENTER, sz: 23, before: 300, after: 0}), ...(n ? [P(n, {al: AlignmentType.CENTER, sz: 22, after: 0})] : []), P('(Ký, ghi rõ họ tên)', {i: true, al: AlignmentType.CENTER, sz: 22, after: 1600})
    ]}))})]});
    h(ROMAN[sec++] + '. KẾT LUẬN VÀ YÊU CẦU');
    for (const l of M.concl.split('\n')) kids.push(P(l, {keepNext: true}));
    kids.push(P('Biên bản được lập tại hiện trường, các bên thống nhất nội dung nêu trên.', {i: true, before: 120, keepNext: true}));
    kids.push(sigTable());
    if (M.res) {
      const st = M.stat;
      const dots = n => Array.from({length: n}, () => new Paragraph({keepNext: true, spacing: {before: 120, after: 0}, tabStops: [{type: TabStopType.RIGHT, position: TW, leader: LeaderType.DOT}], children: [new TextRun('\t')]}));
      h(ROMAN[sec++] + '. KẾT QUẢ XỬ LÝ');
      kids.push(P('Ngày kiểm tra lại: ' + (M.resDate || '……/……/………'), {keepNext: true}));
      kids.push(P(`Tình trạng theo dõi trên ứng dụng khi xuất biên bản: ${st.all} tồn tại; đã xử lý xong ${st.check + st.closed} (chờ kiểm tra ${st.check}, đã đóng ${st.closed}); đang khắc phục ${st.doing}; chưa khắc phục ${st.nw}.`, {keepNext: true}));
      kids.push(P('Kết quả xử lý, ý kiến của các bên:', {keepNext: true, before: 60}));
      if (M.resText) for (const l of M.resText.split('\n')) kids.push(P(l, {keepNext: true}));
      kids.push(...dots(M.resText ? 2 : 5));
      kids.push(P('Các bên thống nhất xác nhận tình trạng xử lý các tồn tại nêu tại biên bản này.', {i: true, before: 160, keepNext: true}));
      kids.push(sigTable());
    }
    const doc = new Document({
      creator: 'Sổ hiện trường', title: M.title + ' – ' + M.projName,
      styles: {default: {document: {run: {font: 'Times New Roman', size: 26}, paragraph: {spacing: {line: 276, lineRule: 'auto'}}}}},
      sections: [{
        properties: {page: {size: {width: 11906, height: 16838}, margin: {top: 1134, right: 1134, bottom: 1134, left: 1701}}},
        footers: {default: new Footer({children: [new Paragraph({alignment: AlignmentType.RIGHT, children: [new TextRun({text: (M.projName.length > 80 ? M.projName.slice(0, 79) + '…' : M.projName) + '    Trang ', size: 18, color: '666666'}), new TextRun({children: [PageNumber.CURRENT], size: 18, color: '666666'}), new TextRun({text: '/', size: 18, color: '666666'}), new TextRun({children: [PageNumber.TOTAL_PAGES], size: 18, color: '666666'})]})]})},
        children: kids
      }]
    });
    const blob = await Packer.toBlob(doc);
    return new Blob([blob], {type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
  }

  /* ---------- In bản vẽ ---------- */
  const PS = {A4: [595.28, 841.89], A3: [841.89, 1190.55]};
  function pinLabel(x, cx, cy, r, t) {
    if (!t) return;
    const fs = Math.round(r * .95); x.font = `600 ${fs}px "Hanken Grotesk",Arial,sans-serif`;
    let s = t; while (s.length > 4 && x.measureText(s).width > r * 22) s = s.slice(0, -2);
    if (s !== t) s = s.replace(/\s*\S?$/, '') + '…';
    const w = x.measureText(s).width + fs * .7, hh = fs * 1.45, X0 = cx + r * 1.2, Y0 = cy - hh / 2;
    x.fillStyle = 'rgba(255,255,255,.93)'; x.fillRect(X0, Y0, w, hh); x.lineWidth = Math.max(1, r / 12); x.strokeStyle = '#121211'; x.strokeRect(X0, Y0, w, hh);
    x.fillStyle = '#121211'; x.textAlign = 'left'; x.textBaseline = 'middle'; x.fillText(s, X0 + fs * .35, cy + 1); x.textBaseline = 'top';
  }
  async function plansPdf(list, o) {
    const X = W.__shtCtx; const pm = await pdfmakeLib(); const p = X.proj();
    const papers = [...new Set(list.map(e => o.paper || e.p.paper || 'A3'))];
    const paper = papers.length === 1 ? papers[0] : 'A3';
    const [pw0, ph0] = PS[paper]; const MG = 22, TB = o.tb ? 46 : 0;
    const content = []; let miss = 0; const ps = +(X.DSP && X.DSP.ps) || 1;
    for (const [i, {p: pl, obs}] of list.entries()) {
      X.busy(`Đang dựng bản vẽ ${i + 1}/${list.length}…`);
      const land = (+pl.w || 1) >= (+pl.h || 1);
      const PW = land ? ph0 : pw0, PH = land ? pw0 : ph0;
      const aw = PW - 2 * MG, ah = PH - 2 * MG - TB - 8;
      const im = await X.getImg(pl.assetId); if (!im) { miss++; continue; }
      const w0 = +pl.w || 1000, h0 = +pl.h || 700, k = Math.min(1, (paper === 'A3' ? 3508 : 2480) / Math.max(w0, h0));
      const c = X.mk(Math.round(w0 * k), Math.round(h0 * k)), x = c.getContext('2d');
      x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.drawImage(im, 0, 0, c.width, c.height);
      const r = Math.max(12, Math.round(c.width / 120 * ps));
      for (const ob of obs) { const cx = (+ob.x || 0) * c.width, cy = (+ob.y || 0) * c.height; X.drawPin(x, cx, cy, +ob.no || 0, X.stc(ob.status), r); if (o.lbl) pinLabel(x, cx, cy, r, ob.title || ''); }
      const j = await jpeg(c, .86); c.width = c.height = 1;
      const s = Math.min(aw / j.w, ah / j.h);
      const node = {unbreakable: true, stack: [{image: j.url, width: j.w * s * .995, alignment: 'center'}]};
      if (o.tb) {
        const cell = (a, b, wd) => ({text: [{text: a + '\n', fontSize: 7, color: '#555'}, {text: b, fontSize: 9.5, bold: true}], width: wd});
        node.stack.push({table: {widths: ['*', 120, '*', 70, 60], body: [[cell('DỰ ÁN', p.name || ''), cell('HẠNG MỤC', pl.zone || '—'), cell('BẢN VẼ', pl.name || ''), cell('KHỔ · NGÀY IN', paper + ' · ' + X.fmtD(X.today())), cell('TỒN TẠI', String(obs.length))]]}, layout: {hLineColor: '#121211', vLineColor: '#121211', paddingTop: () => 3, paddingBottom: () => 3}, margin: [0, 6, 0, 0]});
      }
      if (i) Object.assign(node, {pageBreak: 'before', pageOrientation: land ? 'landscape' : 'portrait'});
      else node.__land = land;
      content.push(node);
      if (o.leg && obs.length) {
        const hd = ['Số', 'Nội dung tồn tại', 'Đơn vị phụ trách', 'Hạn xử lý', 'Ngày xử lý', 'Trạng thái'].map(t => ({text: t, bold: true, fontSize: 10, fillColor: '#ececE8', alignment: 'center'}));
        content.push({pageBreak: 'before', pageOrientation: land ? 'landscape' : 'portrait', stack: [
          {text: 'CHÚ THÍCH TỒN TẠI – ' + (pl.zone ? pl.zone + ' – ' : '') + (pl.name || ''), bold: true, fontSize: 12, margin: [0, 0, 0, 8]},
          {table: {headerRows: 1, dontBreakRows: true, widths: [28, '*', 120, 62, 62, 80], body: [hd, ...obs.map(ob => [
            {text: String(+ob.no || 0), alignment: 'center', bold: true, color: X.stc(ob.status)}, (ob.title || '') + (ob.desc ? '\n' : ''), ob.unit || '', X.fmtD(ob.due), X.fmtD(ob.done), X.stt(ob.status)
          ].map((v, q) => typeof v === 'object' ? {...v, fontSize: 10} : {text: q === 1 && ob.desc ? [{text: ob.title || '', bold: true}, {text: '\n' + ob.desc, fontSize: 9, color: '#444'}] : v, fontSize: 10, alignment: q > 2 ? 'center' : 'left'}))]}, layout: {hLineColor: '#444', vLineColor: '#444'}}
        ]});
      }
    }
    if (!content.length) throw new Error('Không đọc được hình bản vẽ');
    const firstLand = content[0].__land; delete content[0].__land;
    const dd = {pageSize: paper, pageOrientation: firstLand ? 'landscape' : 'portrait', pageMargins: [MG, MG, MG, MG], defaultStyle: {font: 'Tinos', fontSize: 10}, info: {title: 'Bản vẽ – ' + (p.name || ''), creator: 'Sổ hiện trường'}, content};
    const blob = await new Promise((ok, no) => { try { pm.createPdf(dd).getBlob(b => ok(b)); } catch (e) { no(e); } });
    return {blob, miss, paper, mixed: papers.length > 1};
  }

  W.__shtExport = {
    plans: plansPdf,
    async pdf() { const M = await model(); W.__shtCtx.busy('Đang dựng tệp PDF…'); const b = await toPdf(M); return {blob: b, miss: M.miss}; },
    async docx() { const M = await model(); W.__shtCtx.busy('Đang dựng tệp Word…'); const b = await toDocx(M); return {blob: b, miss: M.miss}; },
    model
  };
})();
