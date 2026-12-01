/* التصدير: Word (docx حقيقي) و PDF و Excel */
(function () {
  'use strict';
  const TF = window.TF;
  const fileName = (s, ext) => String(s).replace(/[\\/:*?"<>|\u0000-\u001f]+/g, '-').replace(/\s+/g, '_').slice(0, 90) + '.' + ext;
  function download(blob, name) {
    const a = TF.h('a', { href: URL.createObjectURL(blob), download: name });
    document.body.append(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  }
  const dataBytes = (url) => Uint8Array.from(atob(url.slice(url.indexOf(',') + 1)), (ch) => ch.charCodeAt(0));

  /* ═════════ Word ═════════ */
  const NAVY = '0C3944', TEAL = '13A09F', LIGHT = 'E8F3F4', LINE = '6B8A91';
  const PAGE = { w: 11906, h: 16838, side: 720 };
  const CONTENT = PAGE.w - PAGE.side * 2; // twips

  async function buildDocx(records, opts = {}) {
    const D = window.docx, s = TF.state.settings, art = await TF.banners();
    const font = { ascii: s.font, hAnsi: s.font, cs: s.font, eastAsia: s.font };

    /* مقطع نصي RTL: كل جزء لاتيني/رقمي يُترك باتجاهه الطبيعي */
    const run = (text, o = {}) => {
      const parts = String(text).match(/[A-Za-z0-9•‎][A-Za-z0-9• .,:;/\\_@?=&#%+\-]*[A-Za-z0-9%/]|[A-Za-z0-9•‎]+|[^A-Za-z0-9•‎]+/g) || [''];
      return parts.map((p) => new D.TextRun({ text: p, rightToLeft: !/^[A-Za-z0-9•‎]/.test(p), bold: o.bold, boldComplexScript: o.bold, size: o.size || 22, sizeComplexScript: o.size || 22, color: o.color, font, language: { bidirectional: 'ar-SA' } }));
    };
    const par = (text, o = {}) => new D.Paragraph({ bidirectional: true, alignment: o.align, spacing: o.spacing || { before: 20, after: 20 }, keepNext: o.keepNext, keepLines: true, indent: o.indent, border: o.border, shading: o.shading, pageBreakBefore: o.pageBreakBefore, children: o.children || run(text, o) });
    const lines = (text, o) => String(text ?? '').split('\n').map((t) => par(t, o));

    const border = { style: D.BorderStyle.SINGLE, size: 4, color: LINE };
    const cell = (children, width, o = {}) => new D.TableCell({
      children, width: { size: width, type: D.WidthType.DXA }, verticalAlign: D.VerticalAlign.CENTER,
      shading: o.fill ? { fill: o.fill, type: D.ShadingType.CLEAR, color: 'auto' } : undefined,
      margins: { top: 50, bottom: 50, left: 80, right: 80 },
    });
    const widths = (weights) => { const sum = weights.reduce((a, b) => a + b, 0); const w = weights.map((x) => Math.floor((x / sum) * CONTENT)); w[w.length - 1] += CONTENT - w.reduce((a, b) => a + b, 0); return w; };
    const table = (w, rows) => new D.Table({
      visuallyRightToLeft: true, width: { size: CONTENT, type: D.WidthType.DXA }, columnWidths: w, layout: D.TableLayoutType.FIXED, rows,
      borders: { top: border, bottom: border, left: border, right: border, insideHorizontal: border, insideVertical: border },
    });
    const th = (t, w, size = 20) => cell(lines(t, { bold: true, color: 'FFFFFF', size, align: D.AlignmentType.CENTER }), w, { fill: NAVY });
    const gap = () => Object.assign(new D.Paragraph({ bidirectional: true, spacing: { before: 0, after: 0, line: 160, lineRule: 'exact' }, children: [] }), { isGap: true });

    const image = async (src, maxW, maxH) => {
      const img = new Image();
      img.src = src;
      await img.decode();
      const k = Math.min(maxW / img.width, maxH / img.height, 1);
      const jpg = src.startsWith('data:image/jpeg'), gif = src.startsWith('data:image/gif');
      return new D.ImageRun({ type: jpg ? 'jpg' : gif ? 'gif' : 'png', data: dataBytes(src), transformation: { width: Math.round(img.width * k), height: Math.round(img.height * k) } });
    };

    async function fieldContent(fd, v, width, center) {
      const align = center ? D.AlignmentType.CENTER : undefined;
      if (fd.ty === 'checks') {
        const set = new Set(Array.isArray(v) ? v : []);
        const out = [];
        for (let i = 0; i < fd.o.length; i += 3) out.push(par(fd.o.slice(i, i + 3).map((o) => `${set.has(o) ? '☒' : '☐'} ${o}`).join('      '), { size: 19 }));
        return out;
      }
      if (fd.ty === 'images') {
        const pics = [];
        for (const p of (v || []).filter((p) => TF.safeImg(p.src))) pics.push(await image(p.src, 220, 160));
        const out = [];
        for (let i = 0; i < pics.length; i += 2) out.push(par('', { align: D.AlignmentType.CENTER, children: pics[i + 1] ? [pics[i], new D.TextRun('   '), pics[i + 1]] : [pics[i]] }));
        return out.length ? out : [par('')];
      }
      if (fd.ty === 'link' && v) {
        const out = [];
        if (TF.safeUrl(v)) {
          out.push(par('', { align: D.AlignmentType.CENTER, children: [await image(TF.qrDataUrl(v, 6), 100, 100)] }));
          out.push(par('', { align: D.AlignmentType.CENTER, children: [new D.ExternalHyperlink({ link: v.trim(), children: [new D.TextRun({ text: v.trim(), size: 16, color: '0070C0', underline: {} })] })] }));
        } else out.push(par(v, { align }));
        return out;
      }
      return lines(v, { align });
    }

    const body = [];
    let first = true;
    for (const record of records) {
      const form = TF.store.getForm(record.formId);
      if (!form) continue;
      const brk = !first;
      first = false;
      /* فاصل الصفحة على أول فقرة في السجل (فقرة فاصل مستقلة تُنتج صفحة فارغة إذا امتلأت الصفحة) */
      if (brk && body[body.length - 1]?.isGap) body.pop();
      if (!form.noTitle) {
        body.push(new D.Paragraph({ bidirectional: true, heading: D.HeadingLevel.HEADING_1, pageBreakBefore: brk, alignment: D.AlignmentType.CENTER, children: run(record.title, { bold: true, size: 30, color: '382972' }) }));
        body.push(par(`العام الدراسي ${record.year}`, { align: D.AlignmentType.CENTER, size: 18, color: '595959', spacing: { after: 160 } }));
      }
      for (const b of form.blocks) {
        const d = record.data[b.key];
        if (b.t === 'h') body.push(new D.Paragraph({ bidirectional: true, heading: D.HeadingLevel.HEADING_2, keepNext: true, spacing: { before: 160, after: 80 }, children: run(b.text, { bold: true, size: 24, color: NAVY }) }));
        else if (b.t === 'p') body.push(par(b.text, { size: 22, color: '404040', spacing: { after: 120 } }));
        else if (b.t === 'list') b.items.forEach((t) => body.push(new D.Paragraph({ bidirectional: true, numbering: { reference: b.num ? 'num' : 'bul', level: 0, instance: b.num ? records.indexOf(record) * 100 + form.blocks.indexOf(b) : 0 }, children: run(t, { size: 22 }) })));
        else if (b.t === 'note') b.items.forEach((t) => body.push(new D.Paragraph({ bidirectional: true, numbering: { reference: 'bul', level: 0 }, children: run(t, { size: 17, color: '595959' }) })));
        else if (b.t === 'cover') {
          body.push(new D.Paragraph({ pageBreakBefore: brk, spacing: { before: 1400 }, children: [] }));
          const lns = [['سجل', 56], ['الموهوبات', 96], [`للعام الدراسي ${record.year}`, 32], [s.school, 28]];
          body.push(table([CONTENT], [new D.TableRow({ children: [cell([par('', { spacing: { before: 400 } }), ...lns.map(([t, size]) => par(t, { size, bold: true, color: 'FFFFFF', align: D.AlignmentType.CENTER, spacing: { before: 80, after: 80 } })), par('', { spacing: { after: 400 } })], CONTENT, { fill: '006C6D' })] })]));
          body.push(new D.Paragraph({ spacing: { before: 1200 }, children: [] }));
          const w = widths([1, 1]);
          body.push(table(w, [new D.TableRow({ children: [th('منسقة الموهوبات', w[0], 24), th('مديرة المدرسة', w[1], 24)] }), new D.TableRow({ height: { value: 700, rule: 'atLeast' }, children: [cell([par(s.coordinator, { align: D.AlignmentType.CENTER })], w[0]), cell([par(s.principal, { align: D.AlignmentType.CENTER })], w[1])] })]));
        } else if (b.t === 'row') {
          const w = widths(b.fields.map(() => 1)), cells = [];
          for (let i = 0; i < b.fields.length; i++) cells.push(cell(await fieldContent(b.fields[i], d?.[b.fields[i].k], w[i], true), w[i]));
          body.push(table(w, [new D.TableRow({ tableHeader: true, cantSplit: true, children: b.fields.map((fd, i) => th(fd.l, w[i])) }), new D.TableRow({ height: { value: 520, rule: 'atLeast' }, cantSplit: true, children: cells })]), gap());
        } else if (b.t === 'form') {
          const w = widths([1.5, 5]), rows = [];
          for (const fd of b.fields) {
            const v = d?.[fd.k];
            if (fd.ty === 'images' && !(v && v.length)) continue;
            rows.push(new D.TableRow({ cantSplit: fd.ty !== 'area', height: { value: fd.ty === 'area' ? 720 : b.compact ? 300 : 440, rule: 'atLeast' }, children: [th(fd.l, w[0], b.compact ? 17 : 20), cell(b.compact ? lines(v, { size: 18, spacing: { before: 0, after: 0 } }) : await fieldContent(fd, v, w[1]), w[1])] }));
          }
          body.push(table(w, rows), gap());
        } else if (b.t === 'table') {
          const w = widths(b.cols.map((c) => c.w)), size = b.cols.length >= 8 ? 16 : 19;
          const rows = TF.store.printRows(b, d).map((row, i) => new D.TableRow({
            cantSplit: true, height: { value: 380, rule: 'atLeast' },
            children: b.cols.map((col, j) => {
              const center = ['auto', 'check', 'num', 'select'].includes(col.ty);
              return cell(lines(TF.store.cellText(col, row, i, opts.hidePrivate), { size, align: center ? D.AlignmentType.CENTER : undefined }), w[j], { fill: col.ty === 'auto' || (col.ty === 'static' && j < 2) ? LIGHT : undefined });
            }),
          }));
          body.push(table(w, [new D.TableRow({ tableHeader: true, cantSplit: true, children: b.cols.map((c, j) => th(c.l, w[j], size)) }), ...rows]), gap());
        } else if (b.t === 'sign') {
          const w = widths([1.4, 2.4, 1.4, 2.4]);
          const box = (name, i) => cell([par(name, { align: D.AlignmentType.CENTER }), par('التوقيع:', { size: 17, color: '595959' })], w[i]);
          body.push(gap(), table(w, [new D.TableRow({ cantSplit: true, height: { value: 760, rule: 'atLeast' }, children: [th('منسقة الموهوبات', w[0]), box(s.coordinator, 1), th('مديرة المدرسة', w[2]), box(s.principal, 3)] })]));
        }
      }
    }

    /* صورتا الترويسة والتذييل: عائمتان بعرض الصفحة */
    const pxW = Math.round(PAGE.w / 15);
    const banner = (src, ratio, bottom) => {
      const height = Math.round(pxW * ratio);
      return new D.ImageRun({
        type: 'png', data: dataBytes(src), transformation: { width: pxW, height },
        altText: { name: bottom ? 'footer' : 'header', title: 'هوية قسم الموهوبين', description: `${s.directorate} - ${s.section}` },
        floating: {
          horizontalPosition: { relative: D.HorizontalPositionRelativeFrom.PAGE, offset: 0 },
          verticalPosition: { relative: D.VerticalPositionRelativeFrom.PAGE, offset: bottom ? PAGE.h * 635 - height * 9525 : 0 },
          behindDocument: true, allowOverlap: true,
        },
      });
    };
    const level = (format, text) => [{ level: 0, format, text, alignment: D.AlignmentType.START, style: { paragraph: { indent: { start: 560, hanging: 360 } } } }];
    const doc = new D.Document({
      creator: s.coordinator || 'talantforms', title: records[0]?.title || 'سجل الموهوبات',
      styles: { default: { document: { run: { font, size: 22, rightToLeft: true, language: { bidirectional: 'ar-SA' } } } } },
      numbering: { config: [{ reference: 'bul', levels: level(D.LevelFormat.BULLET, '•') }, { reference: 'num', levels: level(D.LevelFormat.DECIMAL, '%1.') }] },
      sections: [{
        properties: { page: { size: { width: PAGE.w, height: PAGE.h }, margin: { top: 2750, bottom: 1900, left: PAGE.side, right: PAGE.side, header: 0, footer: 0 } } },
        headers: { default: new D.Header({ children: [new D.Paragraph({ children: [banner(art.header, 182 / 848, false)] })] }) },
        footers: { default: new D.Footer({ children: [
          new D.Paragraph({ children: [banner(art.footer, 119 / 848, true)] }),
          new D.Paragraph({ bidirectional: true, alignment: D.AlignmentType.END, spacing: { after: 420 }, children: [new D.TextRun({ children: [D.PageNumber.CURRENT], color: 'FFFFFF', bold: true, size: 26 })] }),
        ] }) },
        children: body.map((x) => { delete x.isGap; return x; }),
      }],
    });
    return D.Packer.toBlob(doc);
  }

  async function word(records, name, opts) { download(await buildDocx(records, opts), fileName(name, 'docx')); }

  /* ═════════ PDF ═════════ — يُلتقط رسم المتصفح نفسه فيبقى تشكيل العربية صحيحًا */
  async function withPages(records, opts, fn) {
    const host = TF.h('div', { class: 'offscreen', 'aria-hidden': 'true' });
    document.body.append(host);
    try { return await fn(await TF.paginate(host, records, opts)); } finally { host.remove(); }
  }

  async function buildPdf(records, opts = {}, progress = () => {}) {
    return withPages(records, opts, async (pages) => {
      const pdf = new window.jspdf.jsPDF({ unit: 'mm', format: 'a4', compress: true });
      const options = { pixelRatio: 2, backgroundColor: '#ffffff', fontEmbedCSS: window.FONT_CSS, width: 794, height: 1123 };
      await window.htmlToImage.toJpeg(pages[0], options); // تهيئة الخط (مهم في Safari)
      for (let i = 0; i < pages.length; i++) {
        progress(i + 1, pages.length);
        const img = await window.htmlToImage.toJpeg(pages[i], { ...options, quality: 0.92 });
        if (i) pdf.addPage();
        pdf.addImage(img, 'JPEG', 0, 0, 210, 297, undefined, 'FAST');
      }
      return pdf.output('blob');
    });
  }
  async function pdf(records, name, opts, progress) { download(await buildPdf(records, opts, progress), fileName(name, 'pdf')); }

  /* طباعة المتصفح: PDF بنص قابل للبحث والنسخ (حفظ كـ PDF) */
  async function print(records, opts) {
    document.getElementById('printRoot')?.remove();
    const host = TF.h('div', { id: 'printRoot', class: 'offscreen' });
    document.body.append(host);
    await TF.paginate(host, records, opts);
    window.addEventListener('afterprint', () => host.remove(), { once: true });
    window.print();
  }

  /* ═════════ Excel ═════════ */
  const dataCols = (b) => b.cols.filter((c) => c.ty !== 'auto');
  async function excelTemplate(block, record, withData) {
    const wb = new window.ExcelJS.Workbook();
    const ws = wb.addWorksheet('البيانات', { views: [{ rightToLeft: true, state: 'frozen', ySplit: 1 }] });
    const cols = dataCols(block);
    ws.columns = cols.map((c) => ({ header: c.l, key: c.k, width: Math.max(14, c.w * 9), style: { numFmt: '@' } }));
    ws.getRow(1).eachCell((x) => { x.font = { bold: true, color: { argb: 'FFFFFFFF' } }; x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0C3944' } }; x.alignment = { horizontal: 'center' }; });
    if (withData) for (const r of record.data[block.key].filter((r) => TF.store.rowFilled(block.cols, r))) ws.addRow(Object.fromEntries(cols.map((c) => [c.k, c.ty === 'check' ? (r[c.k] ? '✓' : '') : String(r[c.k] ?? '')])));
    cols.forEach((c, i) => { if (c.ty === 'select' && c.o.join(',').length < 250) for (let r = 2; r <= 101; r++) ws.getCell(r, i + 1).dataValidation = { type: 'list', allowBlank: true, formulae: [`"${c.o.join(',')}"`], showErrorMessage: !c.free }; });
    download(new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), fileName(record.title, 'xlsx'));
  }

  async function excelImport(block, file) {
    if (file.size > 5 * 1024 * 1024) throw new Error('حجم الملف أكبر من 5 ميجابايت.');
    const wb = new window.ExcelJS.Workbook();
    await wb.xlsx.load(await file.arrayBuffer());
    const ws = wb.worksheets[0];
    if (!ws) throw new Error('الملف لا يحتوي ورقة عمل.');
    const norm = TF.store.normName, map = new Map();
    let headerRow = 0;
    for (let r = 1; r <= Math.min(ws.rowCount, 15) && !headerRow; r++) {
      ws.getRow(r).eachCell((cell, i) => { const col = dataCols(block).find((c) => norm(c.l) === norm(cell.text)); if (col) map.set(i, col); });
      if (map.size) headerRow = r;
    }
    if (!headerRow) throw new Error('لم أجد أعمدة مطابقة. حمّلي قالب Excel لهذا النموذج وعبّئيه.');
    const rows = [];
    for (let r = headerRow + 1; r <= Math.min(ws.rowCount, headerRow + 1000); r++) {
      const row = {};
      map.forEach((col, i) => { const t = String(ws.getRow(r).getCell(i).text || '').trim(); if (t) row[col.k] = col.ty === 'check' ? true : t; });
      if (Object.keys(row).length) rows.push(row);
    }
    return rows;
  }

  Object.assign(TF, { exporter: { word, pdf, print, buildDocx, buildPdf, excelTemplate, excelImport, download, fileName } });
})();
