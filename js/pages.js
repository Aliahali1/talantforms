/* ترسيم صفحات A4 (المعاينة والطباعة وPDF) بالهوية، مع تقسيم الجداول تلقائيًا بين الصفحات. */
(function () {
  'use strict';
  const TF = window.TF;

  /* h('div', {class:'x'}, 'نص') — كل النصوص تُضاف كنص خام (لا innerHTML) */
  function h(tag, attrs, ...kids) {
    const el = document.createElement(tag);
    for (const k in attrs || {}) {
      const v = attrs[k];
      if (v == null || v === false) continue;
      if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
      else if (k === 'class') el.className = v;
      else if (k === 'value' || k === 'checked') el[k] = v;
      else el.setAttribute(k, v === true ? '' : v);
    }
    for (const kid of kids.flat(Infinity)) if (kid != null && kid !== false) el.append(kid.nodeType ? kid : String(kid));
    return el;
  }

  const safeUrl = (u) => /^https?:\/\/\S+$/i.test(String(u || '').trim());
  function qrDataUrl(text, cell = 4) {
    const q = window.qrcode(0, 'M');
    window.qrcode.stringToBytes = window.qrcode.stringToBytesFuncs['UTF-8'];
    q.addData(text.trim());
    q.make();
    return q.createDataURL(cell, cell * 2);
  }
  const safeImg = (s) => typeof s === 'string' && s.startsWith('data:image/');

  /* ───── تركيب صورتي الترويسة والتذييل مع نصوص الجهة ───── */
  const loadImg = (src) => new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = src; });
  let bannerCache = { key: '', value: null };
  async function banners() {
    const s = TF.state.settings;
    const lines = [s.directorate, s.affairs, `${s.department} – ${s.section}`, s.school];
    const key = lines.join('|');
    if (bannerCache.key === key) return bannerCache.value;
    await Promise.all([document.fonts.load("700 30px 'TF Arabic'", 'قسم'), document.fonts.load("400 30px 'TF Arabic'", 'قسم'), document.fonts.load("400 30px 'TF Arabic'", 'SITES')]);
    const draw = async (src, fn) => {
      const img = await loadImg(src), S = 2;
      const cv = h('canvas', { width: img.width * S, height: img.height * S });
      const g = cv.getContext('2d');
      g.scale(S, S);
      g.drawImage(img, 0, 0);
      fn(g);
      return cv.toDataURL('image/png');
    };
    const header = await draw(window.ASSETS.header, (g) => {
      g.direction = 'rtl'; g.textAlign = 'right'; g.fillStyle = '#fff';
      lines.forEach((t, i) => {
        g.font = `${i === 0 || i === 3 ? 700 : 400} ${i === 0 ? 17 : 15}px 'TF Arabic', Tahoma`;
        g.fillStyle = i === 3 ? '#8fe0c4' : '#fff';
        g.fillText(t, 452, 57 + i * 27, 420);
      });
    });
    const footer = await draw(window.ASSETS.footer, (g) => {
      g.direction = 'ltr'; g.textAlign = 'left'; g.fillStyle = '#fff';
      g.font = "700 17px 'TF Arabic', Tahoma";
      g.fillText('SITES.MOE.GOV.SA/makkah/', 316, 84);
    });
    bannerCache = { key, value: { header, footer } };
    return bannerCache.value;
  }

  /* ───── تحويل كتل النموذج إلى عناصر صفحة ───── */
  function valueNode(fd, v) {
    if (fd.ty === 'checks') {
      const set = new Set(Array.isArray(v) ? v : []);
      return h('div', { class: 'pg-checks' }, fd.o.map((o) => h('span', { class: set.has(o) ? 'on' : '' }, (set.has(o) ? '☒ ' : '☐ ') + o)));
    }
    if (fd.ty === 'images') return h('div', { class: 'pg-photos' }, (Array.isArray(v) ? v : []).filter((p) => safeImg(p.src)).map((p) => h('img', { src: p.src, alt: 'شاهد' })));
    if (fd.ty === 'link') {
      if (!v) return '';
      return h('div', { class: 'pg-link' }, safeUrl(v) ? h('img', { src: qrDataUrl(v), alt: 'باركود الشواهد' }) : null, h('bdi', {}, v));
    }
    return v == null ? '' : String(v);
  }

  /* تقسيم النص الطويل حتى لا يتجاوز صف واحد ارتفاع الصفحة */
  function chunks(text, max = 700) {
    const out = [];
    let cur = '';
    for (const part of String(text).split(/(?<=\n)|(?<= )/)) {
      if (cur && (cur.length + part.length > max || cur.split('\n').length > 14)) { out.push(cur); cur = ''; }
      cur += part;
    }
    if (cur) out.push(cur);
    return out.length ? out : [''];
  }

  const colgroup = (weights) => { const sum = weights.reduce((a, b) => a + b, 0); return h('colgroup', {}, weights.map((w) => h('col', { style: `width:${(w / sum) * 100}%` }))); };

  /* كل عنصر: {el} أو {table, rows} لقابلية التقسيم */
  function flow(record, opts) {
    const s = TF.state.settings, form = TF.store.getForm(record.formId), items = [];
    const el = (node, extra) => items.push({ el: node, ...extra });
    if (!form.noTitle) el(h('div', { class: 'pg-title' }, h('h1', {}, record.title), h('span', {}, `العام الدراسي ${record.year}`)), { keep: true });
    for (const b of form.blocks) {
      const d = record.data[b.key];
      if (b.t === 'h') el(h('h2', { class: 'pg-h' }, b.text), { keep: true });
      else if (b.t === 'p') el(h('p', { class: 'pg-p' }, b.text));
      else if (b.t === 'list') b.items.forEach((t, i) => el(h('p', { class: 'pg-li' }, h('b', {}, b.num ? `${i + 1}.` : '•'), h('span', {}, t))));
      else if (b.t === 'note') el(h('ul', { class: 'pg-note' }, b.items.map((t) => h('li', {}, t))));
      else if (b.t === 'cover') {
        el(h('div', { class: 'pg-cover' },
          h('div', { class: 'pg-cover-card' }, h('small', {}, 'سجل'), h('strong', {}, 'الموهوبات'), h('span', {}, `للعام الدراسي ${record.year}`), h('em', {}, s.school)),
          h('div', { class: 'pg-cover-names' },
            h('div', {}, h('b', {}, 'منسقة الموهوبات'), h('span', {}, s.coordinator || '................................')),
            h('div', {}, h('b', {}, 'مديرة المدرسة'), h('span', {}, s.principal || '................................')))));
      } else if (b.t === 'row') {
        el(h('table', { class: 'pg-table pg-center' },
          h('thead', {}, h('tr', {}, b.fields.map((fd) => h('th', {}, fd.l)))),
          h('tbody', {}, h('tr', {}, b.fields.map((fd) => h('td', {}, valueNode(fd, d?.[fd.k])))))));
      } else if (b.t === 'form') {
        const rows = [];
        for (const fd of b.fields) {
          const v = d?.[fd.k];
          if (fd.ty === 'images' && !(v && v.length)) continue;
          const parts = fd.ty === 'area' ? chunks(v || '') : [v];
          parts.forEach((part, i) => rows.push(h('tr', { class: fd.ty === 'area' && !v ? 'tall' : '' }, h('th', {}, i ? `${fd.l} (تابع)` : fd.l), h('td', {}, valueNode(fd, part)))));
        }
        items.push({ table: () => h('table', { class: 'pg-table pg-form' + (b.compact ? ' dense' : '') }, colgroup([1.5, 5]), h('tbody')), rows });
      } else if (b.t === 'table') {
        const data = TF.store.printRows(b, d);
        const dense = b.cols.length >= 8 ? ' dense' : '';
        const rows = data.map((row, i) => h('tr', {}, b.cols.map((col) => h('td', { class: col.ty === 'auto' ? 'seq' : col.ty === 'static' ? 'static' : col.ty === 'check' ? 'chk' : '' }, h('bdi', {}, TF.store.cellText(col, row, i, opts.hidePrivate))))));
        items.push({ table: () => h('table', { class: 'pg-table' + dense }, colgroup(b.cols.map((c) => c.w)), h('thead', {}, h('tr', {}, b.cols.map((c) => h('th', {}, c.l)))), h('tbody')), rows });
      } else if (b.t === 'sign') {
        el(h('table', { class: 'pg-table pg-sign' }, h('tbody', {},
          [['منسقة الموهوبات', s.coordinator], ['مديرة المدرسة', s.principal]].reduce((tr, [role, name]) => { tr.append(h('th', {}, role), h('td', {}, h('div', {}, name || ''), h('small', {}, 'التوقيع:'))); return tr; }, h('tr')))));
      }
    }
    return items;
  }

  /* يبني الصفحات داخل host (يجب أن يكون ظاهرًا في المستند ليُقاس الارتفاع) */
  async function paginate(host, records, opts = {}) {
    await document.fonts.ready;
    const art = await banners();
    host.replaceChildren();
    let page, body;
    const newPage = () => {
      body = h('div', { class: 'pg-body' });
      page = h('section', { class: 'a4' }, h('img', { class: 'pg-head', src: art.header, alt: '' }), body, h('img', { class: 'pg-foot', src: art.footer, alt: '' }), h('span', { class: 'pg-num' }));
      host.append(page);
    };
    const over = () => body.scrollHeight > body.clientHeight + 1;
    const decode = (node) => Promise.all([...node.querySelectorAll('img')].map((i) => i.decode().catch(() => {})));
    /* ينقل العناوين المعلقة في آخر الصفحة مع ما بعدها */
    const breakPage = () => {
      const carry = [];
      while (body.lastElementChild?.dataset.keep) { carry.unshift(body.lastElementChild); body.lastElementChild.remove(); }
      if (body.children.length) newPage();
      body.append(...carry);
    };

    for (const record of records) {
      if (!TF.store.getForm(record.formId)) continue;
      newPage();
      for (const item of flow(record, opts)) {
        if (item.el) {
          if (item.keep) item.el.dataset.keep = '1';
          body.append(item.el);
          await decode(item.el);
          if (over() && body.children.length > 1) { item.el.remove(); breakPage(); body.append(item.el); }
          continue;
        }
        let tbl = item.table();
        body.append(tbl);
        for (const row of item.rows) {
          tbl.tBodies[0].append(row);
          await decode(row);
          if (!over()) continue;
          const first = tbl.tBodies[0].rows.length === 1;
          if (first && body.children.length === 1) continue; // صف واحد أطول من الصفحة
          row.remove();
          if (first) tbl.remove();
          breakPage();
          tbl = item.table();
          body.append(tbl);
          tbl.tBodies[0].append(row);
        }
      }
    }
    const pages = [...host.querySelectorAll('.a4')];
    pages.forEach((p, i) => (p.querySelector('.pg-num').textContent = (i + 1).toLocaleString('ar-SA')));
    return pages;
  }

  Object.assign(TF, { h, safeUrl, safeImg, qrDataUrl, banners, paginate });
})();
