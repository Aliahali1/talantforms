/* واجهة التطبيق: التوجيه والشاشات والمحرر */
(async function () {
  'use strict';
  const TF = window.TF, h = TF.h;
  await TF.store.load();
  const S = () => TF.state;
  const store = TF.store, ex = TF.exporter;
  const app = document.getElementById('app'), statusEl = document.getElementById('saveStatus');

  /* ───── أدوات الواجهة ───── */
  function toast(msg, kind = '', action) {
    const box = h('div', { class: 'toast ' + kind, role: kind === 'err' ? 'alert' : 'status' }, h('span', {}, msg),
      action ? h('button', { class: 'link', onclick: () => { action.fn(); box.remove(); } }, action.label) : null);
    document.getElementById('toasts').append(box);
    setTimeout(() => box.remove(), action ? 9000 : 4500);
  }
  function confirmBox(title, text, yes = 'تأكيد') {
    return new Promise((res) => {
      const d = h('dialog', { class: 'dialog' }, h('h2', {}, title), h('p', {}, text), h('div', { class: 'actions' },
        h('button', { class: 'btn danger', onclick: () => d.close('y') }, yes), h('button', { class: 'btn', onclick: () => d.close('n') }, 'إلغاء')));
      d.addEventListener('close', () => { res(d.returnValue === 'y'); d.remove(); });
      document.body.append(d);
      d.showModal();
    });
  }
  const busy = document.getElementById('busy');
  async function withBusy(label, fn) {
    busy.querySelector('span').textContent = label;
    busy.hidden = false;
    try { await new Promise((r) => setTimeout(r, 30)); return await fn((i, n) => (busy.querySelector('span').textContent = `${label} (صفحة ${i} من ${n})`)); }
    catch (e) { console.error(e); toast('تعذّر التنفيذ: ' + e.message, 'err'); }
    finally { busy.hidden = true; }
  }
  const go = (hash) => { location.hash = hash; };
  const opts = () => ({ hidePrivate: S().settings.hidePrivate });
  const fmtDate = (t) => new Date(t).toLocaleDateString('ar-SA-u-ca-islamic-umalqura', { year: 'numeric', month: 'long', day: 'numeric' });
  const btn = (label, onclick, cls = '', attrs = {}) => h('button', { type: 'button', class: 'btn ' + cls, onclick, ...attrs }, label);
  const empty = (title, text, action) => h('div', { class: 'empty' }, h('h3', {}, title), h('p', {}, text), action);
  const head = (title, sub, ...actions) => h('header', { class: 'page-head' }, h('div', {}, h('h1', {}, title), sub ? h('p', {}, sub) : null), h('div', { class: 'actions' }, actions));
  const field = (label, control, cls = '') => h('label', { class: 'field ' + cls }, h('span', {}, label), control);
  const select = (options, value, onchange, attrs = {}) => {
    const list = value && !options.includes(value) ? [...options, value] : options;
    return h('select', { ...attrs, onchange: (e) => onchange(e.target.value) }, [''].concat(list).map((o) => h('option', { value: o, selected: o === value }, o || '— اختاري —')));
  };

  const doExport = {
    word: (records, name) => withBusy('جارٍ إنشاء ملف Word', () => ex.word(records, name, opts())),
    pdf: (records, name) => withBusy('جارٍ إنشاء ملف PDF', (p) => ex.pdf(records, name, opts(), p)),
    print: (records) => withBusy('جارٍ تجهيز الطباعة', () => ex.print(records, opts())),
  };
  const exportButtons = (get, name) => [
    btn('تصدير Word', () => doExport.word(get(), name()), 'word'),
    btn('تصدير PDF', () => doExport.pdf(get(), name()), 'pdf'),
  ];

  function createRecord(formId) {
    const r = store.newRecord(formId);
    S().records.unshift(r);
    store.save();
    go('#/record/' + r.id);
  }
  function copyRecord(r, year) {
    const n = JSON.parse(JSON.stringify(r));
    Object.assign(n, { id: store.uid(), status: 'مسودة', createdAt: Date.now(), updatedAt: Date.now(), title: r.title + ' (نسخة)', year: year || r.year });
    S().records.unshift(n);
    store.save();
    return n;
  }
  function removeRecord(r) {
    const i = S().records.indexOf(r);
    S().records.splice(i, 1);
    store.save();
    render();
    toast('حُذف السجل.', '', { label: 'تراجع', fn: () => { S().records.splice(i, 0, r); store.save(); render(); } });
  }

  /* السجل الكامل للعام: بترتيب نماذج السجل، مع خيار تضمين الفارغة */
  function fullBook(includeBlank) {
    const year = S().settings.year, out = [];
    for (const form of store.allForms()) {
      const mine = S().records.filter((r) => r.formId === form.id && r.year === year).sort((a, b) => a.createdAt - b.createdAt);
      if (mine.length) out.push(...mine);
      else if (includeBlank || form.id === 'cover') out.push(store.newRecord(form.id));
    }
    return out;
  }

  /* ═════ الشاشات ═════ */
  const views = {};

  views.home = () => {
    const st = store.stats(), s = S().settings;
    const blank = h('input', { type: 'checkbox', checked: true });
    const bookName = () => `سجل الموهوبات ${s.year}`;
    return [
      !s.coordinator || !s.principal ? h('div', { class: 'banner' }, h('span', {}, 'أضيفي اسم المنسقة والمديرة لتظهر في التوقيعات.'), h('a', { href: '#/settings', class: 'btn small' }, 'الإعدادات')) : null,
      h('section', { class: 'hero' },
        h('p', {}, `${s.school} • العام الدراسي ${s.year}`),
        h('h1', {}, 'سجل الموهوبات'),
        h('p', { class: 'lead' }, 'عبّئي نماذج السجل، واحفظيها، وصدّريها بهوية قسم الموهوبين إلى Word وPDF.'),
        h('div', { class: 'actions' }, h('a', { href: '#/library', class: 'btn light' }, 'تعبئة نموذج'), h('a', { href: '#/records', class: 'btn ghost' }, 'السجلات المحفوظة'))),
      h('section', { class: 'stats' }, [['السجلات', st.records], ['الطالبات', st.students], ['المشاركات', st.participations], ['تقارير الفعاليات', st.events], ['الميداليات', st.medals]].map(([l, v]) => h('div', { class: 'stat' }, h('b', {}, v), h('span', {}, l)))),
      h('section', { class: 'card' }, h('h2', {}, `مؤشرات الإنجاز ${s.year}`),
        h('div', { class: 'targets' }, st.targets.map((t) => h('button', { class: 'target', onclick: () => { const r = S().records.find((r) => r.formId === t.formId && r.year === s.year); r ? go('#/record/' + r.id) : createRecord(t.formId); } },
          h('span', {}, t.label), h('b', {}, `${t.value} من ${t.n}`), h('progress', { max: t.n, value: Math.min(t.value, t.n), 'aria-label': t.label }), h('small', { class: t.value >= t.n ? 'ok' : '' }, t.value >= t.n ? 'تحقق المستهدف' : `المتبقي ${t.n - t.value}`))))),
      h('section', { class: 'card book' }, h('div', {}, h('h2', {}, 'تصدير السجل كاملًا'), h('p', {}, 'الغلاف ثم جميع النماذج بترتيب السجل في ملف واحد.'),
        h('label', { class: 'check' }, blank, ' تضمين النماذج غير المعبأة فارغةً')),
        h('div', { class: 'actions' }, exportButtons(() => fullBook(blank.checked), bookName))),
      h('section', { class: 'card' }, h('h2', {}, 'آخر السجلات'),
        S().records.length ? recordList([...S().records].sort((a, b) => b.updatedAt - a.updatedAt).slice(0, 4)) : empty('لا توجد سجلات بعد', 'ابدئي باختيار نموذج من المكتبة.', h('a', { href: '#/library', class: 'btn primary' }, 'مكتبة النماذج'))),
    ];
  };

  views.library = () => {
    const wrap = h('div');
    const draw = (q = '') => {
      const forms = store.allForms().filter((f) => store.normName(f.title + ' ' + f.group).includes(store.normName(q)));
      const groups = [...new Set(forms.map((f) => f.group))];
      wrap.replaceChildren(...(groups.length ? groups.map((g) => h('section', {}, h('h2', { class: 'group' }, g), h('div', { class: 'grid' }, forms.filter((f) => f.group === g).map((f) => {
        const n = S().records.filter((r) => r.formId === f.id).length;
        return h('article', { class: 'form-card' }, h('h3', {}, f.title), h('p', {}, n ? `السجلات المحفوظة: ${n}` : 'لم يُعبّأ بعد'),
          h('div', { class: 'actions' }, btn('تعبئة', () => createRecord(f.id), 'primary small'),
            btn('Word فارغ', () => doExport.word([store.newRecord(f.id)], f.title), 'small'),
            btn('PDF فارغ', () => doExport.pdf([store.newRecord(f.id)], f.title), 'small'),
            f.id.startsWith('custom-') ? h('a', { class: 'btn small', href: '#/builder/' + f.id }, 'تعديل النموذج') : null));
      })))) : [empty('لا توجد نتائج', 'جرّبي كلمة أخرى.')]));
    };
    draw();
    return [head('مكتبة النماذج', 'نماذج سجل المنسقة ونماذج المسابقات', h('a', { href: '#/builder', class: 'btn primary' }, 'إنشاء نموذج مخصص')),
      h('input', { type: 'search', class: 'search', placeholder: 'ابحثي عن نموذج…', 'aria-label': 'بحث في النماذج', oninput: (e) => draw(e.target.value) }), wrap];
  };

  function recordList(records, selected) {
    return h('ul', { class: 'records' }, records.map((r) => {
      const form = store.getForm(r.formId);
      return h('li', {},
        selected ? h('input', { type: 'checkbox', 'aria-label': 'تحديد ' + r.title, checked: selected.has(r.id), onchange: (e) => { e.target.checked ? selected.add(r.id) : selected.delete(r.id); selected.onchange(); } }) : null,
        h('a', { class: 'info', href: '#/record/' + r.id }, h('b', {}, r.title), h('small', {}, `${form?.group || 'نموذج محذوف'} • ${r.year} • ${fmtDate(r.updatedAt)}`)),
        h('span', { class: 'tag' + (r.status === 'معتمد' ? ' ok' : '') }, r.status),
        h('div', { class: 'actions' }, h('a', { class: 'btn small', href: '#/preview/' + r.id }, 'معاينة'),
          btn('Word', () => doExport.word([r], r.title), 'small word'), btn('PDF', () => doExport.pdf([r], r.title), 'small pdf'),
          btn('نسخ', () => go('#/record/' + copyRecord(r, S().settings.year).id), 'small'), btn('حذف', () => removeRecord(r), 'small quiet')));
    }));
  }

  views.records = () => {
    const wrap = h('div'), selected = new Set(), count = h('span', { class: 'muted' });
    const q = { text: '', status: '', year: '' };
    const ordered = () => { const order = store.allForms().map((f) => f.id); return S().records.filter((r) => selected.has(r.id)).sort((a, b) => order.indexOf(a.formId) - order.indexOf(b.formId)); };
    const bulk = h('div', { class: 'bulk' }, count, exportButtons(ordered, () => 'سجلات مختارة'));
    selected.onchange = () => { bulk.hidden = !selected.size; count.textContent = `المحدد: ${selected.size}`; };
    selected.onchange();
    const draw = () => {
      const list = S().records.filter((r) => (!q.status || r.status === q.status) && (!q.year || r.year === q.year) && store.normName(r.title).includes(store.normName(q.text)));
      wrap.replaceChildren(list.length ? recordList(list, selected) : empty('لا توجد سجلات', 'غيّري عوامل التصفية أو أنشئي سجلًا من مكتبة النماذج.'));
    };
    draw();
    return [head('السجلات المحفوظة', 'حددي عدة سجلات لتصديرها في ملف واحد'),
      h('div', { class: 'filters' }, field('بحث', h('input', { type: 'search', oninput: (e) => { q.text = e.target.value; draw(); } })),
        field('الحالة', select(['مسودة', 'مكتمل', 'معتمد'], '', (v) => { q.status = v; draw(); })),
        field('العام', select([...new Set(S().records.map((r) => r.year))], '', (v) => { q.year = v; draw(); }))),
      bulk, wrap];
  };

  /* ═════ المحرر ═════ */
  function compressImage(file) {
    return new Promise((res, rej) => {
      const url = URL.createObjectURL(file), img = new Image();
      img.onload = () => {
        const k = Math.min(1, 1100 / Math.max(img.width, img.height));
        const cv = h('canvas', { width: Math.round(img.width * k), height: Math.round(img.height * k) });
        const g = cv.getContext('2d');
        g.fillStyle = '#fff'; g.fillRect(0, 0, cv.width, cv.height);
        g.drawImage(img, 0, 0, cv.width, cv.height);
        URL.revokeObjectURL(url);
        res({ src: cv.toDataURL('image/jpeg', 0.8) });
      };
      img.onerror = () => { URL.revokeObjectURL(url); rej(new Error('تعذّرت قراءة الصورة.')); };
      img.src = url;
    });
  }

  function control(fd, obj, changed) {
    const set = (v) => { obj[fd.k] = v; changed(); };
    const base = { 'aria-label': fd.l };
    if (fd.ty === 'area') return h('textarea', { ...base, rows: 3, value: obj[fd.k] || '', oninput: (e) => set(e.target.value) });
    if (fd.ty === 'select') return select(fd.o, obj[fd.k] || '', set, base);
    if (fd.ty === 'checks') {
      const cur = () => new Set(obj[fd.k] || []);
      return h('div', { class: 'chips' }, fd.o.map((o) => h('label', { class: 'chip' }, h('input', { type: 'checkbox', checked: cur().has(o), onchange: (e) => { const s = cur(); e.target.checked ? s.add(o) : s.delete(o); set(fd.o.filter((x) => s.has(x))); } }), h('span', {}, o))));
    }
    if (fd.ty === 'images') {
      const box = h('div', { class: 'photos' });
      const draw = () => {
        const list = obj[fd.k] || [];
        box.replaceChildren(...list.filter((p) => TF.safeImg(p.src)).map((p) => h('figure', {}, h('img', { src: p.src, alt: 'شاهد' }), btn('إزالة', () => { set(list.filter((x) => x !== p)); draw(); }, 'small quiet'))),
          list.length < 4 ? h('label', { class: 'upload' }, '＋ إضافة صورة (حتى 4)', h('input', { type: 'file', accept: 'image/*', multiple: true, onchange: async (e) => {
            try { for (const file of [...e.target.files].slice(0, 4 - list.length)) set([...(obj[fd.k] || []), await compressImage(file)]); } catch (err) { toast(err.message, 'err'); }
            draw();
          } })) : '');
      };
      draw();
      return box;
    }
    const numeric = fd.ty === 'num';
    return h('input', { ...base, type: fd.ty === 'link' ? 'url' : 'text', inputmode: numeric ? 'numeric' : null, dir: fd.ty === 'link' ? 'ltr' : null, placeholder: fd.ph, value: obj[fd.k] || '', oninput: (e) => set(e.target.value) });
  }

  function tableEditor(block, record, changed) {
    const rows = () => record.data[block.key] || (record.data[block.key] = []);
    const box = h('div', { class: 'table-editor' });
    const nameCol = block.cols.find((c) => c.ty === 'student');
    const listId = (c) => `dl-${block.key}-${c.k}`;
    const knownNames = () => [...new Set([...S().students.map((s) => s.name), ...store.studentRows().map((x) => x.name)])];

    function fillFromRegistry(row, tr) {
      const found = S().students.find((s) => store.normName(s.name) === store.normName(row[nameCol.k]));
      if (!found) return;
      for (const [k, v] of [['grade', found.grade], ['nid', found.nationalId], ['phone', found.phone]]) {
        const col = block.cols.find((c) => c.k === k);
        if (col && v && !row[k]) { row[k] = v; const el = tr.querySelector(`[data-k="${k}"]`); if (el) { if (el.tagName === 'SELECT' && ![...el.options].some((o) => o.value === v)) el.append(h('option', { value: v }, v)); el.value = v; } }
      }
    }
    function cell(col, row, i, tr) {
      if (col.ty === 'auto') return h('span', { class: 'seq' }, i + 1);
      if (col.ty === 'static' && row._p) return h('div', { class: 'static' }, row[col.k] || '');
      const label = `${col.l} — صف ${i + 1}`, attrs = { 'aria-label': label, 'data-k': col.k };
      const set = (v) => { row[col.k] = v; changed(); };
      if (col.ty === 'check') return h('input', { ...attrs, type: 'checkbox', checked: !!row[col.k], onchange: (e) => set(e.target.checked) });
      if (col.ty === 'select' && !col.free) return select(col.o, row[col.k] || '', set, attrs);
      return h('input', { ...attrs, type: 'text', inputmode: col.ty === 'num' || col.private ? 'numeric' : null, list: col.ty === 'student' || col.free ? listId(col) : null, value: row[col.k] || '', oninput: (e) => set(e.target.value), onchange: col.ty === 'student' ? () => fillFromRegistry(row, tr) : null });
    }
    function addRows(n) { for (let i = 0; i < n; i++) rows().push({}); changed(); draw(); }
    function draw() {
      const data = rows();
      const filled = data.filter((r) => store.rowFilled(block.cols, r)).length;
      const tools = h('div', { class: 'tools' }, h('span', { class: 'muted' }, nameCol ? `المسجلات: ${filled}` : ''),
        block.import ? [
          btn('قالب Excel', () => withBusy('جارٍ إنشاء القالب', () => ex.excelTemplate(block, record, true)), 'small'),
          h('label', { class: 'btn small' }, 'استيراد Excel', h('input', { type: 'file', accept: '.xlsx', class: 'sr', onchange: (e) => {
            const file = e.target.files[0];
            e.target.value = '';
            if (file) withBusy('جارٍ الاستيراد', async () => {
              const incoming = await ex.excelImport(block, file);
              const kept = data.filter((r) => store.rowFilled(block.cols, r));
              record.data[block.key] = kept.concat(incoming);
              changed(); draw(); toast(`أُضيف ${incoming.length} صفًا.`, 'ok');
            });
          } })),
          nameCol ? btn('ترتيب أبجدي', () => { record.data[block.key] = data.slice().sort((a, b) => (!a[nameCol.k]) - (!b[nameCol.k]) || String(a[nameCol.k] || '').localeCompare(String(b[nameCol.k] || ''), 'ar')); changed(); draw(); }, 'small') : null,
        ] : null);
      const table = h('table', {}, h('thead', {}, h('tr', {}, block.cols.map((c) => h('th', { class: 'c-' + c.ty }, c.l, c.req ? h('i', {}, ' *') : null)), h('th', { class: 'c-del' }, h('span', { class: 'sr' }, 'حذف')))),
        h('tbody', {}, data.map((row, i) => {
          const tr = h('tr');
          tr.append(...block.cols.map((c) => h('td', { class: 'c-' + c.ty, 'data-label': c.l }, cell(c, row, i, tr))),
            h('td', { class: 'c-del' }, row._p ? '' : btn('✕', async () => {
              if (store.rowFilled(block.cols, row) && !(await confirmBox('حذف الصف', `سيُحذف الصف ${i + 1} ببياناته.`, 'حذف'))) return;
              data.splice(i, 1); changed(); draw();
            }, 'small quiet', { 'aria-label': `حذف صف ${i + 1}` })));
          return tr;
        })));
      const lists = block.cols.filter((c) => c.ty === 'student' || c.free).map((c) => h('datalist', { id: listId(c) }, (c.ty === 'student' ? knownNames() : c.o).map((o) => h('option', { value: o }))));
      box.replaceChildren(tools, h('div', { class: 'scroll' }, table), ...lists,
        block.add === false ? '' : h('div', { class: 'tools' }, btn('＋ صف', () => addRows(1), 'small primary'), btn('＋ 5 صفوف', () => addRows(5), 'small')));
    }
    draw();
    return box;
  }

  views.record = (id) => {
    const record = S().records.find((r) => r.id === id);
    const form = record && store.getForm(record.formId);
    if (!form) return [empty('السجل غير موجود', 'ربما حُذف.', h('a', { href: '#/records', class: 'btn primary' }, 'السجلات'))];
    const missing = h('p', { class: 'missing', role: 'status' });
    const status = select(['مسودة', 'مكتمل', 'معتمد'], record.status, (v) => {
      const m = store.missingFields(record);
      if (v === 'معتمد' && m.length) { toast('أكملي الحقول الإلزامية قبل الاعتماد: ' + m.join('، '), 'err'); status.value = record.status; return; }
      record.status = v || 'مسودة'; touch();
    }, { 'aria-label': 'حالة السجل' });
    const showMissing = () => { const m = store.missingFields(record); missing.textContent = m.length ? 'حقول إلزامية ناقصة: ' + m.join('، ') : 'اكتملت الحقول الإلزامية ✓'; missing.classList.toggle('ok', !m.length); };
    const touch = () => { record.updatedAt = Date.now(); store.save(); showMissing(); };

    const blocks = form.blocks.map((b) => {
      const d = record.data;
      if (b.t === 'h') return h('h2', { class: 'section' }, b.text);
      if (b.t === 'p') return h('p', { class: 'muted' }, b.text);
      if (b.t === 'list') return h('details', { class: 'card' }, h('summary', {}, `نص مرجعي (${b.items.length} بند)`), h(b.num ? 'ol' : 'ul', {}, b.items.map((t) => h('li', {}, t))));
      if (b.t === 'row' || b.t === 'form') {
        const obj = d[b.key] || (d[b.key] = {});
        return h('div', { class: 'card fields ' + b.t }, b.fields.map((fd) => {
          const wide = ['area', 'checks', 'images'].includes(fd.ty);
          const tag = fd.ty === 'checks' || fd.ty === 'images' ? 'div' : 'label';
          return h(tag, { class: 'field' + (wide ? ' wide' : '') }, h('span', {}, fd.l, fd.req ? h('i', {}, ' *') : null), control(fd, obj, touch));
        }));
      }
      if (b.t === 'table') return h('div', { class: 'card' }, tableEditor(b, record, touch));
      if (b.t === 'cover') return h('div', { class: 'card' }, h('p', {}, 'يُبنى الغلاف من اسم المدرسة والمنسقة والمديرة في الإعدادات. افتحي المعاينة لرؤيته.'));
      if (b.t === 'sign') return h('p', { class: 'muted' }, 'تُضاف خانتا توقيع المنسقة والمديرة تلقائيًا في الملف المصدَّر.');
      return null;
    });
    showMissing();
    return [
      h('div', { class: 'toolbar' }, h('a', { href: '#/records', class: 'btn small' }, 'رجوع'), status,
        h('a', { href: '#/preview/' + id, class: 'btn' }, 'معاينة A4'), exportButtons(() => [record], () => record.title)),
      h('div', { class: 'card fields' }, field('عنوان التقرير', h('input', { value: record.title, oninput: (e) => { record.title = e.target.value; touch(); } }), 'wide'),
        field('العام الدراسي', h('input', { value: record.year, oninput: (e) => { record.year = e.target.value.trim(); touch(); } }))),
      missing, blocks,
    ];
  };

  views.preview = (id) => {
    const record = S().records.find((r) => r.id === id);
    if (!record) return [empty('السجل غير موجود', '', h('a', { href: '#/records', class: 'btn primary' }, 'السجلات'))];
    const host = h('div', { class: 'pages' }), wrap = h('div', { class: 'preview' }, host);
    const fit = () => { if (!host.isConnected) return removeEventListener('resize', fit); host.style.zoom = Math.min(1, wrap.clientWidth / 794); };
    queueMicrotask(async () => { await TF.paginate(host, [record], opts()); fit(); addEventListener('resize', fit); });
    return [h('div', { class: 'toolbar' }, h('a', { href: '#/record/' + id, class: 'btn small' }, 'العودة للتعبئة'), exportButtons(() => [record], () => record.title),
      btn('طباعة / PDF بنص قابل للبحث', () => doExport.print([record]))), wrap];
  };

  views.students = () => {
    const wrap = h('div');
    let q = '';
    const draw = () => {
      const parts = store.studentRows();
      const list = S().students.filter((s) => store.normName(s.name + ' ' + (s.grade || '')).includes(store.normName(q)));
      wrap.replaceChildren(list.length ? h('div', { class: 'card table-editor' }, h('div', { class: 'scroll' }, h('table', {},
        h('thead', {}, h('tr', {}, ['اسم الطالبة', 'الصف', 'السجل المدني', 'رقم الجوال', 'المشاركات', ''].map((t) => h('th', {}, t)))),
        h('tbody', {}, list.map((s) => {
          const inp = (k, label, extra = {}) => h('td', { 'data-label': label }, h('input', { value: s[k] || '', 'aria-label': label, ...extra, oninput: (e) => { s[k] = e.target.value; store.save(); } }));
          const mine = parts.filter((p) => store.normName(p.name) === store.normName(s.name));
          return h('tr', {}, inp('name', 'اسم الطالبة'), h('td', { 'data-label': 'الصف' }, select(TF.GRADES_ALL, s.grade || '', (v) => { s.grade = v; store.save(); }, { 'aria-label': 'الصف' })),
            inp('nationalId', 'السجل المدني', { inputmode: 'numeric', type: S().settings.hidePrivate ? 'password' : 'text', autocomplete: 'off' }), inp('phone', 'رقم الجوال', { inputmode: 'tel' }),
            h('td', { 'data-label': 'المشاركات' }, mine.length ? h('a', { href: '#/search/' + encodeURIComponent(s.name) }, mine.length) : '0'),
            h('td', {}, btn('✕', async () => { if (await confirmBox('حذف من سجل الطالبات', `سيُحذف «${s.name}» من القائمة، وتبقى السجلات كما هي.`, 'حذف')) { S().students.splice(S().students.indexOf(s), 1); store.save(); draw(); } }, 'small quiet', { 'aria-label': 'حذف ' + s.name })));
        })))))
        : empty('لا توجد طالبات', 'أضيفي طالبة، أو اجمعي الأسماء من السجلات المعبأة.'));
    };
    draw();
    return [head('سجل الطالبات', 'الأسماء المضافة هنا تُقترح تلقائيًا داخل الجداول',
      btn('جمع الأسماء من السجلات', () => {
        const have = new Set(S().students.map((s) => store.normName(s.name)));
        let n = 0;
        for (const p of store.studentRows()) {
          const k = store.normName(p.name);
          if (have.has(k)) continue;
          have.add(k); n++;
          S().students.push({ id: store.uid(), name: p.name, grade: p.row.grade || '', nationalId: p.row.nid || '', phone: p.row.phone || '' });
        }
        store.save(); draw(); toast(n ? `أُضيفت ${n} طالبة.` : 'لا توجد أسماء جديدة.');
      }),
      btn('＋ إضافة طالبة', () => { q = ''; S().students.unshift({ id: store.uid(), name: '', grade: '' }); store.save(); draw(); wrap.querySelector('input').focus(); }, 'primary')),
    h('input', { type: 'search', class: 'search', placeholder: 'ابحثي بالاسم أو الصف…', 'aria-label': 'بحث في الطالبات', oninput: (e) => { q = e.target.value; draw(); } }), wrap];
  };

  views.search = (initial = '') => {
    const wrap = h('div');
    const draw = (q) => {
      const n = store.normName(q);
      if (!n) return wrap.replaceChildren(empty('ابحثي في كل السجلات', 'اسم طالبة، مشروع، مسابقة، ميدالية…'));
      const hits = S().records.map((r) => {
        const found = [];
        const walk = (v) => { if (typeof v === 'string') { if (!v.startsWith('data:') && store.normName(v).includes(n)) found.push(v); } else if (v && typeof v === 'object') Object.values(v).forEach(walk); };
        walk(r.data);
        return { r, found, title: store.normName(r.title).includes(n) };
      }).filter((x) => x.title || x.found.length);
      wrap.replaceChildren(hits.length ? h('ul', { class: 'records' }, hits.map(({ r, found }) => h('li', {}, h('a', { class: 'info', href: '#/record/' + r.id }, h('b', {}, r.title), h('small', {}, found.slice(0, 3).join(' • ') || 'تطابق في العنوان')), h('span', { class: 'tag' }, r.year)))) : empty('لا توجد نتائج', 'جرّبي كلمة أخرى.'));
    };
    let q = '';
    try { q = decodeURIComponent(initial); } catch { /* رابط غير صالح */ }
    draw(q);
    return [head('البحث'), h('input', { type: 'search', class: 'search', value: q, placeholder: 'اكتبي كلمة البحث…', 'aria-label': 'بحث', oninput: (e) => draw(e.target.value) }), wrap];
  };

  views.settings = () => {
    const s = S().settings;
    const text = (k, l) => field(l, h('input', { value: s[k], oninput: (e) => { s[k] = e.target.value; store.save(); } }));
    return [head('الإعدادات', 'تظهر هذه البيانات في الترويسة والتوقيعات'),
      h('div', { class: 'card fields' }, text('school', 'اسم المدرسة'), text('year', 'العام الدراسي الحالي'), text('coordinator', 'اسم منسقة الموهوبات'), text('principal', 'اسم مديرة المدرسة')),
      h('h2', { class: 'section' }, 'نص الترويسة'),
      h('div', { class: 'card fields' }, text('directorate', 'الإدارة العامة'), text('affairs', 'الشؤون'), text('department', 'الإدارة'), text('section', 'القسم'),
        field('خط ملف Word', select(['Tahoma', 'Arial', 'Helvetica Neue W23 for SKY', 'Sakkal Majalla'], s.font, (v) => { s.font = v || 'Tahoma'; store.save(); })),
        h('label', { class: 'check wide' }, h('input', { type: 'checkbox', checked: s.hidePrivate, onchange: (e) => { s.hidePrivate = e.target.checked; store.save(); } }), ' إخفاء السجل المدني والجوال (عدا آخر 4 أرقام) في الملفات المصدّرة')),
      h('h2', { class: 'section' }, 'النسخ الاحتياطي'),
      h('div', { class: 'card' }, h('p', {}, 'البيانات محفوظة في هذا المتصفح فقط ولا تُرسل لأي خادم. نزّلي نسخة احتياطية دوريًا، فمسح بيانات المتصفح يحذفها. الملف يحوي بيانات الطالبات، فاحفظيه في مكان آمن ولا ترفعيه إلى GitHub.'),
        h('div', { class: 'actions' },
          btn('تنزيل نسخة احتياطية', () => ex.download(new Blob([JSON.stringify(S())], { type: 'application/json' }), `talantforms-backup-${new Date().toISOString().slice(0, 10)}.json`), 'primary'),
          h('label', { class: 'btn' }, 'استعادة من ملف', h('input', { type: 'file', accept: '.json', class: 'sr', onchange: async (e) => {
            const file = e.target.files[0];
            e.target.value = '';
            if (!file) return;
            try {
              const raw = JSON.parse(await file.text());
              if (raw?.version !== 1 || !Array.isArray(raw.records)) throw new Error('ليس ملف نسخة احتياطية لهذا النظام.');
              if (!(await confirmBox('استعادة النسخة', 'ستحل محتويات الملف محل البيانات الحالية.', 'استعادة'))) return;
              store.replace(raw); render(); toast('تمت الاستعادة.', 'ok');
            } catch (err) { toast('تعذّرت الاستعادة: ' + err.message, 'err'); }
          } })),
          btn('حذف جميع البيانات', async () => { if (await confirmBox('حذف جميع البيانات', 'ستُحذف السجلات والطالبات والنماذج المخصصة والإعدادات ولا يمكن التراجع.', 'حذف الكل')) { store.replace(null); render(); } }, 'quiet')))];
  };

  /* ───── منشئ النماذج المخصصة ───── */
  views.builder = (id) => {
    const existing = S().custom.find((f) => f.id === id);
    const tableBlock = existing?.blocks.find((b) => b.t === 'table');
    const draft = {
      title: existing?.title || '', kind: existing?.event ? 'event' : 'table',
      cols: tableBlock ? tableBlock.cols.filter((c) => !['seq', 'name', 'grade'].includes(c.k)).map((c) => ({ k: c.k, l: c.l, ty: c.ty, o: (c.o || []).join('، ') })) : [{ l: '', ty: 'text', o: '' }],
    };
    const cols = h('div');
    const draw = () => {
      cols.hidden = draft.kind !== 'table';
      cols.replaceChildren(h('p', { class: 'muted' }, 'أعمدة «م» و«اسم الطالبة» و«الصف» تُضاف تلقائيًا. أضيفي بقية الأعمدة:'),
        ...draft.cols.map((c, i) => h('div', { class: 'col-row' },
          h('input', { placeholder: 'اسم العمود', 'aria-label': 'اسم العمود', value: c.l, oninput: (e) => (c.l = e.target.value) }),
          h('select', { 'aria-label': 'نوع العمود', onchange: (e) => { c.ty = e.target.value; draw(); } }, [['text', 'نص'], ['num', 'رقم'], ['select', 'قائمة اختيار'], ['check', 'علامة ✓']].map(([v, l]) => h('option', { value: v, selected: v === c.ty }, l))),
          c.ty === 'select' ? h('input', { placeholder: 'الخيارات مفصولة بفاصلة', 'aria-label': 'خيارات القائمة', value: c.o, oninput: (e) => (c.o = e.target.value) }) : null,
          btn('✕', () => { draft.cols.splice(i, 1); draw(); }, 'small quiet', { 'aria-label': 'حذف العمود' }))),
        btn('＋ عمود', () => { draft.cols.push({ l: '', ty: 'text', o: '' }); draw(); }, 'small'));
    };
    draw();
    const saveForm = () => {
      const title = draft.title.trim();
      if (!title) return toast('اكتبي اسم النموذج.', 'err');
      const d = TF.defs;
      let blocks;
      if (draft.kind === 'event') blocks = d.eventBlocks();
      else {
        const extra = draft.cols.filter((c) => c.l.trim()).map((c) => d.c(c.k || 'x' + store.uid(), c.l.trim(), c.ty, c.ty === 'check' ? 1 : 2, c.ty === 'select' ? { o: c.o.split(/[,،]/).map((x) => x.trim()).filter(Boolean) } : {}));
        if (extra.length > 7) return toast('الحد الأقصى 7 أعمدة إضافية لتبقى الصفحة مقروءة.', 'err');
        blocks = [d.table('students', d.studentCols(...extra), { min: 15, import: true }), d.SIGN];
      }
      const form = { id: existing?.id || 'custom-' + store.uid(), group: 'نماذج مخصصة', title, blocks, event: draft.kind === 'event' };
      if (existing) S().custom.splice(S().custom.indexOf(existing), 1, form); else S().custom.push(form);
      store.save(); go('#/library'); toast('حُفظ النموذج في المكتبة.', 'ok');
    };
    return [head(existing ? 'تعديل نموذج مخصص' : 'إنشاء نموذج مخصص'),
      h('div', { class: 'card fields' }, field('اسم النموذج *', h('input', { value: draft.title, oninput: (e) => (draft.title = e.target.value) }), 'wide'),
        existing ? null : field('نوع النموذج', h('select', { onchange: (e) => { draft.kind = e.target.value; draw(); } }, h('option', { value: 'table' }, 'جدول طالبات'), h('option', { value: 'event' }, 'تقرير فعالية')))),
      cols,
      h('div', { class: 'actions' }, btn('حفظ النموذج', saveForm, 'primary'), h('a', { href: '#/library', class: 'btn' }, 'إلغاء'),
        existing ? btn('حذف النموذج', async () => {
          if (S().records.some((r) => r.formId === existing.id)) return toast('لهذا النموذج سجلات محفوظة؛ احذفيها أولًا.', 'err');
          if (await confirmBox('حذف النموذج', existing.title, 'حذف')) { S().custom.splice(S().custom.indexOf(existing), 1); store.save(); go('#/library'); }
        }, 'quiet') : null)];
  };

  /* ═════ التوجيه ═════ */
  let lastHash = null;
  function render() {
    const [, name = 'home', ...rest] = location.hash.split('/');
    const view = Object.hasOwn(views, name) ? views[name] : views.home;
    app.replaceChildren(...view(rest.join('/')).flat(Infinity).filter(Boolean));
    const section = { record: 'records', preview: 'records', builder: 'library' }[name] || name;
    document.querySelectorAll('nav a').forEach((a) => a.toggleAttribute('aria-current', a.getAttribute('href') === '#/' + (section === 'home' ? '' : section)));
    if (lastHash !== location.hash) { scrollTo(0, 0); lastHash = location.hash; }
  }
  addEventListener('hashchange', render);
  document.getElementById('skipLink').addEventListener('click', () => app.focus());
  store.listeners.status = (s) => { statusEl.textContent = { saving: 'جارٍ الحفظ…', saved: 'تم الحفظ ✓', error: 'تعذّر الحفظ!' }[s]; statusEl.className = s; if (s === 'error') toast('تعذّر الحفظ. نزّلي نسخة احتياطية الآن.', 'err'); };
  store.listeners.external = () => { render(); toast('حُدّثت البيانات من نافذة أخرى.'); };
  render();
  TF.ready = true;
})();
