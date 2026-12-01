/* التخزين المحلي (IndexedDB) ونموذج البيانات المشترك بين الشاشة والتصدير. */
(function () {
  'use strict';
  const TF = window.TF;
  const DB = 'talantforms', KEY = 'state';
  const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);

  const defaults = () => ({
    version: 1,
    settings: {
      school: 'المتوسطة السابعة والستون بمكة المكرمة',
      year: '1448هـ',
      directorate: 'الإدارة العامة للتعليم بمنطقة مكة المكرمة',
      affairs: 'الشؤون التعليمية',
      department: 'إدارة تنمية القدرات',
      section: 'قسم الموهوبين',
      coordinator: '', principal: '',
      font: 'Tahoma', hidePrivate: true,
    },
    records: [], students: [], custom: [],
  });

  /* يتحقق من أي بيانات واردة (تخزين أو ملف استيراد) ويكمل الناقص */
  function normalize(raw) {
    const d = defaults();
    if (!raw || typeof raw !== 'object') return d;
    const obj = (x) => x && typeof x === 'object' && !Array.isArray(x);
    const arr = (x) => (Array.isArray(x) ? x.filter(obj) : []);
    if (obj(raw.settings)) for (const k in d.settings) if (typeof raw.settings[k] === typeof d.settings[k]) d.settings[k] = raw.settings[k];
    d.records = arr(raw.records).filter((r) => typeof r.id === 'string' && /^[\w-]+$/.test(r.id) && typeof r.formId === 'string' && obj(r.data));
    d.students = arr(raw.students).filter((s) => typeof s.name === 'string').map((s) => ({ ...s, id: typeof s.id === 'string' ? s.id : uid() }));
    d.custom = arr(raw.custom).filter((f) => typeof f.id === 'string' && /^custom-[\w-]+$/.test(f.id) && Array.isArray(f.blocks) && typeof f.title === 'string');
    return d;
  }

  let db = null, state = defaults(), timer = null, dirty = false;
  const channel = 'BroadcastChannel' in window ? new BroadcastChannel(DB) : null;
  const listeners = { status: () => {}, external: () => {} };

  const openDB = () => new Promise((res, rej) => {
    const q = indexedDB.open(DB, 1);
    q.onupgradeneeded = () => q.result.createObjectStore('kv');
    q.onsuccess = () => res(q.result);
    q.onerror = () => rej(q.error);
  });
  const read = () => new Promise((res, rej) => {
    const q = db.transaction('kv').objectStore('kv').get(KEY);
    q.onsuccess = () => res(q.result);
    q.onerror = () => rej(q.error);
  });
  const write = (v) => new Promise((res, rej) => {
    const tx = db.transaction('kv', 'readwrite');
    tx.objectStore('kv').put(v, KEY);
    tx.oncomplete = res;
    tx.onerror = tx.onabort = () => rej(tx.error);
  });

  async function load() {
    try {
      db = await openDB();
      state = normalize(await read());
    } catch (e) {
      console.warn('IndexedDB unavailable', e);
      db = null;
      try { state = normalize(JSON.parse(localStorage.getItem(DB))); } catch { state = defaults(); }
    }
    TF.state = state;
    navigator.storage?.persist?.().catch(() => {});
  }

  async function flush() {
    clearTimeout(timer);
    if (!dirty) return;
    dirty = false;
    try {
      if (db) await write(state); else localStorage.setItem(DB, JSON.stringify(state));
      listeners.status('saved');
      channel?.postMessage('changed');
    } catch (e) {
      dirty = true;
      console.error(e);
      listeners.status('error');
    }
  }
  function save() {
    dirty = true;
    listeners.status('saving');
    clearTimeout(timer);
    timer = setTimeout(flush, 350);
  }
  if (channel) channel.onmessage = async () => { if (!dirty && db) { state = normalize(await read()); TF.state = state; listeners.external(); } };
  window.addEventListener('pagehide', flush);
  document.addEventListener('visibilitychange', () => { if (document.hidden) flush(); });

  /* ───── النماذج والسجلات ───── */
  const allForms = () => TF.FORMS.concat(state.custom);
  const getForm = (id) => allForms().find((f) => f.id === id);

  function newRecord(formId) {
    const form = getForm(formId);
    const data = {};
    for (const b of form.blocks) {
      if (b.t === 'row' || b.t === 'form') {
        data[b.key] = {};
        for (const fd of b.fields) data[b.key][fd.k] = fd.ty === 'checks' || fd.ty === 'images' ? [] : (fd.from ? state.settings[fd.from] : fd.def) || '';
      } else if (b.t === 'table') {
        const n = Math.max(b.min || 0, (b.preset || []).length);
        data[b.key] = Array.from({ length: n }, (_, i) => (b.preset?.[i] ? { ...b.preset[i], _p: true } : {}));
      }
    }
    return { id: uid(), formId, title: form.title, year: state.settings.year, status: 'مسودة', data, createdAt: Date.now(), updatedAt: Date.now() };
  }

  /* صف «فارغ» = لا يحوي أي إدخال من المستخدم */
  const rowFilled = (cols, row) => cols.some((c) => c.ty !== 'auto' && !(c.ty === 'static' && row._p) && row[c.k] !== undefined && row[c.k] !== '' && row[c.k] !== false);

  /* الصفوف التي تُطبع: الصفوف الثابتة + المعبأة. وإن كان الجدول خاليًا تُطبع الصفوف الفارغة للتعبئة اليدوية */
  function printRows(block, rows = []) {
    const filled = rows.filter((r) => r._p || rowFilled(block.cols, r));
    const anyUser = rows.some((r) => !r._p && rowFilled(block.cols, r));
    return anyUser ? filled : rows;
  }

  function cellText(col, row, i, hidePrivate) {
    if (col.ty === 'auto') return String(i + 1);
    const v = row[col.k];
    if (col.ty === 'check') return v === true ? '✓' : '';
    if (col.private && hidePrivate && v) { const s = String(v); return '\u200E' + '•'.repeat(Math.max(0, s.length - 4)) + s.slice(-4); }
    return v == null ? '' : String(v);
  }

  function missingFields(record) {
    const form = getForm(record.formId), out = [];
    for (const b of form?.blocks || []) {
      if (b.t === 'row' || b.t === 'form') b.fields.forEach((fd) => { if (fd.req && !String(record.data[b.key]?.[fd.k] ?? '').trim()) out.push(fd.l); });
      if (b.t === 'table') {
        const rows = (record.data[b.key] || []).filter((r) => rowFilled(b.cols, r));
        b.cols.filter((c) => c.req).forEach((c) => { const n = rows.filter((r) => !String(r[c.k] ?? '').trim()).length; if (n) out.push(`${c.l} (${n} صف)`); });
      }
    }
    return out;
  }

  function studentRows(records = state.records) {
    const out = [];
    for (const r of records) {
      for (const b of getForm(r.formId)?.blocks || []) {
        if (b.t !== 'table') continue;
        const nameCol = b.cols.find((c) => c.ty === 'student');
        if (!nameCol) continue;
        for (const row of r.data[b.key] || []) {
          const name = String(row[nameCol.k] || '').trim();
          if (name) out.push({ name, row, record: r, cols: b.cols });
        }
      }
    }
    return out;
  }

  const normName = (s) => String(s || '').replace(/[ً-ٟـ]/g, '').replace(/[أإآ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه').replace(/\s+/g, ' ').trim().toLowerCase();

  function stats() {
    const rows = studentRows();
    const names = new Set([...state.students.map((s) => normName(s.name)), ...rows.map((r) => normName(r.name))]);
    names.delete('');
    const medals = rows.filter((r) => r.cols.some((c) => c.medal && String(r.row[c.k] || '').startsWith('ميدالية'))).length;
    const events = state.records.filter((r) => getForm(r.formId)?.event).length;
    const targets = TF.FORMS.filter((f) => f.target).map((f) => {
      const set = new Set(studentRows(state.records.filter((r) => r.formId === f.id && r.year === state.settings.year)).map((x) => normName(x.name)));
      return { formId: f.id, label: f.target.label, n: f.target.n, value: set.size };
    });
    return { records: state.records.length, students: names.size, participations: rows.length, medals, events, targets };
  }

  TF.store = {
    uid, load, save, flush, normalize, allForms, getForm, newRecord, rowFilled, printRows, cellText, missingFields, studentRows, normName, stats, listeners,
    replace(next) { state = normalize(next); TF.state = state; save(); },
  };
})();
