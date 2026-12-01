/* اختبار دخان: كل النماذج تُعرض وتُصدَّر دون أخطاء، ولا تتجاوز أي صفحة حدودها */
const { chromium } = require('playwright');
const path = require('path'), assert = require('assert'), { pathToFileURL } = require('url');
(async () => {
  const browser = await chromium.launch(process.env.CHROMIUM ? { executablePath: process.env.CHROMIUM } : {});
  const page = await browser.newPage();
  const errors = [];
  page.on('pageerror', (e) => errors.push(e.message));
  page.on('console', (m) => m.type() === 'error' && errors.push(m.text()));
  await page.goto(pathToFileURL(path.join(__dirname, '..', 'index.html')).href);
  await page.waitForFunction(() => window.TF && window.TF.ready);
  const r = await page.evaluate(async () => {
    const records = TF.store.allForms().map((f) => TF.store.newRecord(f.id));
    const students = records.find((x) => x.formId === 'detect-students');
    students.data.students = Array.from({ length: 60 }, (_, i) => ({ name: 'طالبة ' + (i + 1), nid: '0000001234' }));
    const docx = await TF.exporter.buildDocx(records, { hidePrivate: true });
    const pdf = await TF.exporter.buildPdf(records, { hidePrivate: true });
    const host = document.createElement('div');
    host.className = 'offscreen';
    document.body.append(host);
    const pages = await TF.paginate(host, records, { hidePrivate: true });
    const bad = pages.filter((p) => { const b = p.querySelector('.pg-body'); return !b.children.length || b.scrollHeight > b.clientHeight + 1 || b.scrollWidth > b.clientWidth + 1; }).length;
    const leaked = host.textContent.includes('0000001234');
    const rows = [...host.querySelectorAll('bdi')].filter((e) => /^طالبة \d+$/.test(e.textContent)).length;
    host.remove();
    for (const v of ['', 'library', 'records', 'students', 'search', 'settings', 'builder']) { location.hash = '#/' + v; await new Promise((s) => setTimeout(s, 100)); }
    return { forms: records.length, docx: docx.size, pdf: pdf.size, pages: pages.length, bad, leaked, rows };
  });
  console.log(r);
  assert(r.docx > 10000 && r.pdf > 10000);
  assert.strictEqual(r.bad, 0, 'صفحة متجاوزة أو فارغة');
  assert.strictEqual(r.rows, 60, 'ضاعت صفوف أثناء تقسيم الجدول');
  assert.strictEqual(r.leaked, false, 'السجل المدني لم يُخفَ');
  assert.deepStrictEqual(errors, []);
  console.log('✓ نجح الاختبار');
  await browser.close();
})().catch((e) => { console.error(e); process.exit(1); });
