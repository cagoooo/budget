// 報價單批次測試：逐份上傳 PDF → 讀解析結果 → 產生 Excel → 存檔
// 用法見同資料夾 README.md
//   node run-tests.js [網址] [檔名篩選正則]
//   環境變數 QUOTE_DIR：報價單資料夾（預設 D:/00資訊組2020/報價單）
//   環境變數 STATIC=1：擋掉本機 /api，強制走與正式站相同的 JSZip 靜態模式
const { chromium } = require('playwright');
const fs = require('fs');
const path = require('path');

const BASE = process.argv[2] || 'https://cagoooo.github.io/budget/';
const DIR = process.env.QUOTE_DIR || 'D:/00資訊組2020/報價單';
const OUT = path.join(__dirname, 'out');
fs.mkdirSync(path.join(OUT, 'xlsx'), { recursive: true });
fs.mkdirSync(path.join(OUT, 'shot'), { recursive: true });

function walk(d) {
  return fs.readdirSync(d, { withFileTypes: true }).flatMap(e => {
    const p = path.join(d, e.name);
    return e.isDirectory() ? walk(p) : (/\.pdf$/i.test(e.name) ? [p] : []);
  });
}

(async () => {
  if (!fs.existsSync(DIR)) { console.error('找不到報價單資料夾：' + DIR + '（可用環境變數 QUOTE_DIR 指定）'); process.exit(1); }
  fs.rmSync(path.join(OUT, 'xlsx'), { recursive: true, force: true });
  fs.rmSync(path.join(OUT, 'shot'), { recursive: true, force: true });
  fs.mkdirSync(path.join(OUT, 'xlsx'), { recursive: true });
  fs.mkdirSync(path.join(OUT, 'shot'), { recursive: true });
  const only = process.argv[3] ? new RegExp(process.argv[3]) : null;
  const files = walk(DIR).filter(f => !only || only.test(f));
  const browser = await chromium.launch();
  const ctx = await browser.newContext({ acceptDownloads: true, viewport: { width: 1280, height: 900 } });
  if (process.env.STATIC) await ctx.route('**/api/**', r => r.fulfill({ status: 404, body: '' }));
  const results = [];
  let n = 0;
  for (const f of files) {
    n++;
    const rel = path.relative(DIR, f);
    const r = { file: rel, t0: Date.now() };
    const page = await ctx.newPage();
    const errors = [];
    page.on('pageerror', e => errors.push('pageerror: ' + e.message));
    page.on('console', m => { if (m.type() === 'error' && !/api\/ping|404/.test(m.text())) errors.push(m.text()); });
    try {
      await page.goto(BASE, { waitUntil: 'load' });
      await page.setInputFiles('#pdfInput', f);
      // 等解析完成：loading 消失且出現 toast
      await page.waitForFunction(() => {
        const lo = document.getElementById('loadingOverlay');
        const hidden = !lo || getComputedStyle(lo).display === 'none' || !lo.classList.contains('active') && getComputedStyle(lo).opacity === '0';
        return hidden && document.getElementById('step2').style.display === 'block'
          || [...document.querySelectorAll('.toast')].some(t => /失敗/.test(t.textContent));
      }, null, { timeout: 180000 });
      await page.waitForTimeout(300);
      Object.assign(r, await page.evaluate(() => ({
        toast: [...document.querySelectorAll('.toast')].map(t => t.textContent.trim()).join(' | '),
        vendor: document.getElementById('vendorName').textContent.trim(),
        quoteDate: document.getElementById('quoteDate').textContent.trim(),
        totalText: document.getElementById('totalAmount').textContent.trim(),
        overLimit: getComputedStyle(document.getElementById('overLimitWarning')).display !== 'none',
        items: [...document.querySelectorAll('#parsedBody tr')].map(tr => ({
          name: tr.querySelector('[data-field="name"]').textContent.trim(),
          qty: tr.querySelector('[data-field="quantity"]').textContent.trim(),
          price: tr.querySelector('[data-field="unitPrice"]').textContent.trim(),
          subtotal: tr.querySelector('.col-subtotal').textContent.trim(),
        })),
      })));
      if (r.items.length) {
        await page.fill('#purposeInput', '測試' + n + '-' + path.basename(f, '.pdf').slice(0, 20));
        await page.selectOption('#templateType', '預算內');
        await page.selectOption('#budgetCategory', '材料及用品費');
        await page.selectOption('#budgetSubCategory', '321辦公(事務)用品');
        const [dl] = await Promise.all([
          page.waitForEvent('download', { timeout: 60000 }),
          page.click('#generateBtn'),
        ]);
        r.downloadName = dl.suggestedFilename();
        r.xlsx = path.join(OUT, 'xlsx', String(n).padStart(2, '0') + '.xlsx');
        await dl.saveAs(r.xlsx);
      } else {
        await page.screenshot({ path: path.join(OUT, 'shot', String(n).padStart(2, '0') + '.png'), fullPage: true });
      }
    } catch (e) {
      r.error = e.message.split('\n')[0];
      try { await page.screenshot({ path: path.join(OUT, 'shot', String(n).padStart(2, '0') + '.png'), fullPage: true }); } catch {}
    }
    r.errors = errors;
    r.sec = ((Date.now() - r.t0) / 1000).toFixed(1);
    delete r.t0;
    results.push(r);
    console.log(`[${n}/${files.length}] ${r.sec}s items=${(r.items || []).length} ${r.error ? 'ERR ' + r.error : ''} ${rel}`);
    fs.writeFileSync(path.join(OUT, 'results.json'), JSON.stringify(results, null, 2));
    await page.close();
  }
  await browser.close();
})();
