// アプリ（app/index.html）にデータを取り込み、レベニューコントロールの計算結果をJSONに書き出す
// 使い方: node tools/rc_export.js 出力.json データファイル...（CSV / xlsx。PDFは不要）
const { chromium } = require('playwright');
const path = require('path'), fs = require('fs');
(async () => {
  const [out, ...files] = process.argv.slice(2);
  const b = await chromium.launch();
  const p = await b.newPage();
  const errs = []; p.on('pageerror', e => errs.push(e.message));
  await p.goto('file://' + path.resolve(__dirname, '../app/index.html'));
  await p.setInputFiles('#file', files.map(f => path.resolve(f)));
  await p.waitForFunction(n => document.querySelectorAll('#importLog div').length >= n, files.length, { timeout: 180000 });
  const log = await p.$$eval('#importLog div', d => d.map(x => x.textContent));
  const r = await p.evaluate(() => {
    const P = rcPlan(); if (!P) return null;
    return { asOf: P.I.asOf, file: P.I.file, rateAsOf: DB.tlRate?.asOf || null, ladder: P.ladder, types: P.types,
      days: P.days.map(x => ({ d: x.d, g: x.g, lead: x.lead, sold: x.sold, rem: x.rem, N: x.N, fc: +x.fc.toFixed(1), fOcc: x.fOcc,
        lyAt: x.lyAt, lyFin: x.lyFin, pace: x.pace, own: x.own, area: x.area, gap: x.gap, steps: x.steps, why: x.why,
        rooms: x.rooms.map(r => ({ name: r.name, rt: r.rt, plan: r.plan, sold: r.sold, rem: r.rem, cap: r.cap, cur: r.cur, price: r.price, pax: r.pax, to: r.to, toYen: r.toYen, steps: r.steps, note: r.note, alt: r.alt })) })) };
  });
  if (!r) { console.error('在庫データ（InventoryData）が取り込まれていません'); process.exit(1); }
  fs.writeFileSync(out, JSON.stringify(r));
  console.log(log.filter(l => /xlsx|エラー/.test(l)).join('\n'));
  if (errs.length) console.error('ERR', errs);
  await b.close();
})();
