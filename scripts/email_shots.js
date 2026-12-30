// 공개본 index.html 에서 메일에 넣을 차트 카드를 PNG로 잘라 낸다.
// 사용: node scripts/email_shots.js <index.html 절대경로> <출력 폴더>
const { chromium } = require('playwright');
const [, , page_, out] = process.argv;
(async () => {
  const b = await chromium.launch();
  const p = await b.newPage({ viewport: { width: 640, height: 1000 }, deviceScaleFactor: 2 });
  await p.goto('file://' + page_);
  await p.waitForTimeout(1500);
  await p.evaluate(() => document.querySelectorAll('h2[role=button][aria-expanded=false]').forEach((h) => h.click()));
  await p.addStyleTag({ content: '.oc-range{display:none!important} .oc-nav,.oc-range input{display:none!important}' });
  await p.waitForTimeout(600);
  for (const [sel, name] of [['#c-map', 'map'], ['#c-rent', 'rent'], ['#c-vac', 'vac']]) {
    const e = await p.$(sel);
    if (!e) continue;
    await e.scrollIntoViewIfNeeded();
    await p.waitForTimeout(300);
    await e.screenshot({ path: `${out}/${name}.png` });
  }
  await b.close();
})();
