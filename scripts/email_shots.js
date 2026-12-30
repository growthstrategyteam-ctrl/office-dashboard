// 공개본 index.html 에서 메일에 넣을 차트 카드를 PNG로 잘라 낸다.
// 사용: node scripts/email_shots.js <index.html 절대경로> <출력 폴더>
const { chromium } = require('playwright');
const [, , page_, out, mode] = process.argv;  // mode 'full': 대시보드의 차트 카드를 전부 찍고 shots.json 에 순서·제목을 적는다
(async () => {
  const b = await chromium.launch();
  const p = await b.newPage({ viewport: { width: 640, height: 1000 }, deviceScaleFactor: 2 });
  await p.goto('file://' + page_);
  await p.waitForTimeout(1500);
  await p.evaluate(() => document.querySelectorAll('h2[role=button][aria-expanded=false]').forEach((h) => h.click()));
  await p.addStyleTag({ content: '.oc-range{display:none!important} .oc-nav,.oc-range input{display:none!important}' });
  await p.waitForTimeout(600);
  if (mode === 'full') {
    const list = await p.evaluate(() => [...document.querySelectorAll('section.oc-sec')].flatMap((sec) => {
      const h = sec.querySelector('h2'); const st = h ? h.textContent.replace(/^\d+/, '').trim() : '';
      return [...sec.querySelectorAll('.oc-card[id], #c-map')].filter((c) => !['c-note', 'c-phase'].includes(c.id) && !(c.id !== 'c-map' && c.querySelector('#c-map')))
        .map((c) => ({ id: c.id, section: st, title: (c.querySelector('h3') || {}).textContent || '' }));
    }));
    const done = [];
    for (const it of list) {
      const e = await p.$('#' + it.id); if (!e) continue;
      await e.scrollIntoViewIfNeeded(); await p.waitForTimeout(300);
      const file = `card-${it.id.replace(/^c-/, '')}.png`;
      await e.screenshot({ path: `${out}/${file}` });
      done.push({ ...it, file });
    }
    require('fs').writeFileSync(`${out}/shots.json`, JSON.stringify(done, null, 1));
    await b.close(); return;
  }
  for (const [sel, name] of [['#c-map', 'map'], ['#c-rent', 'rent'], ['#c-vac', 'vac']]) {
    const e = await p.$(sel);
    if (!e) continue;
    await e.scrollIntoViewIfNeeded();
    await p.waitForTimeout(300);
    await e.screenshot({ path: `${out}/${name}.png` });
  }
  await b.close();
})();
