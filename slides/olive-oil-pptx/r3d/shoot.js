const { chromium } = require('playwright');
const fs = require('fs');
(async () => {
  const b = await chromium.launch({ args: ['--use-gl=angle', '--use-angle=swiftshader', '--enable-unsafe-swiftshader', '--allow-file-access-from-files'] });
  const jobs = (process.argv[2] || 'hero,heroLight,drop,bars,gauge').split(',');
  const size = { hero: [2400, 1800], heroLight: [2400, 1800], drop: [1600, 1800], bars: [2600, 1700], gauge: [2200, 1500] };
  for (const s of jobs) {
    const p = await b.newPage();
    p.on('console', m => console.log(s, m.text())); p.on('pageerror', e => console.log(s, 'ERR', e.message));
    const [w, h] = size[s];
    await p.goto(`file://${__dirname}/render.html?scene=${s}&w=${w}&h=${h}`);
    await p.waitForFunction('window.DONE === true', null, { timeout: 120000 });
    const data = await p.evaluate(() => document.querySelector('canvas').toDataURL('image/png'));
    fs.writeFileSync(`${__dirname}/${s}.png`, Buffer.from(data.split(',')[1], 'base64'));
    console.log('ok', s); await p.close();
  }
  await b.close();
})();
