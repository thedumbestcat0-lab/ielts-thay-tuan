const { chromium } = require('playwright'); const fs = require('fs');
const size = { cover: [2667, 1500], finale: [2667, 1500], olives: [1600, 1800], drought: [1600, 1800], combo: [1720, 1120], sd2a: [1520, 1500], sd2b: [1520, 1500], sd4a: [1520, 1500], sd4b: [1520, 1500], gauge: [1600, 1800], farm: [1600, 1800] };
(async () => {
  const b = await chromium.launch({ args: ['--use-gl=angle', '--use-angle=swiftshader', '--enable-unsafe-swiftshader', '--allow-file-access-from-files'] });
  for (const s of (process.argv[2] ? process.argv[2].split(',') : Object.keys(size))) {
    const p = await b.newPage(); p.on('pageerror', e => console.log(s, 'ERR', e.message));
    const [w, h] = size[s];
    await p.goto(`file://${__dirname}/render2.html?scene=${s}&w=${w}&h=${h}`);
    await p.waitForFunction('window.DONE === true', null, { timeout: 180000 });
    const data = await p.evaluate(() => document.querySelector('canvas').toDataURL('image/jpeg', 0.92));
    fs.writeFileSync(`${__dirname}/m_${s}.jpg`, Buffer.from(data.split(',')[1], 'base64')); console.log('ok', s); await p.close();
  }
  await b.close();
})();
