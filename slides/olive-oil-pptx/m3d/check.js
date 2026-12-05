const { chromium } = require('playwright'); const fs = require('fs');
(async () => {
  const b = await chromium.launch({ args: ['--use-gl=angle', '--use-angle=swiftshader', '--enable-unsafe-swiftshader'] });
  const p = await b.newPage(); p.on('pageerror', e => console.log('ERR', e.message));
  await p.goto('http://127.0.0.1:8765/m3d/check.html'); await p.waitForFunction('window.READY === true');
  const keys = ['branch','olives','drought','combo','sd2','sd4','gauge','farm','drop'], fr = [0, 0.35, 0.7, 1];
  let i = 0;
  for (const k of keys) { const r = await p.evaluate(([k, fr]) => window.shot(k, fr), [k, fr]); console.log(k, 'tracks', r.tracks, 'skins', r.skins);
    r.out.forEach((d, j) => fs.writeFileSync(`m3d/chk_${String(i).padStart(2,'0')}_${j}.png`, Buffer.from(d.split(',')[1], 'base64'))); i++; }
  await b.close();
})();
