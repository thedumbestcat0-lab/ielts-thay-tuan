const { chromium } = require('playwright'); const fs = require('fs'); const path = require('path');
// key: [aspect (w/h of the slide frame), rotation degrees x,y,z]
const SPEC = {
  branch: [8.1 / 6.7, [8, -12, 0]], olives: [6.2 / 6.9, [28, 0, 0]], drought: [6.3 / 6.2, [12, -20, 0]], combo: [8.6 / 5.5, [10, -14, 0]],
  sd2: [6.8 / 6.7, [6, -16, 0]], sd4: [6.6 / 6.7, [6, 16, 0]], gauge: [6.2 / 6.0, [10, -12, 0]], farm: [6.3 / 6.6, [12, -20, 0]], drop: [1, [6, 0, 0]],
};
(async () => {
  const out = path.join(__dirname, 'out2'); fs.mkdirSync(out, { recursive: true });
  const b = await chromium.launch({ args: ['--use-gl=angle', '--use-angle=swiftshader', '--enable-unsafe-swiftshader'] });
  const p = await b.newPage(); p.on('pageerror', e => console.log('ERR', e.message)); p.on('console', m => { if (m.type() === 'error') console.log('console', m.text()); });
  await p.goto('http://127.0.0.1:8765/m3d/models.html'); await p.waitForFunction('window.READY === true', null, { timeout: 120000 });
  const meta = {};
  for (const k of (process.argv[2] ? process.argv[2].split(',') : Object.keys(SPEC))) {
    const [aspect, rot] = SPEC[k];
    const r = await p.evaluate(([k, a, rot]) => window.makeSkinned(k, a, rot), [k, aspect, rot]);
    fs.writeFileSync(path.join(out, k + '.glb'), Buffer.from(r.glb, 'base64'));
    fs.writeFileSync(path.join(out, k + '.png'), Buffer.from(r.poster.split(',')[1], 'base64'));
    meta[k] = { bounds: r.bounds, length: r.length, loop: r.loop, rot: [0, 0, 0], bakedRot: rot, aspect, cameraZ: r.cameraZ, bones: r.bones };
    console.log('ok', k, (Buffer.from(r.glb, 'base64').length / 1024).toFixed(0) + ' KB', r.length + 'ms');
  }
  const mf = path.join(out, 'meta.json'); const old = fs.existsSync(mf) ? JSON.parse(fs.readFileSync(mf)) : {};
  fs.writeFileSync(mf, JSON.stringify(Object.assign(old, meta), null, 1));
  await b.close();
})();
