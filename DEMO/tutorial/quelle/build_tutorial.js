// Baut die Klick-Tutorials: node build_tutorial.js [Ausgabeordner]
const fs = require('fs'), path = require('path'), { execFileSync } = require('child_process');
const D = __dirname, OUT = process.argv[2] || D;
const tpl = fs.readFileSync(path.join(D, 'template.html'), 'utf8');
const logo = 'data:image/png;base64,' + fs.readFileSync(path.join(D, 'i2d_logo.png')).toString('base64');
const meta = {}; for (const d of ['g', 'b', 'x']) { const m = JSON.parse(fs.readFileSync(path.join(D, d, 'meta.json'))); for (const k in m) meta[d + '/' + k] = m[k]; }
function size(png, webp) {
  if (fs.existsSync(png)) { const b = fs.readFileSync(png); return { w: b.readUInt32BE(16), h: b.readUInt32BE(20) }; }
  const [w, h] = execFileSync('python3', ['-I', '-c', 'import sys;from PIL import Image;print(*Image.open(sys.argv[1]).size)', webp]).toString().trim().split(' ').map(Number); return { w, h };
}
for (const f of ['steps_generator.js', 'steps_browser.js']) {
  const T = require(path.join(D, f)); const imgs = {};
  for (const s of T.steps) {
    const m = meta[s.img];
    if (s.box === 'meta') s.box = m.box || m;      // x/meta.json speichert direkt {x,y,w,h}
    else if (typeof s.box === 'string') s.box = m[s.box];
    if (!imgs[s.img]) {
      const png = path.join(D, s.img + '.png'), webp = path.join(D, s.img + '.webp');
      if (fs.existsSync(png) && (!fs.existsSync(webp) || fs.statSync(webp).mtimeMs < fs.statSync(png).mtimeMs)) execFileSync('python3', ['-I', path.join(D, 'webp.py'), png]);
      imgs[s.img] = { ...size(png, webp), src: 'data:image/webp;base64,' + fs.readFileSync(webp).toString('base64') };
    }
  }
  const { out, ...data } = T;
  const html = tpl.replace(/__TITLE__/g, T.title).replace(/__LOGO__/g, logo)
    .replace('/*__DATA__*/null', JSON.stringify(data)).replace('/*__IMAGES__*/null', JSON.stringify(imgs));
  fs.writeFileSync(path.join(OUT, out), require('../../zaehler.js').einbauen(html)); console.log(out, Math.round(html.length / 1024) + ' KB');
}
