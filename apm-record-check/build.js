// Builds record-check.html (one self-contained file) from src/.  node build.js
// No packages needed. The built file is committed so people can use it without Node.
const fs = require('fs'), path = require('path');
const r = (p) => fs.readFileSync(path.join(__dirname, p), 'utf8');
const pkg = JSON.parse(r('package.json'));
const parts = {
  CSS: r('src/styles.css'),
  XLSX: r('lib/xlsx.full.min.js'),
  ENGINE: r('src/engine.js'),
  UI: r('src/ui.js'),
  LOGO: 'data:image/png;base64,' + fs.readFileSync(path.join(__dirname, 'src/brand/apm-logo.png')).toString('base64'),
  BUILD: 'Record Check version ' + pkg.version + '.'
};
for (const k of ['XLSX', 'ENGINE', 'UI']) if (/<\/script/i.test(parts[k])) throw new Error(k + ' contains a closing script tag');
const html = r('src/page.html').replace(/\{\{(\w+)\}\}/g, (m, k) => { if (!(k in parts)) throw new Error('unknown part ' + k); return parts[k]; });
fs.writeFileSync(path.join(__dirname, 'record-check.html'), html);
// index.html is the same page, so a GitHub Pages site opens the tool at its root address.
fs.writeFileSync(path.join(__dirname, 'index.html'), html);
console.log('record-check.html', Math.round(html.length / 1024), 'KB');
