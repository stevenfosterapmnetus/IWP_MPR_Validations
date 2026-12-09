// Builds tests/out/record-check.test.html: the real page plus a script that drops the sample files on it.
// The samples stay on this computer (samples/ and tests/out/ are git-ignored).  node tests/make-test-page.js
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..');
const b64 = (f) => fs.readFileSync(path.join(root, 'samples', f)).toString('base64');
const fx = { A: { name: 'IWP_Examples.xlsx', b64: b64('IWP_Examples.xlsx') }, B: { name: 'pbi_hmis_test.csv', b64: b64('pbi_hmis_test.csv') }, C: { name: 'IWP_HMIS_Export.xlsx', b64: b64('IWP_HMIS_Export.xlsx') } };
const drop = `<script>
window.__dropFixture = function (which) {
  var f = ${JSON.stringify(fx)}[which], bin = atob(f.b64), u = new Uint8Array(bin.length);
  for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
  var dt = new DataTransfer(); dt.items.add(new File([u], f.name));
  document.querySelector('[data-drop="' + (which === 'C' ? 'B' : which) + '"]').dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true }));
};
</script></body>`;
const page = fs.readFileSync(path.join(root, 'record-check.html'), 'utf8'), at = page.lastIndexOf('</body>');
const html = page.slice(0, at) + drop + page.slice(at + 7);
fs.writeFileSync(path.join(__dirname, 'out', 'record-check.test.html'), html);
console.log('ok');
