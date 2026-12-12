// Syntax check before pushing: Code.gs, the inline <script> in Index.html, and appsscript.json.
// Run with: npm run check
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

let failed = false;
const ok = (msg) => console.log('  ✓ ' + msg);
const fail = (msg, err) => { failed = true; console.error('  ✗ ' + msg + '\n    ' + err.message); };

function compile(code, name) {
  try { new vm.Script(code, { filename: name }); ok(name); }
  catch (err) { fail(name, err); }
}

console.log('Checking project files…');

compile(readFileSync('src/Code.gs', 'utf8'), 'src/Code.gs');

const html = readFileSync('src/Index.html', 'utf8');
const inline = [...html.matchAll(/<script(?![^>]*\bsrc=)[^>]*>([\s\S]*?)<\/script>/gi)].map((m) => m[1]);
if (!inline.length) fail('src/Index.html', new Error('no inline <script> found'));
inline.forEach((code, i) => compile(code, `src/Index.html <script #${i + 1}>`));

try {
  const manifest = JSON.parse(readFileSync('src/appsscript.json', 'utf8'));
  if (manifest.runtimeVersion !== 'V8') throw new Error('runtimeVersion must be "V8"');
  ok('src/appsscript.json');
} catch (err) { fail('src/appsscript.json', err); }

if (failed) { console.error('\nCheck failed. Fix the errors above before pushing.'); process.exit(1); }
console.log('\nAll good.');
