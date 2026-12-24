// Run with Node.js after building src/RoundTrip in Debug, or pass a packaged EXE.
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {mkdtempSync, readFileSync, rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {fileURLToPath} from 'node:url';
import {runInNewContext} from 'node:vm';

const root = fileURLToPath(new URL('../', import.meta.url));
const folder = mkdtempSync(join(tmpdir(), 'lint-counts-'));
try {
  const html = join(folder, 'report.html');
  const cli = process.argv[2] ? [process.argv[2]] :
    ['dotnet', join(root, 'src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll')];
  const output = execFileSync(cli[0], [...cli.slice(1), 'lint',
    join(root, 'tools/windows/pump.docx'), '--report', html],
    {encoding: 'utf8', env: {...process.env, ROUNDTRIP_STYLES: ''}});
  const report = readFileSync(html, 'utf8');
  assert.match(output, /0 errors \| 1 warning \| 0 informational/);
  assert.match(report, /0 errors • 1 warning • 0 informational/);

  // Exercise the generated filter against two rows and a changing search.
  const rows = ['pump', 'motor'].map(textContent => ({textContent, className: 'Warning'}));
  const group = {querySelectorAll: () => rows, querySelector: () => ({textContent: 'Procedure'})};
  const search = {value: ''}, count = {}, level = {textContent: 'All'};
  assert.match(report, /data-level='Warning'[^>]*>DOCX201<\/button><\/td><td>1<\/td>/);
  const code = {textContent:'DOCX024', dataset:{level:'Warning'}};
  const buttons = ['All','Error','Warning','Info'].map(textContent => ({
    textContent, setAttribute(_, value){ if(value==='true') level.textContent=textContent; }
  }));
  search.focus=()=>{};
  const lookup = {value: 'table 3-17'};
  const tables = [{textContent:'Table 3‑17 Kits'},{textContent:'Table 3-18 Tools'}];
  const document = {
    querySelectorAll: tag => tag === '#inventory tbody tr' ? tables :
      tag === 'main > details' ? [group] :
      tag === 'nav button' ? buttons : tag === 'button[data-level]' ? [code] : [],
    querySelector: tag => tag === 'nav input' ? search : level,
    getElementById: id => id === 'lookup' ? lookup : count
  };
  runInNewContext(report.match(/<script>([\s\S]*?)<\/script>/)[1], {document});
  assert.equal(count.textContent, '2 findings shown');
  lookup.oninput();
  assert.deepEqual(tables.map(t=>t.hidden),[false,true]);
  lookup.value = 'tools';
  lookup.oninput();
  assert.deepEqual(tables.map(t=>t.hidden),[true,false]);
  assert.equal(count.textContent, '2 findings shown');
  search.value = 'pump';
  search.oninput();
  assert.equal(count.textContent, '1 finding shown');
  assert.equal(group.open, true);
  level.textContent = 'Error';
  search.oninput();
  assert.equal(count.textContent, '0 findings shown');
  level.textContent = 'Warning';
  search.oninput();
  assert.equal(count.textContent, '1 finding shown');
  search.value = 'missing';
  search.oninput();
  assert.equal(count.textContent, '0 findings shown');
  rows[0].dataset = {code:'DOCX024'};
  rows[1].dataset = {code:'DOCX104'};
  rows[1].textContent = 'mentions DOCX024';
  rows.push({className:'Error', dataset:{code:'DOCX024'}});
  level.textContent = 'Error';
  code.onclick();
  assert.equal(count.textContent,'1 finding shown');
  assert.deepEqual(rows.map(r=>r.hidden),[false,true,true]);
  buttons[0].onclick();
  assert.equal(count.textContent,'3 findings shown');
  assert.equal(search.value,'');
  console.log('PASS lint summary and filtered counts');
} finally {
  rmSync(folder, {recursive: true, force: true});
}
