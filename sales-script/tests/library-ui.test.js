const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const L = require('../logic.js');

const window = { SalesLogic: L };
const source = fs.readFileSync(require.resolve('../app.js'), 'utf8')
  .replace('  boot().catch(renderError);', '  Object.assign(window, { versionDiffHtml, pickContent });');
vm.runInNewContext(source, { window, document: { addEventListener() {} } });

test('没有训练营字段的历史版本显示为 AI 编程，显式补上相同训练营不算内容修改', () => {
  const old = { scene: '试学', reply: '原话' };
  assert.match(window.versionDiffHtml(null, old), /适用训练营<\/div><div class="diff">AI编程训练营/);
  assert.match(window.versionDiffHtml(old, { ...old, camp: 'ai' }), /内容没变/);
  const diff = window.versionDiffHtml(old, { ...old, camp: 'general' });
  assert.match(diff, /<del>AI编程训练营<\/del> → <ins>通用<\/ins>/);
});

test('保存导入条目保留人工所选训练营，部分编辑预填只拷贝给出的字段', () => {
  const row = { scene: '试学', camp: 'python', _on: true };
  assert.deepEqual({ ...window.pickContent(row) }, { scene: '试学', camp: 'python' });
  const draft = { ...row, ...window.pickContent({ reply: '修改后的话术' }) };
  assert.equal(draft.camp, 'python');
});
