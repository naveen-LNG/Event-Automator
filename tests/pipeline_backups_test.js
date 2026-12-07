// pipelineBackups: read-only report of which pipeline steps Undo can restore.
//   node tests/pipeline_backups_test.js
const fs = require('fs'), os = require('os'), path = require('path'), assert = require('assert');
const { pipelineBackups } = require('../lib/pipeline_backups');

const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'ea_backups_'));
try {
  const logDir = path.join(tmp, 'log'), protoDir = path.join(tmp, 'protocol');
  fs.mkdirSync(logDir); fs.mkdirSync(protoDir);

  // no undo log, no .bak: nothing to undo
  let r = pipelineBackups(logDir, protoDir);
  assert.ok(r.success);
  assert.deepStrictEqual(Object.keys(r.steps).sort(), ['1', '20']);
  assert.strictEqual(r.steps['1'].exists, false);

  const bak = path.join(protoDir, 'storagedata.proto.bak');
  const edited = path.join(tmp, '0_events.xlsx');
  fs.writeFileSync(bak, 'x'); fs.writeFileSync(edited, 'y');
  const undo = {
    0: { created: [bak], modified: [] },
    9: { created: [], modified: [{ orig: 'events.xlsx', backup: edited }] },
    12: { created: [path.join(tmp, 'gone.bak')], modified: [] }   // backup already removed
  };
  fs.writeFileSync(path.join(logDir, 'undo_log.json'), JSON.stringify(undo));
  const before = fs.readFileSync(path.join(logDir, 'undo_log.json'), 'utf-8');

  r = pipelineBackups(logDir, protoDir);
  assert.strictEqual(r.steps['0'].exists, true);
  assert.strictEqual(r.steps['1'].exists, true);       // ProtoToLua reverts from step 0's .bak
  assert.strictEqual(r.steps['9'].exists, true);
  assert.ok(r.steps['9'].mtime > 0);
  assert.strictEqual(r.steps['12'].exists, false);
  assert.strictEqual(r.steps['20'].exists, false);     // coder_convert has no revert
  assert.strictEqual(fs.readFileSync(path.join(logDir, 'undo_log.json'), 'utf-8'), before);   // read-only

  fs.writeFileSync(path.join(logDir, 'undo_log.json'), '{oops');
  assert.strictEqual(pipelineBackups(logDir, protoDir).success, false);
  console.log('pipeline_backups test OK');
} finally {
  fs.rmSync(tmp, { recursive: true, force: true });
}
