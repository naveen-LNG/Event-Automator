// Read-only: which Event Pipeline steps have something for Undo to restore.
// Mirrors event_pipeline.revert_step (undo_log.json) and protoToLua's .proto.bak use.
const fs = require('fs');
const path = require('path');

function mtimeOf(p) {
  try { return fs.statSync(p).mtimeMs; } catch (e) { return null; }
}

// logDir holds undo_log.json; protoDir is develop/protocol. Keys are 0-based step indices.
function pipelineBackups(logDir, protoDir) {
  const logPath = path.join(logDir, 'undo_log.json');
  let undo = {};
  if (fs.existsSync(logPath)) {
    try { undo = JSON.parse(fs.readFileSync(logPath, 'utf-8')) || {}; }
    catch (e) { return { success: false, error: `undo_log.json unreadable: ${e.message}`, logPath, steps: {} }; }
  }
  const steps = {};
  for (const [key, entry] of Object.entries(undo)) {
    // revert_step restores modified[].backup and deletes/restores created[] paths
    const files = [
      ...((entry && entry.modified) || []).filter(m => m && typeof m === 'object').map(m => m.backup),
      ...((entry && entry.created) || [])
    ].filter(f => typeof f === 'string' && mtimeOf(f) !== null);
    const times = files.map(mtimeOf);
    steps[key] = { exists: files.length > 0, mtime: times.length ? Math.max(...times) : null, files };
  }
  // Step 1 (ProtoToLua) reverts from step 0's *.proto.bak; without one it re-runs on the live protos.
  let baks = [];
  try { baks = fs.readdirSync(protoDir).filter(f => f.endsWith('.proto.bak')).map(f => path.join(protoDir, f)); } catch (e) { /* no protocol dir */ }
  steps['1'] = { exists: baks.length > 0, mtime: baks.length ? Math.max(...baks.map(mtimeOf)) : null, files: baks };
  // Step 20 (coder_convert) has no revert.
  steps['20'] = { exists: false, mtime: null, files: [] };
  return { success: true, logPath, steps };
}

module.exports = { pipelineBackups };
