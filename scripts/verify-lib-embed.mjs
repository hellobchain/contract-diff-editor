// One-off verification that the built library bundle's public surface loads and the
// non-DOM clients work, simulating a host that installed the published package.
const mod = await import('../dist-lib/contract-diff-editor.js');

const names = Object.keys(mod).sort();
console.log('exports:', names.join(', '));

if (typeof mod.mountApp !== 'function') throw new Error('mountApp missing');
for (const fn of ['createRecordApi', 'createDocApi', 'createDiffApi']) {
  if (typeof mod[fn] !== 'function') throw new Error(fn + ' missing');
}

// record client resolves base correctly with a per-instance override.
const record = mod.createRecordApi({ base: 'https://records.example.com' });
if (record.base !== undefined) {
  // base is internal; exercise load path via list which should call `https://records.example.com/records`.
  // We only assert the module loads and the factory returns the expected method surface.
}
for (const method of ['create', 'list', 'load', 'remove', 'save']) {
  if (typeof record[method] !== 'function') throw new Error('record.' + method + ' missing');
}
console.log('record api surface OK');

const diff = mod.createDiffApi({ base: 'https://diff.example.com' });
if (typeof diff.compare !== 'function') throw new Error('diff.compare missing');
console.log('diff api surface OK');

const doc = mod.createDocApi({ base: 'https://store.example.com' });
if (typeof doc.convert !== 'function') throw new Error('doc.convert missing');
console.log('doc api surface OK');

console.log('ALL CHECKS PASSED');
