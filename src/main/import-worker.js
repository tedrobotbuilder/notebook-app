'use strict';
// Runs a .one / .onepkg import off the main thread so the app window stays responsive on huge files.
const { parentPort, workerData } = require('worker_threads');
const { importOneFile, importOnepkg } = require('./onestore');

(async () => {
  try {
    const { file, ext } = workerData;
    const res = ext === '.onepkg' ? await importOnepkg(file) : await importOneFile(file);
    parentPort.postMessage({ ok: true, res });
  } catch (err) {
    parentPort.postMessage({ ok: false, error: String(err && err.message ? err.message : err), stack: String(err && err.stack || '') });
  }
})();
