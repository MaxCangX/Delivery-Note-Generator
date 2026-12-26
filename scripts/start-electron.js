const { spawn } = require('node:child_process');
const electronPath = require('electron');

// Some development shells set this variable for Electron-based tooling. It
// turns Electron into a plain Node.js process, so never pass it to the app.
const environment = { ...process.env };
delete environment.ELECTRON_RUN_AS_NODE;

const args = process.argv.slice(2);
const qaEntries = new Map([
  ['--qa-diff','scripts/qa-differential.js'],
  ['--qa-updates','scripts/qa-updates.js'],
  ['--qa-phase131', 'scripts/qa-phase131.js'],
  ['--qa-phase121', 'scripts/qa-phase121.js'],
  ['--qa-master', 'scripts/qa-electron.js'],
  ['--qa-restart', 'scripts/qa-electron-restart.js'],
  ['--qa-dynamic', 'scripts/qa-dynamic-ui.js']
]);
const entryPoint = qaEntries.get(args[0]) || '.';
if (entryPoint !== '.') args.shift();
const child = spawn(electronPath, [entryPoint, ...args], {
  env: environment,
  stdio: 'inherit'
});

child.on('error', (error) => {
  console.error(`Unable to start Electron: ${error.message}`);
  process.exitCode = 1;
});

child.on('exit', (code, signal) => {
  if (signal) {
    process.kill(process.pid, signal);
    return;
  }

  process.exitCode = code ?? 1;
});
