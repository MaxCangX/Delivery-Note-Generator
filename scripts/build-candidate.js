'use strict';

const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');
const { build, Platform, Arch } = require('electron-builder');
const { version: stableVersion } = require('../package.json');

const root = path.resolve(__dirname, '..');

async function main() {
  const version = process.argv[2];
  const match = /^(\d+\.\d+\.\d+)-rc\.([1-9]\d{0,4})$/.exec(version ?? '');
  if (!match || Number(match[2]) > 65535) throw new Error('请输入 Windows 候选版本，例如 1.1.1-rc.2。');
  const current = stableVersion.split('.').map(Number);
  const next = match[1].split('.').map(Number);
  const changed = next.findIndex((part, index) => part !== current[index]);
  if (changed === -1 || next[changed] < current[changed] || next.some(part => part > 65535)) {
    throw new Error('候选版的基础版本必须高于当前版本，并符合 Windows 版本号范围。');
  }
  const git = (...args) => execFileSync('git', args, { cwd: root, encoding: 'utf8' }).trim();
  if (git('status', '--porcelain')) throw new Error('请先提交构建源代码。');
  const buildCommit = git('rev-parse', 'HEAD');
  const output = path.join(root, 'release', version);
  if (fs.existsSync(output)) throw new Error(`候选版目录已存在，保留历史产物。 ${output}`);
  const electronDist = process.env.DELIVERY_ELECTRON_DIST;
  for (const architecture of [Arch.arm64, Arch.x64]) {
    await build({
      projectDir: root,
      targets: Platform.WINDOWS.createTarget(['nsis'], architecture),
      publish: 'never',
      config: {
        directories: { output },
        extraMetadata: { version, buildCommit },
        buildNumber: match[2],
        ...(electronDist ? { electronDist } : {})
      }
    });
  }
  execFileSync(process.execPath, [path.join(__dirname, 'verify-release.js'), version, output, buildCommit], { cwd: root, stdio: 'inherit' });
  const checksums = fs.readFileSync(path.join(output, 'SHA256SUMS.txt'), 'utf8').trim().split('\n');
  const artifacts = checksums.map(line => {
    const [sha256, name] = line.split('  ');
    const file = path.join(output, name);
    return {
      architecture: name.endsWith('-arm64.exe') ? 'arm64' : 'x64',
      file, bytes: fs.statSync(file).size, sha256,
      installTest: '未验证', upgradeTest: '未验证'
    };
  });
  fs.writeFileSync(path.join(output, 'manifest.json'), JSON.stringify({
    version, buildCommit, builtAt: new Date().toISOString(), status: '测试候选版', artifacts
  }, null, 2) + '\n');
}

main().catch(error => {
  console.error(error.message);
  process.exitCode = 1;
});
