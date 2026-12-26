'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { describe, test } = require('node:test');
const root = path.resolve(__dirname, '..');
const pkg = require('../package.json');

describe('Phase 9 Windows release configuration', () => {
  test('uses production identity and version', () => {
    assert.equal(pkg.version, '1.1.0');
    assert.equal(pkg.build.productName, '标签与送货单生成器');
    assert.equal(pkg.build.appId, 'com.smartdelivery.notelabelgenerator');
  });

  test('builds assisted per-user NSIS installers for both architectures', () => {
    assert.equal(pkg.build.nsis.oneClick, false);
    assert.deepEqual(pkg.build.nsis.installerLanguages, ['zh_CN']);
    assert.equal(pkg.build.nsis.language, '2052');
    assert.equal(pkg.build.nsis.perMachine, false);
    assert.equal(pkg.build.nsis.allowToChangeInstallationDirectory, true);
    assert.deepEqual(pkg.build.win.target[0].arch, ['x64', 'arm64']);
  });

  test('retains user data on uninstall and separates development data', () => {
    assert.equal(pkg.build.nsis.deleteAppDataOnUninstall, false);
    const main=fs.readFileSync(path.join(root,'src','main','main.js'),'utf8');
    assert.match(main,/app\.isPackaged \? legacyProfile/);
    assert.match(main,/Development/);
    assert.match(main,/app\.getPath\('userData'\)/);
  });

  test('packages only reviewed application sources in ASAR', () => {
    assert.equal(pkg.build.asar, true);
    assert.ok(pkg.build.files.includes('src/**/*'));
    assert.ok(!pkg.build.files.some(entry=>entry.includes('examples')));
    assert.ok(!pkg.build.files.some(entry=>entry.includes('test/fixtures')));
  });

  test('ships an original application icon and leaves signing unconfigured', () => {
    const { PNG } = require('pngjs');
    const icon = PNG.sync.read(fs.readFileSync(path.join(root, 'assets', 'app-icon.png')));
    assert.equal(icon.width, 512);
    assert.equal(icon.height, 512);
    assert.equal(pkg.build.nsis.installerIcon, 'assets/app-icon.ico');
    assert.equal(pkg.build.nsis.uninstallerIcon, pkg.build.nsis.installerIcon);
    assert.equal(pkg.build.win.icon, pkg.build.nsis.installerIcon);
    for (const pixel of [0, 511, 511*512, 512*512-1]) assert.equal(icon.data[pixel*4+3], 0);
    const ico = fs.readFileSync(path.join(root, pkg.build.win.icon));
    assert.equal(ico.readUInt16LE(2), 1);
    const sizes = [16, 24, 32, 48, 64, 128, 256];
    assert.equal(ico.readUInt16LE(4), sizes.length);
    sizes.forEach((size, i) => {
      const entry = 6 + 16*i;
      assert.equal(ico[entry] || 256, size);
      assert.equal(ico[entry+1] || 256, size);
      assert.equal(ico.readUInt16LE(entry+6), 32);
      assert.ok(ico.readUInt32LE(entry+12) + ico.readUInt32LE(entry+8) <= ico.length);
    });
    assert.equal(pkg.build.cscLink,undefined);
  });
});
