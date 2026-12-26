'use strict';

const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const { execFileSync } = require('node:child_process');
const asar = require('@electron/asar');
const root = path.resolve(__dirname, '..');
const packageJson = require(path.join(root, 'package.json'));

const [version = packageJson.version, output = packageJson.build.directories.output, buildCommit] = process.argv.slice(2);
const release = path.resolve(root, output);
const sources = buildCommit
  ? execFileSync('git', ['ls-tree', '-r', '--name-only', '-z', buildCommit, '--', 'src'], { cwd: root, encoding: 'utf8' })
    .split('\0').filter(Boolean).map(entry => entry.split('/').join(path.sep))
  : fs.readdirSync(path.join(root, 'src'), { recursive: true, withFileTypes: true }).filter(entry => entry.isFile())
    .map(entry => path.relative(root, path.join(entry.parentPath, entry.name)));
const sourceContents = new Map(sources.filter(entry => !entry.endsWith('.gitkeep')).map(entry => [entry, buildCommit
  ? execFileSync('git', ['show', `${buildCommit}:${entry.split(path.sep).join('/')}`], { cwd: root })
  : fs.readFileSync(path.join(root, entry))]));

const sha256 = file => crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex');
function peMachine(file) {
  const data=fs.readFileSync(file); assert.equal(data.toString('ascii',0,2),'MZ');
  const offset=data.readUInt32LE(0x3c); assert.equal(data.toString('ascii',offset,offset+4),'PE\0\0');
  return data.readUInt16LE(offset+4);
}

assert.equal(packageJson.build.nsis.deleteAppDataOnUninstall,false);
assert.equal(packageJson.build.asar,true);
const lines=[];
for(const [arch,machine] of [['x64',0x8664],['arm64',0xaa64]]){
  const name=`Smart-Delivery-Note-Label-Generator-Setup-${version}-${arch}.exe`,file=path.join(release,name);
  assert.ok(fs.existsSync(file),`${name} is missing`); assert.ok(fs.statSync(file).size>50*1024*1024,`${name} is unexpectedly small`);
  assert.equal(peMachine(file),0x014c,`${name} NSIS launcher architecture mismatch`);
  const unpacked=path.join(release,arch==='x64'?'win-unpacked':'win-arm64-unpacked','SmartDelivery.exe');
  assert.ok(fs.existsSync(unpacked),`${arch} app is missing`); assert.equal(peMachine(unpacked),machine,`${arch} app architecture mismatch`);
  const archive = path.join(path.dirname(unpacked), 'resources', 'app.asar');
  assert.ok(fs.existsSync(archive), `${arch} app.asar is missing`);
  const metadata = JSON.parse(asar.extractFile(archive, 'package.json'));
  assert.equal(metadata.version, version);
  if (buildCommit) assert.equal(metadata.buildCommit, buildCommit);
  for (const [entry, contents] of sourceContents) {
    const normalize = buffer => /\.(js|css|html)$/.test(entry) ? buffer.toString('utf8').replace(/\r\n/g, '\n') : buffer;
    assert.deepEqual(normalize(asar.extractFile(archive, entry)), normalize(contents), `${arch}: ${entry} differs from source`);
  }
  const shipped = asar.listPackage(archive).map(entry => entry.replace(/\\/g, '/'));
  assert.ok(shipped.every(entry => !/^\/src\/.*\.(xlsx|xls|sqlite)$/i.test(entry)), `${arch}: private data in app archive`);
  lines.push(`${sha256(file)}  ${name}`);
}
for(const forbidden of ['delivery-notes.sqlite','.env','test-business-data.xlsx']){
  const hits=fs.readdirSync(release,{recursive:true}).filter(entry=>path.basename(String(entry)).toLowerCase()===forbidden.toLowerCase());
  assert.equal(hits.length,0,`release contains forbidden file ${forbidden}`);
}
fs.writeFileSync(path.join(release,'SHA256SUMS.txt'),`${lines.join('\n')}\n`,'utf8');
console.log(lines.join('\n'));
