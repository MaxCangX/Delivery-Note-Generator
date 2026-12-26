'use strict';
const fs=require('node:fs');
const path=require('node:path');
const {backup}=require('node:sqlite');
const {execFile}=require('node:child_process');
const {promisify}=require('node:util');

async function snapshot(database,version,space=fs.statfsSync) {
  const db=database.db;
  if (!db || db.isTransaction) throw new Error('数据库正在使用');
  const dir=path.dirname(database.databasePath);
  const stat=space(dir);
  const size=db.prepare('PRAGMA page_size').get().page_size*db.prepare('PRAGMA page_count').get().page_count;
  if (stat.bavail*stat.bsize < size*3+1024**3) throw new Error('磁盘空间不足');
  const folder=fs.mkdtempSync(path.join(dir,'before-update-'));
  const file=path.join(folder,'delivery-notes.sqlite');
  // The original templates, generated workbooks, mappings and snapshots are SQLite BLOBs.
  await backup(db,file);
  const inspection=database.inspectDatabaseFile(file);
  const copy=path.join(folder,'restore-check.sqlite');
  fs.copyFileSync(file,copy,fs.constants.COPYFILE_EXCL);
  const restored=database.inspectDatabaseFile(copy);
  if (inspection.sha256!==restored.sha256 || inspection.schemaVersion!==database.getHealth().schemaVersion)
    throw new Error('备份校验失败');
  fs.unlinkSync(copy);
  const record={version,schemaVersion:inspection.schemaVersion,sha256:inspection.sha256,created:new Date().toISOString()};
  fs.writeFileSync(path.join(folder,'backup.json'),JSON.stringify(record));
  return file;
}

// Hold a Windows deny-write/delete handle from the final hash through CreateProcess.
// Use a fixed command and environment values, never interpolate a path into script text.
async function launch(file,manifest) {
  const script=String.raw`
$ErrorActionPreference='Stop'
$p=$env:OTA_PATH
$f=[IO.File]::Open($p,'Open','Read','Read')
try {
  $hash=[BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($f)).Replace('-','')
  if ($hash -ne $env:OTA_HASH) { throw 'invalid installer' }
  $start=New-Object Diagnostics.ProcessStartInfo
  $start.UseShellExecute=$false
  $start.FileName=$p
  $start.Arguments='--updated /S --force-run'
  if (![Diagnostics.Process]::Start($start)) { throw 'launch failed' }
} finally { $f.Dispose() }
`;
  await promisify(execFile)(path.join(process.env.SystemRoot,'System32','WindowsPowerShell','v1.0','powershell.exe'),
    ['-NoProfile','-NonInteractive','-Command',script],{windowsHide:true,
      env:{...process.env,OTA_PATH:fs.realpathSync.native(file),OTA_HASH:manifest.sha256}});
}
module.exports={snapshot,launch};
