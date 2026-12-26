'use strict';
const crypto = require('node:crypto');
const fs = require('node:fs');
const semver = require('semver');
const supported = v => typeof v === 'string' && /^\d+\.\d+\.\d+(-(rc|beta)\.[1-9]\d*)?$/.test(v) && semver.valid(v) === v;
function select(releases, current, channel) {
  return releases.filter(r => r.draft === false && r.published_at && r.tag_name?.startsWith('v'))
    .map(r => ({version:r.tag_name.slice(1), pre:r.prerelease}))
    .filter(({version:v,pre}) => supported(v) && pre === !!semver.prerelease(v) &&
      (!pre || channel === 'test') && semver.gt(v,current))
    .sort((a,b)=>semver.rcompare(a.version,b.version))[0]?.version;
}
function requireValid(ok) {
  if (!ok) throw new Error('更新验证失败');
}
function filename(v,a) {
  requireValid(supported(v) && ['arm64','x64'].includes(a));
  return 'Smart-Delivery-Note-Label-Generator-Setup-'+v+'-'+a+'.exe';
}
function verifyManifest(envelope, config, version, arch) {
  const {payload, signature} = envelope;
  requireValid(typeof payload === 'string' && config.keys.some(key=>{
    const pub = crypto.createPublicKey(key);
    return pub.asymmetricKeyType === 'ed25519' &&
      crypto.verify(null,Buffer.from(payload),pub,Buffer.from(signature,'base64'));
  }));
  const m = JSON.parse(payload);
  requireValid(m.version === version && m.arch === arch && m.repository === config.repository &&
    m.name === filename(version,arch) && Number.isSafeInteger(m.size) && m.size > 0 &&
    /^[a-f0-9]{64}$/.test(m.sha256) && /^[A-Za-z0-9+/]{86}==$/.test(m.sha512) &&
    typeof m.notes === 'string' && m.notes.length <= 10000);
  return m;
}
async function digest(file) {
  const a=crypto.createHash('sha256'), b=crypto.createHash('sha512');
  let size=0;
  for await (const chunk of fs.createReadStream(file)) {
    a.update(chunk); b.update(chunk); size+=chunk.length;
  }
  return {size,sha256:a.digest('hex'),sha512:b.digest('base64')};
}
async function verifyFile(file,m) {
  requireValid(fs.lstatSync(file).isFile());
  const d=await digest(file);
  requireValid(d.size===m.size && d.sha256===m.sha256 && d.sha512===m.sha512);
}
function info(m) {
  return {version:m.version,files:[{url:m.name,size:m.size,sha512:m.sha512}],path:m.name,sha512:m.sha512};
}
module.exports={select,filename,verifyManifest,verifyFile,digest,info,supported,requireValid};
