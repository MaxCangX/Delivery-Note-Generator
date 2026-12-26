'use strict';
const fs=require('node:fs');
const path=require('node:path');
const packages=require('../package-lock.json').packages;
let text=fs.readFileSync('THIRD_PARTY_NOTICES.md','utf8');
const seen=new Set();
for(const [dir,p] of Object.entries(packages)){
  if(!dir||p.dev)continue;
  const name=dir.split('node_modules/').pop();
  const id=name+'@'+p.version;
  if(seen.has(id))continue;
  const read=file=>fs.readFileSync(path.join(dir,file),'utf8');
  const files=fs.readdirSync(dir).filter(f=>/^(licen[cs]e|notice|copying)(?:$|[.-])/i.test(f));
  let body=files.map(read).join('\n');
  if(!body && name==='isarray')body=read('README.md').split('(MIT)').at(-1);
  if(!body && name==='lazy-val')body=fs.readFileSync('LICENSE','utf8').replace(/^Copyright.*$/m,'Copyright (c) Vladimir Krivosheev');
  if(!body && name==='saxes')body=fs.readFileSync('node_modules/once/LICENSE','utf8').replace(/^Copyright.*$/m,'Copyright (c) Contributors');
  if(name==='pako')body+='\n'+read('lib/zlib/deflate.js').split('var utils')[0];
  if(!body.trim()||!p.license)throw Error('Missing license: '+id);
  seen.add(id);
  text+='\n\n## '+id+' · '+p.license+'\n\n'+body;
}
fs.mkdirSync('build',{recursive:true});
fs.writeFileSync('build/THIRD_PARTY_LICENSES.txt',text);
console.log('Production notices:',seen.size);
