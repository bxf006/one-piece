const { test } = require('node:test');
const assert = require('node:assert/strict');
const { IDBFactory } = require('fake-indexeddb');
const R = require('../src/config-store.js');
const C = require('../src/core.js');
const selection = (name, value = '温度') => ({ schema:'curve-viewer',version:2,type:'selection',name,selectedSeries:[{name:value,occurrence:1}],seriesAxes:[] });
const base = (name, fields = {}) => C.validateProfile({schema:'curve-viewer',version:2,type:'base',name,...C.getDefaults('base'),...fields});
const document = (type, configs = []) => ({schema:'curve-viewer-bundle',version:1,type,defaults:C.getDefaults(type),configs});
const fileType = url => url.split('/').at(-1).replace('.json','');

test('IndexedDB persists combined base settings and independent selection choices through update, reopen and deletion', async () => {
  const idb=new IDBFactory(),a=R.create(idb);
  await a.putMany([selection('同名'),base('同名',{averageDecimals:5}),selection('另一个')],true);
  await a.putMany([selection('同名','压力')],true);
  const snapshot=await a.snapshot(); assert.equal(snapshot.configs.length,3); assert.equal(snapshot.configs[0].selectedSeries[0].name,'压力');
  assert.equal(snapshot.configs[1].averageDecimals,5); assert.ok(snapshot.configs[1].headerRule); assert.ok(snapshot.configs[1].axisRegions);
  assert.deepEqual(snapshot.last,{selection:{source:'local',name:'同名'},base:{source:'local',name:'同名'}});
  await a.close(); const b=R.create(idb); assert.deepEqual(await b.snapshot(),snapshot);
  await b.remove('selection','同名'); const after=await b.snapshot();
  assert.deepEqual(after.configs.map(c=>[c.type,c.name]),[['base','同名'],['selection','另一个']]); assert.equal(after.last.selection,undefined); assert.equal(after.last.base.name,'同名'); await b.close();
});

test('different connections update independent records without replacing the whole database', async () => {
  const idb=new IDBFactory(),a=R.create(idb),b=R.create(idb);
  await Promise.all([a.putMany([selection('甲')]),b.putMany([base('乙')])]); await a.putMany([selection('甲','压力')]);
  const rows=(await b.snapshot()).configs; assert.equal(rows.length,2); assert.equal(rows.find(c=>c.name==='乙').averageDecimals,3);
  await a.remove('selection','甲'); assert.equal((await b.snapshot()).configs[0].name,'乙'); await a.close(); await b.close();
});

test('transaction abort leaves no partial base or selection imports and save resolves only on commit', async () => {
  const store=R.create(new IDBFactory()); await store.putMany([selection('已有')]); const before=await store.snapshot();
  const db=await store.open(),transaction=db.transaction.bind(db); let committed=false;
  db.transaction=(names,mode)=>{const tx=transaction(names,mode); if(mode==='readwrite')queueMicrotask(()=>tx.abort()); return tx;};
  await assert.rejects(()=>store.putMany([selection('甲'),base('乙')],true)); await assert.rejects(()=>store.remove('selection','已有'));
  db.transaction=(names,mode)=>{const tx=transaction(names,mode);tx.addEventListener('complete',()=>{committed=true;});return tx;};
  assert.deepEqual(await store.snapshot(),before); await store.putMany([base('正确')]); assert.equal(committed,true);
  const saved=await store.snapshot(); await assert.rejects(()=>store.putMany([selection('不应写入'),{...base('坏精度'),averageDecimals:13}]));
  assert.deepEqual(await store.snapshot(),saved); await store.close();
});

test('cloud and local choices remain distinct and deleted local profiles cannot be reselected', async () => {
  const store=R.create(new IDBFactory()); await store.putMany([selection('同名')],true);
  await store.select('selection',{source:'cloud',name:'同名'}); await store.remove('selection','同名');
  assert.deepEqual((await store.snapshot()).last.selection,{source:'cloud',name:'同名'});
  await assert.rejects(()=>store.select('selection',{source:'local',name:'同名'}));
  await store.putMany([base('规则')],true); assert.equal((await store.snapshot()).last.base.source,'local'); await store.close();
});

test('unavailable IndexedDB fails explicitly without a localStorage replacement', async () => {
  const store=R.create(undefined); await assert.rejects(()=>store.snapshot(),/IndexedDB/); await assert.rejects(()=>store.putMany([selection('配置')]),/IndexedDB/);
});

test('base export contains all combined fields and local profiles with JSON defaults kept separate', () => {
  const input=[selection('曲线'),base('甲',{averageDecimals:2}),base('乙',{averageDecimals:6})],output=R.bundle(input,'base');
  assert.equal(output.filename,'base.json'); assert.deepEqual(JSON.parse(output.text).configs,input.slice(1));
  assert.equal(JSON.parse(output.text).defaults.averageDecimals,3); assert.deepEqual(R.parseBundle(output.text,'base'),input.slice(1));
  assert.deepEqual(R.parseCloudDocument(output.text,'base').defaults,C.getDefaults('base'));
  assert.deepEqual(JSON.parse(R.bundle([],'selection').text).configs,[]);
  assert.throws(()=>R.parseBundle(JSON.stringify([input[1],input[1]])),/重复/);
  assert.throws(()=>R.parseBundle(JSON.stringify([input[1]]),'selection'),/只能包含/);
  assert.throws(()=>R.parseBundle('[]'.repeat(R.MAX_BYTES)),/10 MB/);
});

test('cloud fetch reads only base and selection documents without caching and validates both before applying', async () => {
  const calls=[],items=[base('设备'),selection('曲线')];
  const fetcher=async(url,options)=>{calls.push([url,options]);return{ok:true,status:200,text:async()=>JSON.stringify(document(fileType(url),[items.find(c=>c.type===fileType(url))]))};};
  const loaded=await R.loadCloud(fetcher); assert.deepEqual(loaded.configs,items); assert.deepEqual(loaded.defaults,C.getDefaults());
  assert.deepEqual(calls.map(([url])=>url),['./configs/base.json','./configs/selection.json']); assert.ok(calls.every(([,options])=>options.cache==='no-store'&&!options.method));
  await assert.rejects(()=>R.loadCloud(async()=>({ok:false,status:404})),/HTTP 404/);
  await assert.rejects(()=>R.loadCloud(async()=>({ok:true,status:200,text:async()=>'{bad'})),/JSON/i);
  await assert.rejects(()=>R.loadCloud(async()=>({ok:true,status:200,text:async()=>'[]'})),/defaults/);
  await assert.rejects(()=>R.loadCloud(async url=>({ok:true,status:200,text:async()=>JSON.stringify(document(fileType(url),[selection('错类')]))})),/只能包含/);
});

test('invalid mean precision in either cloud defaults or profiles rejects the entire load', async () => {
  for(const field of ['defaults','configs']) {
    const docs={base:document('base',[base('设备')]),selection:document('selection')};
    if(field==='defaults') docs.base.defaults.averageDecimals=1.5; else docs.base.configs[0].averageDecimals=-1;
    await assert.rejects(()=>R.loadCloud(async url=>({ok:true,status:200,text:async()=>JSON.stringify(docs[fileType(url)])})),/小数位/);
  }
});

test('cloud request errors retain the failed file, resolved URL and original cause', async () => {
  const cause=new TypeError('Failed to fetch');
  await assert.rejects(()=>R.loadCloud(async()=>{throw cause;},'https://example.test/tools/curve/index.html'),error=>{
    assert.equal(error.code,'CLOUD_REQUEST_FAILED');assert.equal(error.cause,cause);assert.equal(error.url,'https://example.test/tools/curve/configs/base.json');assert.match(error.message,/base.json.*网络请求失败/);return true;
  });
  const aborted=new Error('aborted');aborted.name='AbortError';await assert.rejects(()=>R.loadCloud(async()=>{throw aborted;}),/base.json.*取消或超时/);
});

test('root and nested deployments resolve both configuration documents beside the page', async () => {
  for(const url of ['https://example.test/index.html','https://example.test/tools/curve/index.html']) {
    const paths=[];await R.loadCloud(async relative=>{paths.push(new URL(relative,url).pathname);return{ok:true,status:200,text:async()=>JSON.stringify(document(fileType(relative))) };},url);
    assert.deepEqual(paths,['base.json','selection.json'].map(name=>new URL('./configs/'+name,url).pathname));
  }
});
