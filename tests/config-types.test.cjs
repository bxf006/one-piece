const { test } = require('node:test');
const assert = require('node:assert/strict');
const C = require('../src/core.js');
const S = require('../src/sheet-reader.js');

test('editable header regex supports captures, flags, disabled rules and literal replacement text', () => {
  assert.equal(C.normalizeHeader('HPODU/设备/告警1 (ID 34000) [1]'), '告警1[1]');
  const rule = { enabled: true, pattern: '^.*?/([^/]+?)\\s*\\(.*?\\)\\s*\\[(.*?)\\]$', flags: 'i', replacement: '$2:$1' };
  assert.equal(C.normalizeHeader('设备/温度 (ID 2) [℃]', rule), '℃:温度');
  const global = C.createHeaderFormatter({ enabled: true, pattern: 'a', flags: 'gi', replacement: 'B' });
  assert.equal(global('AaA'), 'BBB'); assert.equal(global('AaA'), 'BBB');
  assert.equal(C.normalizeHeader('  普通标题  ', rule), '普通标题');
  assert.equal(C.normalizeHeader('设备/温度 (ID 2) [℃]', { ...rule, enabled: false }), '设备/温度 (ID 2) [℃]');
  assert.equal(C.normalizeHeader('温度', { ...rule, pattern: '^.*$', replacement: '' }), '温度');
  assert.equal(C.normalizeHeader('温度', { ...rule, pattern: '^.*$', replacement: '<b>$&</b>' }), '<b>温度</b>');
});

test('invalid regex and flags are rejected before any header changes', () => {
  for (const value of [null, {}, { ...C.DEFAULT_HEADER_RULE, pattern: '(' }, { ...C.DEFAULT_HEADER_RULE, flags: 'gg' }, { ...C.DEFAULT_HEADER_RULE, flags: 'x' }, { ...C.DEFAULT_HEADER_RULE, pattern: '' }, { ...C.DEFAULT_HEADER_RULE, replacement: 1 }]) assert.throws(() => C.validateHeaderRule(value));
});

test('renaming always uses original headers and preserves rows, duplicates, numeric data and source identities', () => {
  const wb = S.readPasted('时间\t设备/温度 (ID 1) [℃]\t设备/压力 (ID 2) [bar]\t设备/温度 (ID 1) [℃]\n2\t20\t1\t21\n0\t30\t2\t31');
  const original = C.readSheet(wb, '粘贴数据', S);
  const rule = { enabled: true, pattern: '^.*$', flags: '', replacement: '同名' };
  const renamed = C.renameHeaders(original, rule);
  assert.equal(renamed.rows, original.rows);
  assert.deepEqual(renamed.series.map(s => [s.name, s.occurrence]), [['同名',1],['同名',2],['同名',3]]);
  assert.deepEqual(renamed.series.map(s => [s.sourceName,s.sourceOccurrence,s.column,s.min,s.max]), original.series.map(s => [s.sourceName,s.sourceOccurrence,s.column,s.min,s.max]));
  const restored = C.renameHeaders(renamed, C.DEFAULT_HEADER_RULE);
  assert.deepEqual(restored, original);
  assert.equal(C.renameHeaders(renamed, rule).series[0].name, '同名');
  assert.deepEqual(C.readSheet(wb,'粘贴数据',S,'auto',rule), renamed);
});

test('base profiles combine axes, header rules and mean precision while selection fields remain separate', () => {
  const base = C.validateProfile({schema:'curve-viewer',version:2,type:'base',name:'设备',...C.getDefaults('base')});
  const selection = {schema:'curve-viewer',version:2,type:'selection',name:'设备',selectedSeries:[{name:'压力',occurrence:1,sourceName:'原始压力',sourceOccurrence:1,color:'#123456'}],seriesAxes:[{name:'压力',occurrence:1,sourceName:'原始压力',sourceOccurrence:1,axisId:'small'}]};
  assert.deepEqual(C.validateProfile(base),base); assert.deepEqual(C.validateProfile(selection),selection);
  assert.equal(base.averageDecimals,3); assert.ok(base.headerRule); assert.ok(base.axisRegions); assert.equal(base.selectedSeries,undefined);
  for(const field of ['timeMode','axisLimits','axisRegions','headerRule','averageDecimals']) assert.throws(()=>C.validateProfile({...selection,[field]:base[field]}),/混入/);
  for(const field of ['selectedSeries','seriesAxes']) assert.throws(()=>C.validateProfile({...base,[field]:[]}),/混入/);
  assert.throws(()=>C.validateProfile({...selection,selectedSeries:[{name:'压力',occurrence:1,sourceName:'原始压力',sourceOccurrence:0}]}),/原始列名/);
  assert.throws(()=>C.validateProfile({...base,type:'axes'})); assert.throws(()=>C.validateProfile({...base,type:'regex'})); assert.throws(()=>C.validateProfile({...base,version:1}));
});

test('mean precision is an explicit validated base field and controls fixed decimal display only', () => {
  const base = {schema:'curve-viewer',version:2,type:'base',name:'精度',...C.getDefaults('base')};
  for(const digits of [0,1,3,12]) assert.equal(C.validateProfile({...base,averageDecimals:digits}).averageDecimals,digits);
  for(const invalid of [undefined,null,'3',-1,13,1.5,Infinity]) assert.throws(()=>C.validateProfile({...base,averageDecimals:invalid}),/小数位/);
  assert.equal(C.formatAverage(1), '1.000'); assert.equal(C.formatAverage(1/3), '0.333'); assert.equal(C.formatAverage(1.23456,2),'1.23');
  assert.equal(C.formatAverage(1.9,0),'2'); assert.equal(C.formatAverage(0,3),'0.000'); assert.equal(C.formatAverage(null,3),'—');
  assert.equal(C.formatNumber(1),'1');
});

test('same names are permitted across base and selection but rejected within one category', () => {
  const base = C.validateProfile({schema:'curve-viewer',version:2,type:'base',name:'设备',...C.getDefaults('base')});
  const selection = {schema:'curve-viewer',version:2,type:'selection',name:'设备',selectedSeries:[],seriesAxes:[]};
  assert.deepEqual(C.validateProfiles([base,selection]),[base,selection]); assert.throws(()=>C.validateProfiles([base,base]),/重复/);
});
