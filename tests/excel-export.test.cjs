const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const S = require('../src/sheet-reader.js');
const C = require('../src/core.js');
const { X, JSZip, excelBook, excelBytes } = require('./excel-fixture.cjs');
const { makePMSD, FILENAME } = require('./pmsd-fixture.cjs');
const open = async (book, options) => X.read(await S.writeExcelFile(book, options), { type:'array', cellNF:true, cellText:false, cellDates:false });

test('Excel export keeps all sheets, original headers, row order, missing cells and original workbook unchanged', async () => {
  const book=await S.readDataFile(await excelBytes('xlsx'),'采样.xlsx');const before=JSON.stringify(book);
  const output=await open(book);assert.deepEqual(output.SheetNames,['说明','运行数据']);
  assert.equal(output.Sheets['运行数据'].B1.v,'HPODU/设备/温度 (ID 34001) [℃]');
  assert.deepEqual(X.utils.sheet_to_json(output.Sheets['运行数据'],{header:1,defval:null}),X.utils.sheet_to_json(book.Sheets['运行数据'],{header:1,defval:null}));
  assert.equal(JSON.stringify(book),before);
});

test('text measurements become Excel numeric cells without treating text as formulas or rounding long text numbers', async () => {
  const book=S.readPasted('时间\t=原始列名\t缺失\t布尔\n2026-12-29 08:00:00.123\t1.23456789012345\t\ttrue\n2026-12-29 08:01:00.456\t12345678901234567\t=1+1\t00123\n2026-12-29 08:02:00.789\t1e-500\t-2.5e2\t0');
  const output=await open(book),sheet=output.Sheets['粘贴数据'];
  assert.equal(sheet.A2.v,'2026-12-29 08:00:00.123');assert.equal(sheet.A2.t,'s');
  assert.equal(sheet.B2.t,'n');assert.equal(sheet.B2.v,1.23456789012345);assert.equal(sheet.C2,undefined);
  for(const address of ['B1','B3','C3','D3','B4'])assert.equal(sheet[address].t,'s');
  assert.equal(sheet.B3.v,'12345678901234567');assert.equal(sheet.D3.v,'00123');assert.equal(sheet.B4.v,'1e-500');
  assert.equal(sheet.C3.v,'=1+1');assert.equal(sheet.C3.f,undefined);assert.equal(sheet.B1.f,undefined);
  assert.equal(sheet.C4.v,-250);assert.equal(sheet.D4.v,0);
});

test('Excel export retains the 1904 calendar and date formats, writes cached formula values only and keeps bool/error cell types', async () => {
  const book=excelBook();book.Workbook={WBProps:{date1904:true}};book.ImportInfo={format:'Excel'};
  const sheet=book.Sheets['运行数据'];sheet.A2.z='yyyy-mm-dd hh:mm:ss.000';sheet.B2={t:'n',v:15,f:'10+5'};sheet.B3={t:'e',v:7};sheet.B4={t:'n',f:'1+2'};sheet.C2={t:'b',v:true};sheet.C3={t:'s',v:'00123'};
  const output=await open(book),exported=output.Sheets['运行数据'];
  assert.equal(output.Workbook.WBProps.date1904,true);assert.equal(exported.A2.v,sheet.A2.v);assert.equal(exported.A2.z,sheet.A2.z);
  assert.equal(exported.B2.v,15);assert.equal(exported.B2.f,undefined);assert.equal(exported.B4,undefined);
  assert.equal(exported.B3.t,'e');assert.equal(exported.C2.t,'b');assert.equal(exported.C2.v,true);assert.equal(exported.C3.v,'00123');
  assert.equal(sheet.B2.f,'10+5');
});

test('CSV, JSON and PMSD loaded data export as readable XLSX with their original timestamps and sample values', async () => {
  for(const [bytes,name] of [[Buffer.from('时间,温度,压力\n0,0,1.4\n2,-18.9,'),'采样.csv'],[Buffer.from(JSON.stringify([{时间:'2026-12-29 08:00:00.125',温度:0,压力:null},{时间:'2026-12-29 08:01:00.750',温度:-20,压力:1.6}])),'采样.json'],[makePMSD({endRecord:true}),FILENAME]]) {
    const book=await S.readDataFile(bytes,name),before=C.readSheet(book,book.SheetNames[0],S),output=await open(book),after=C.readSheet(output,output.SheetNames[0],S);
    assert.deepEqual(after.rows.map(r=>[r.x,r.values]),before.rows.map(r=>[r.x,r.values]),name);
    assert.equal(output.Sheets[output.SheetNames[0]].B2.t,'n',name);
  }
});

test('export refuses oversized or incompletely loaded worksheets instead of downloading a truncated workbook', async () => {
  const book=excelBook();book.Sheets['说明']['!fullref']='A1:B250003';
  await assert.rejects(()=>S.writeExcelFile(book),/说明.*超过已加载范围/);
  await assert.rejects(()=>S.writeExcelFile({SheetNames:[],Sheets:{}}),/先载入/);
  await assert.rejects(()=>S.writeExcelFile({SheetNames:['不存在'],Sheets:{}}),/未完整载入/);
});

test('browser globals export XLSX using only the bundled libraries', async () => {
  const context={TextEncoder,TextDecoder,Uint8Array,ArrayBuffer,DataView,setTimeout,clearTimeout,console};vm.createContext(context);
  for(const file of ['vendor/jszip.min.js','vendor/xlsx.full.min.js','src/sheet-reader.js'])vm.runInContext(fs.readFileSync(file,'utf8'),context,{filename:file});
  const book=context.SheetReader.readPasted('时间\t温度\n0\t1.25\n10\t2.5'),bytes=await context.SheetReader.writeExcelFile(book);
  const output=X.read(new Uint8Array(bytes),{type:'array'});assert.equal(output.Sheets['粘贴数据'].B3.v,2.5);
  const zip=await JSZip.loadAsync(bytes);assert.ok(zip.file('xl/workbook.xml'));
});

test('Excel export applies the current header formatter to every worksheet without changing sample values or source headers', async () => {
  const book=excelBook(), source=book.Sheets['运行数据'];
  book.Sheets['说明'].A1={t:'s',v:'原/说明'};
  source.A1={t:'s',v:'原/时间'}; source.B1={t:'s',v:'原/温度'}; source.C1={t:'s',v:'原/压力'};
  const before=JSON.stringify(book), rule={enabled:true,pattern:'^原/',flags:'g',replacement:'新/'};
  const first=await open(book,{formatHeader:C.createHeaderFormatter(rule)});
  assert.equal(first.Sheets['说明'].A1.v,'新/说明');
  for(const [address,title] of [['A1','新/时间'],['B1','新/温度'],['C1','新/压力']])assert.equal(first.Sheets['运行数据'][address].v,title);
  assert.deepEqual(X.utils.sheet_to_json(first.Sheets['运行数据'],{header:1,defval:null}).slice(1),X.utils.sheet_to_json(source,{header:1,defval:null}).slice(1));
  const changed=await open(book,{formatHeader:C.createHeaderFormatter({...rule,pattern:'^原/',replacement:''})});
  assert.equal(changed.Sheets['运行数据'].B1.v,'温度');
  const disabled=await open(book,{formatHeader:C.createHeaderFormatter({...rule,enabled:false})});
  assert.equal(disabled.Sheets['运行数据'].B1.v,'原/温度');
  const empty=await open(book,{formatHeader:C.createHeaderFormatter({...rule,pattern:'.*',replacement:''})});
  assert.equal(empty.Sheets['运行数据'].B1.v,'原/温度');
  assert.equal(JSON.stringify(book),before);
});
