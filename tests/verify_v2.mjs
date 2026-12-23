// Run with node tests/verify_v2.mjs. Uses an isolated Playwright browser and read-only desktop inputs.
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import { readFileSync, existsSync, readdirSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, basename } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createRequire } from 'node:module';
import { Script, runInNewContext } from 'node:vm';

const appURL=new URL('../dist/index.html',import.meta.url);
const html=readFileSync(appURL,'utf8');
const gs=readFileSync(new URL('../google-apps-script/Code.gs',import.meta.url),'utf8');
const sourceOf=id=>html.split(`id="${id}">`)[1].split('</script>')[0].trim().replaceAll('\r\n','\n');
const zones=['8층','7층','지하 2층','지하 3층','연구소'];
const directory=process.env.PANEL_XLS_DIR || String.raw`C:\Users\TH\Desktop\업무\02_패널_재고`;
const inputs=[
  {file:'패널_재고_2026-09-30 8층.xls',zone:'8층',boxes:34,rows:73,panels:367,mixed:3},
  {file:'패널_재고_2026-10-07 지하.xls',zone:'지하',boxes:37,rows:130,panels:267,mixed:6}
];
const columns=['보관구역','인치','품목코드','모델','등급','총 수량','양품','불량화소 SpecOut','B존 불량화소',
  '불량 소계','이물','녹','얼룩','무라','빛샘','노란얼룩','기포','불량 기타','폐기 소계','커넥터파손','파손',
  '백라이트 불량','출력불량','라인디펙트','화면미출력','백화','시트지 불량','스크래치','기구불량','색상불량',
  '폐기 기타','연도·주차·세부내역','보관 박스'];
const sum=a=>a.reduce((n,v)=>n+Number(v),0);
const counts=boxes=>({
  boxes:boxes.length,rows:sum(boxes.map(b=>b.items.length)),
  mixed:boxes.filter(b=>new Set(b.items.map(i=>i.model)).size>1).length,
  panels:sum(boxes.flatMap(b=>b.items.map(i=>i.quantity)))
});

test('앱과 Code.gs 문법, 복사용 코드와 연결 안내서 일치',()=>{
  const scripts=[...html.matchAll(/<script>([\s\S]*?)<\/script>/g)];
  assert.equal(scripts.length,1);
  new Script(scripts[0][1],{filename:'dist/index.html'});
  new Script(gs,{filename:'Code.gs'});
  assert.equal(html.split('id="appsSource">')[1].split('</script>')[0],gs,'Apps Script 원본 바이트 일치');
  assert.equal(sourceOf('appsSource'),gs.trim().replaceAll('\r\n','\n'));
  const guide=readFileSync(new URL('../docs/GOOGLE_SHEETS_SYNC_GUIDE.md',import.meta.url),'utf8');
  assert.equal(sourceOf('guideSource'),guide.trim().replaceAll('\r\n','\n'));
});

// Prefer a project installation, then the bundled Codex runtime. Never download a browser.
function dependency(name) {
  const require=createRequire(import.meta.url);
  const runtime=join(homedir(),'.cache','codex-runtimes','codex-primary-runtime','dependencies','node');
  return require(require.resolve(name,{paths:[process.cwd(),runtime]}));
}
async function launch() {
  const {chromium}=dependency('playwright');
  const cache=process.env.PLAYWRIGHT_BROWSERS_PATH || join(process.env.LOCALAPPDATA||'', 'ms-playwright');
  const options={headless:true};
  if (process.env.CHROMIUM_PATH) options.executablePath=process.env.CHROMIUM_PATH;
  else if (process.platform==='win32' && existsSync(cache) && !existsSync(chromium.executablePath())) {
    const build=readdirSync(cache).filter(n=>/^chromium_headless_shell-\d+$/.test(n))
      .sort((a,b)=>b.localeCompare(a,'en',{numeric:true}))[0];
    if (build) options.executablePath=join(cache,build,'chrome-headless-shell-win64','chrome-headless-shell.exe');
  }
  return chromium.launch(options);
}
let browser;
const errors=[];
async function openApp(t,seed={},opts={}) {
  browser ??= await launch();
  const page=await browser.newPage({viewport:{width:1360,height:900}});
  if (t) t.after(()=>page.close());
  page.setDefaultTimeout(7000);
  page.on('pageerror',err=>errors.push(err.stack));
  await page.route(/^https?:/i,route=>route.abort());
  await page.addInitScript(data=>{
    for (const [key,value] of Object.entries(data)) localStorage.setItem(key,JSON.stringify(value));
  },seed);
  await page.goto(opts.withBase?appURL.href:appURL.href+'?empty=1');
  assert.ok(await page.evaluate(()=>!!window.panelInventoryCounter),errors.join('\n'));
  return page;
}
after(async()=>{
  await browser?.close();
  assert.deepEqual(errors,[],'브라우저 오류 '+errors.join('\n'));
});
const state=page=>page.evaluate(()=>panelInventoryCounter.getState());
const action=(page,name,value)=>page.locator(`[data-act="${name}"]`+(value===undefined?'':`[data-value="${value}"]`)).click();
const sample={model:'G150XTN03.5',group:'불량',year:'25',grade:'Z',category:'이물',quantity:3};
async function upload(page,file) {
  await action(page,'import');
  await page.locator('#file').setInputFiles(file);
  await page.waitForFunction(()=>!document.getElementById('submit').disabled || document.getElementById('error').textContent);
  assert.equal(await page.locator('#error').textContent(),'');
  const preview=await page.locator('#importPreview').textContent();
  const zone=await page.locator('#importZone').inputValue();
  await page.locator('#submit').click();
  assert.equal(await page.locator('#modal').isVisible(),false,await page.locator('#error').textContent());
  return {preview,zone};
}
async function exported(page) {
  return page.evaluate(()=>{
    const {xml,total}=panelInventoryCounter.buildInventoryExcelXml();
    const doc=new DOMParser().parseFromString(xml,'application/xml');
    if (doc.querySelector('parsererror')) throw new Error('잘못된 엑셀 XML');
    const sheets=Object.fromEntries([...doc.querySelectorAll('Worksheet')].map(sheet=>[
      sheet.getAttribute('ss:Name'),[...sheet.querySelectorAll('Row')].filter(r=>r.children.length)
        .map(r=>[...r.querySelectorAll('Data')].map(c=>c.getAttribute('ss:Type')==='Number'?Number(c.textContent):c.textContent))
    ]));
    return {sheets,total,imported:panelInventoryCounter.parseImport(xml,'roundtrip.xls').data};
  });
}
const matrixRows=(page,selector)=>page.locator(selector).evaluateAll(rows=>
  rows.map(r=>[...r.cells].map(c=>c.dataset.value??c.textContent)));
const previewRows=page=>matrixRows(page,'.matrix tr:not(.totals)');
function checkRow(row) {
  assert.equal(row.length,33);
  const key=row.slice(0,5).join(' ');
  assert.ok(row.slice(5,31).every(n=>Number.isSafeInteger(n) && n>=0),key);
  assert.equal(row[9],sum(row.slice(10,18)),key+' 불량 소계');
  assert.equal(row[18],sum(row.slice(19,31)),key+' 폐기 소계');
  assert.equal(row[5],sum([...row.slice(6,9),...row.slice(10,18),...row.slice(19,31)]),key+' 세부 합');
  assert.equal(row[5],sum([...row[32].matchAll(/\((\d+)\)/g)].map(m=>m[1])),key+' 박스 합');
}

describe('실제 바탕화면 .xls 두 파일',()=>{
  let page,combined,report,matrix;
  const imports=[];
  before(async()=>{
    page=await openApp();
    for(const input of inputs) {
      const uploadInfo=await upload(page,join(directory,input.file));
      const boxes=(await state(page)).boxes.filter(b=>b.zone===input.zone);
      imports.push({...uploadInfo,boxes});
    }
    combined=await state(page);
    report=await exported(page);
    matrix=report.sheets['Sorting LCD'];
  });
  after(async()=>{await page?.close();});
  for(const [index,{file,zone,...expected}] of inputs.entries()) {
    test(`${file} · ${expected.boxes}박스 ${expected.panels}개 혼합 ${expected.mixed}박스`,()=>{
      const item=imports[index];
      assert.equal(item.zone,zone);
      assert.ok(item.preview.includes(`${expected.boxes}박스 · ${expected.rows}행 · ${expected.panels}개 · 혼합 ${expected.mixed}박스`));
      assert.deepEqual(counts(item.boxes),expected);
      assert.ok(item.boxes.every(b=>b.items.every(i=>i.week==='없음')));
      assert.equal(item.boxes[0].legacyCode,zone+'-1');
    });
  }
  test('8층-01~34 · 지하-01~37 기존 번호 유지, 634개, v2 재입력 후 원본 상세와 이력 보존',()=>{
    assert.deepEqual(counts(combined.boxes),{boxes:71,panels:634,rows:203,mixed:9});
    const expectedCodes=[...Array.from({length:34},(_,i)=>'8층-'+String(i+1).padStart(2,'0')),
      ...Array.from({length:37},(_,i)=>'지하-'+String(i+1).padStart(2,'0'))];
    assert.deepEqual(combined.boxes.map(b=>b.code),expectedCodes);
    assert.deepEqual(combined.zones,[...zones,'지하']);
    assert.equal(combined.nextNumber,1);
    assert.equal(report.total,634);
    assert.deepEqual(report.imported.boxes,combined.boxes);
    assert.deepEqual(report.imported.historyLog,combined.historyLog);
    assert.equal(report.sheets['박스별 재고 상세'].length,204);
  });
  test('Sorting LCD 33열, 38행, 모든 증상과 소계, 등급별 코드, 박스 수량',async()=>{
    assert.deepEqual(matrix[0],columns);
    const rows=matrix.slice(1);
    assert.equal(rows.length,38);
    assert.equal(sum(rows.map(r=>r[5])),634);
    const api=await page.evaluate(()=>panelInventoryCounter.getSortingRows());
    assert.equal(sum(api.map(r=>r.total)),634);
    for(const [model,inch,code] of [['G150XTN03.5','15','12-150011-01'],['G156XTN01.0','15.6','12-156004-01']]) {
      const match=api.filter(r=>r.model===model && r.grade==='Z');
      assert.ok(match.length && match.every(r=>r.inch===inch && r.itemCode===code));
    }
    const grades=['Z','P','N','없음'];
    const cmp=new Intl.Collator('ko',{numeric:true}).compare;
    assert.deepEqual(rows,[...rows].sort((a,b)=>cmp(a[0],b[0]) || a[1]-b[1] || cmp(a[3],b[3]) ||
      grades.indexOf(a[4])-grades.indexOf(b[4])));
    for (const [idx,row] of rows.entries()) {
      checkRow(row);
      const r=api[idx];
      assert.equal(sum(Object.values(r.buckets)),r.total);
      assert.deepEqual(row.slice(0,6),[r.zone,r.inch,r.itemCode,r.model,r.grade,r.total]);
      const boxes=combined.boxes.filter(b=>b.zone===r.zone).map(b=>{
        const n=sum(b.items.filter(i=>i.model===r.model && i.grade===r.grade).map(i=>i.quantity));
        return n?`${b.code}(${n})`:'';
      }).filter(Boolean);
      assert.equal(row[32],boxes.join(', '));
    }
    assert.deepEqual(columns.slice(6,31).map((_,j)=>sum(rows.map(r=>r[j+6]))),
      [33,270,156,66,39,5,1,3,4,7,6,1,109,5,5,26,26,17,10,10,1,7,1,0,1]);
  });
  test('화면과 엑셀 전체 셀 일치, 구역 필터, 접기, 모바일 가로 스크롤',async()=>{
    await action(page,'view','list');
    await action(page,'tab','2');
    const expected=matrix.map(row=>row.map(String));
    assert.deepEqual(await previewRows(page),expected);
    for(const input of inputs) {
      await action(page,'filterZone',input.zone);
      const filtered=await previewRows(page);
      assert.deepEqual(filtered,[columns,...expected.slice(1).filter(r=>r[0]===input.zone)]);
      assert.equal(sum(filtered.slice(1).map(row=>row[5])),input.panels);
      assert.equal(await page.locator('#sortingPreview .count').innerText(),`총 ${input.panels}개`);
    }
    assert.deepEqual((await exported(page)).sheets['Sorting LCD'],matrix,'화면 필터와 전체 내보내기 분리');
    await page.locator('#sortingPreview summary').click();
    assert.ok(await page.locator('.matrix').isHidden());
    await page.locator('#sortingPreview summary').click();
    for(const width of [1360,390,320]) {
      await page.setViewportSize({width,height:800});
      assert.ok(await page.evaluate(()=>{
        const wrap=document.querySelector('.matrixScroll');
        wrap.scrollLeft=wrap.scrollWidth;
        return wrap.scrollLeft>0 && document.documentElement.scrollWidth<=innerWidth;
      }),String(width));
    }
  });
});

test('61개 모델과 인치, 등급별 품목코드, V 표기와 공백·하이픈, 미등록 모델',async t=>{
  const page=await openApp(t);
  // 등급별 코드가 별도로 없는 경우의 기본 품목코드도 고정한다.
  const catalog={
    '9.7':{'BD097XGA':'097005','FRD970V30002-B':'097020','FRD970V30002-D':'097021',ZK097:'097022',
      'NT097PXN1-N':'097007','MH097XN02.1':'097004','MH097XN02.2':'097003','MH097XN02.3':'097002',
      'RX097G-0102':'097015','BI097XN02 V.Y':'MH-LCD-097-003A','NO9.7':''},
    '10.1':{'G101EAN02.4':'101024'},'10.2':{'A102VW01.4':''},
    '12.1':{M121GNX2:'121010',G121XN01:'121005','G121XTN01.0':'121014','HT121X01-300':''},
    '13.3':{G133BI:'133013'},
    '15':{'G150XTN03.5':'150011','G150XTN03.4':'150025','G150XTN03.0':'150009','G150XTN03.1':'150002',
      'G150XNE-L03':'150008','G150XAN03.0':'150033','G150XGE-L04':'150028','G150HTN02.0':'',
      'DV150X0M-N10':'150026','DV150X0M-N12':'150044','HM150X01-101':'150027',LQ150X1LX85:'150018'},
    '15.6':{'G156XTN01.0':'156004','G156HAN03.0':'156009','G156HTN02.0':'156003','M156HTN02.0':'156003',
      'G156BGE-L03':'156016','A156HAN01.0':'156023','MH156FHX-13A':'156031'},
    '17':{'M170ETN01.1':'170002','M170ETN02.0':''},'19':{'M190ETN01.0':'190001'},
    '19.5':{'LM195WD2 SL A1':'195004','M195RTN01.0':'195001'},
    '21.5':{'G215HAN01.3':'215013','G215HAN01.2':'215025','G215HCJ-L01':'215015','M215HAN01.2':'215010',
      'M215HJJ-L30':'215016','M215HTN01.1':'215003','P215HAN01.1':'215019','P215HVN01.0':'',
      'T215HVN01.1':'215007','LM215WF3-SLS2':'215023'},
    '23.8':{'LM238WF1-SLK1':'238002','M238HVN01.0':'238001','M238HVN02.0':''},
    '27':{'P270HVN01.0':'270013','P270HVN02.0':'270008','M270HAN01.0':'270009','M270HAN01.1':'',
      'M270HTN02.1':'','M270HVN02.0':'270004'}
  };
  const models=Object.values(catalog).flatMap(Object.keys);
  const grades=['Z','P','N','없음'];
  const result=await page.evaluate(({models,grades,sample})=>{
    const items=models.flatMap(m=>grades.map(grade=>makeItem({...sample,grade,model:
      m.toLowerCase().replace(/(\d)\.(\d)$/,'$1 V$2').replace(/[ -]/g,c=>c===' '?'-':' ')})));
    items.push(makeItem({...sample,model:'미등록'}));
    return {models:DEFAULT_MODELS,rows:sortingRows([makeBox('A','연구소',{items})])};
  },{models,grades,sample});
  assert.equal(models.length,61);
  const aliases=['G121XN01 V0','G133BI191855D52E30PC','G156XTN01 V0','G150XTN03 V4','M121GNX2 R1',
    'ZK0971024768IIVHA','DV150X0M-N10-A','DV150X0M-N12-A','LM195WD2-SLA1','T215HVN01 V1','M270HVN02 V0','P270HVN02 V0'];
  assert.deepEqual(result.models,[...models,...aliases].sort());
  assert.equal(result.rows.length,models.length*4+1);
  const p2=['150011','150009','156004','170002','190001','195001','215013','215010'];
  const n3=['150011','150025','170002','190001','195001','215013','215010','270004'];
  for(const [inch,items] of Object.entries(catalog)) for (const [model,id] of Object.entries(items)) {
    const matches=result.rows.filter(r=>r.model===model);
    assert.deepEqual(matches.map(r=>r.grade),grades,model);
    for(const r of matches) {
      const suffix=id==='270009' || (r.grade==='P' && id==='150025') || (r.grade==='N' && n3.includes(id))?
        '03':r.grade==='P' && p2.includes(id)?'02':'01';
      assert.equal(r.inch,inch,model);
      assert.equal(r.itemCode,id.startsWith('MH-')?id:id?`12-${id}-${suffix}`:'',model+' '+r.grade);
    }
  }
  assert.deepEqual([result.rows.at(-1).inch,result.rows.at(-1).itemCode],['','']);
});

test('모든 증상 변형, 자동 구분, 기타 항목의 수량 보존',async t=>{
  const page=await openApp(t);
  const cases={
    양품:['양품'],'불량화소 SpecOut':['불량화소 A존','불량화소 SpecOut','A존 불량화소'],
    'B존 불량화소':['불량화소 B존','B존 불량화소'],이물:['이물','이물 A존','이물 B존'],
    녹:['녹'],얼룩:['얼룩'],무라:['무라'],빛샘:['빛샘'],노란얼룩:['노란얼룩','노란얼룩(빛샘)'],기포:['기포'],
    커넥터파손:['커넥터 파손','커넥터파손'],파손:['파손'],'백라이트 불량':['백라이트 불량','백라이트바 불량','백라이트 더러움'],
    출력불량:['출력불량'],라인디펙트:['라인디펙트'],화면미출력:['화면미출력','화면 미출력'],백화:['백화면','백화'],
    '시트지 불량':['시트지 불량','시트지불량'],스크래치:['스크래치','눌림'],
    기구불량:['기구불량','홀 없음','나사 홀 없음','프레임 불량','홀 불량'],색상불량:['색상불량'],
    '불량 기타':['바코드 없음','폴 불량']
  };
  const checks=Object.entries(cases).flatMap(([bucket,list])=>list.map(category=>({
    bucket,category,group:bucket==='양품'?'양품':columns.indexOf(bucket)<9?'없음':columns.indexOf(bucket)<18?'불량':'폐기'
  })));
  for(const group of ['불량','폐기','기타','없음']) checks.push({bucket:group==='불량'?'불량 기타':'폐기 기타',category:'미분류 증상',group});
  const actual=await page.evaluate(({checks,sample})=>checks.map(({category,group})=>{
    const item=makeItem({...sample,category,group});
    const row=sortingRows([makeBox('B','7층',{items:[item]})])[0];
    return {inferred:inferGroup(category),values:sortingValues(row),suggested:SUGGESTIONS[group].includes(category)};
  }),{checks,sample});
  for (const [idx,{bucket,category,group}] of checks.entries()) {
    const {values,inferred,suggested}=actual[idx];
    checkRow(values);
    assert.equal(values[columns.indexOf(bucket)],3,category);
    if(category!=='미분류 증상') assert.equal(inferred,group,category);
    if(['바코드 없음','폴 불량','백화','기구불량','색상불량','프레임 불량','눌림','나사 홀 없음'].includes(category)) assert.ok(suggested);
  }
});

test('주차, 비고, 구분별 병합 기준과 날짜·박스 요약',async t=>{
  const page=await openApp(t);
  const data=await page.evaluate(sample=>{
    const base={...sample,category:'불량화소 A존',group:'없음',quantity:1,week:14,note:'라벨교체품'};
    receive(base);receive({...base,week:'14',quantity:2});
    const second=createBox('BOX-014','8층');
    receive({...base,year:2026,week:'없음',quantity:2});
    const first=panelInventoryCounter.getSortingRows()[0];
    for(const extra of [{week:'14',year:26},{note:''},{group:'불량'},{category:'B존 불량화소'},{grade:'N'},{model:'다른 모델'}])
      receive({...base,year:26,week:'없음',...extra});
    const before=second.items.length;
    receive({...base,year:'26',week:'없음',model:'G150XTN03 V5'});
    return {first,before,after:second.items.length,total:total(second),firstBox:db.boxes[0].items};
  },sample);
  assert.equal(data.first.details,'불량화소 A존 25Y14W(3), 26Y(2) / 라벨교체품');
  assert.equal(data.first.boxes,'BOX-001(3), BOX-014(2)');
  assert.equal(data.firstBox.length,1);
  assert.equal(data.firstBox[0].quantity,3);
  assert.equal(data.before,7);
  assert.equal(data.after,7);
  assert.equal(data.total,9);
});

test('음성 입력 14주차, 14주, W14, 주차 생략, 연도 없는 라벨, 잘못된 주차 거부',async t=>{
  const page=await openApp(t);
  for (const token of ['14주차','14주','W14','14W','주차 없음','']) {
    const item=await page.evaluate(token=>panelInventoryCounter.parseSpeechTranscript(
      `G150XTN03.5 불량 25년 ${token} Z등급 이물 세 장`),token);
    assert.deepEqual(item,{itemName:sample.model,group:'불량',year:'25',week:token.includes('14')?'14':'없음',grade:'Z',category:'이물',quantity:3});
  }
  const values=await page.evaluate(()=>['G150XTN03.5 1주차 폴 불량 2개','LM195WD2 SL A1 53주 바코드 없음 1개',
    'G150XTN03.5 연도 없음 등급 없음 나사 홀 없음 2개'].map(parseSpeechTranscript));
  assert.deepEqual(values.map(i=>[i.year,i.week,i.grade,i.category,i.group]),[
    ['없음','01','없음','폴 불량','불량'],['없음','53','없음','바코드 없음','불량'],['없음','없음','없음','나사 홀 없음','폐기']]);
  for(const week of [0,54,'00',-1,'5.5','9a','001']) {
    await assert.rejects(page.evaluate(data=>receive(data),{...sample,week}),/주차/);
  }
  assert.equal((await state(page)).boxes.length,0);
});

test('단계별 아코디언 입력, 반영 후 유지·전체 접힘, 선택 주차, 수정·병합, 파레트, 엑셀과 JSON 복원',async t=>{
  const page=await openApp(t);
  assert.deepEqual((await state(page)).zones,zones);
  // Initially only symptom step is expanded; others are collapsed with right-side muted summaries.
  assert.equal(await page.locator('#picker .step.open').count(),1);
  assert.equal(await page.locator('#picker .step.open').getAttribute('data-step'),'symptom');
  assert.equal(await page.locator('#sum-model').innerText(),'미선택');
  assert.equal(await page.locator('#sum-year').innerText(),'연도 없음');
  assert.equal(await page.locator('#sum-grade').innerText(),'등급 없음');
  assert.equal(await page.locator('#sum-qty').innerText(),'1개');
  assert.equal(await page.locator('#listView').isHidden(),true);
  const shelf=page.getByLabel('파레트 / 세부 위치',{exact:true});
  assert.equal(await shelf.getAttribute('placeholder'),'파레트 / 위치');
  await shelf.fill('P-1 파레트');
  await shelf.press('Enter');
  // Guided flow: pick model -> auto-opens symptom -> pick symptom -> auto-opens year -> pick year -> auto-opens grade -> pick grade -> auto-opens qty.
  await action(page,'step','model');
  await action(page,'model',sample.model);
  assert.equal(await page.locator('#picker .step.open').getAttribute('data-step'),'symptom');
  assert.equal(await page.locator('#sum-model').innerText(),sample.model);
  await page.selectOption('#group','불량');
  await action(page,'symptom','이물');
  assert.equal(await page.locator('#picker .step.open').getAttribute('data-step'),'year');
  assert.equal(await page.locator('#weekInput').inputValue(),'');
  await page.fill('#weekInput','4');
  await action(page,'clearWeek');
  await page.fill('#weekInput','54');
  await action(page,'year','25');
  assert.equal(await page.locator('#picker .step.open').getAttribute('data-step'),'grade');
  await action(page,'grade','Z');
  assert.match(await page.locator('#toast').innerText(),/주차/);
  await action(page,'step','year');
  await page.fill('#weekInput','14');
  await action(page,'step','grade');
  await action(page,'grade','Z');
  assert.equal(await page.locator('#picker .step.open').getAttribute('data-step'),'qty');
  assert.deepEqual(await page.locator('#quickNotes button').allInnerTexts(),
    ['라벨교체품','제거불가','보호필름X','1 No Label','재검수 필요']);
  assert.match(await page.locator('#live').innerText(),/25년 14주 · Z등급/);
  await action(page,'quantity','3');
  await action(page,'apply');
  // After apply: NO auto-reset and ALL steps collapse cleanly!
  assert.equal(await page.locator('#picker .step.open').count(),0);
  assert.equal(await page.locator('#sum-model').innerText(),sample.model);
  assert.equal(await page.locator('#sum-symptom').innerText(),'이물 · 불량');
  assert.equal(await page.locator('#sum-year').innerText(),'25년 14주');
  assert.equal(await page.locator('#sum-grade').innerText(),'Z등급');
  assert.equal(await page.locator('#sum-qty').innerText(),'3개');
  // User edits only the needed steps (clear week + qty 1) and applies again.
  await action(page,'step','year');
  await action(page,'clearWeek');
  await action(page,'step','qty');
  await action(page,'quantity','1');
  await action(page,'apply');
  assert.equal(await page.locator('#picker .step.open').count(),0);
  const labels=await page.locator('#previewList .meta small').allInnerTexts();
  assert.deepEqual(labels,['25년 · Z등급','25년 14주 · Z등급']);
  const {boxes}=await state(page);
  assert.equal(boxes[0].location,'P-1 파레트');
  assert.deepEqual(boxes[0].items.map(i=>[i.week,i.quantity]),[['없음',1],['14',3]]);
  const report=await exported(page);
  for(const name of ['박스별 재고 상세','모델별 합계']) {
    const [head,...rows]=report.sheets[name];
    assert.equal(head[head.indexOf('연도')+1],'주차');
    assert.deepEqual(rows.map(r=>r[head.indexOf('주차')]).sort(),['14','없음']);
  }
  assert.deepEqual(report.imported.boxes,boxes);
  const xml=await page.evaluate(()=>panelInventoryCounter.buildInventoryExcelXml().xml);
  const restored=await openApp(t);
  await upload(restored,{name:'재고_v2.xls',mimeType:'application/vnd.ms-excel',buffer:Buffer.from(xml)});
  assert.deepEqual((await state(restored)).boxes,boxes);
  await page.locator('#previewList [data-act="edit"]').first().click();
  await page.fill('#editWeek','7');
  await page.locator('#submit').click();
  assert.equal((await state(page)).boxes[0].items[0].week,'07');
  await page.reload();
  assert.equal((await exported(page)).imported.boxes[0].items[0].week,'07');
  const json=await page.evaluate(()=>parseImport(JSON.stringify(backupData()),'v2.json').data);
  assert.equal(json.boxes[0].items[0].week,'07');
  await page.locator('#previewList [data-act="edit"]').first().click();
  await page.fill('#editWeek','14');
  await page.locator('#submit').click();
  assert.deepEqual((await state(page)).boxes[0].items.map(i=>[i.week,i.quantity]),[['14',4]]);
});

test('출고, 초과 출고 방지, 박스간이동, 구역이동, 마지막 반영 취소와 이력',async t=>{
  const page=await openApp(t);
  await page.evaluate(data=>{receive(data);receive({...data,quantity:2});refresh(true);},{...sample,week:'05',quantity:6});
  await action(page,'undo');
  const original=await state(page);
  assert.equal(original.boxes[0].items[0].quantity,6);
  assert.equal(original.undo,null);
  assert.match(await page.locator('#live').innerText(),/25년 05주/);
  await assert.rejects(page.evaluate(()=>outbound(active().id,active().items[0].id,7,'초과')),/초과/);
  assert.deepEqual(await state(page),original);
  await page.locator('#previewList [data-act="out"]').click();
  await page.fill('#number','2');
  await page.locator('#submit').click();
  assert.equal((await state(page)).boxes[0].items[0].quantity,4);
  await page.locator('#previewList [data-act="move"]').click();
  await page.fill('#number','3');
  await page.fill('#targetShelf','27인치 파레트');
  await page.locator('#submit').click();
  let data=await state(page);
  assert.deepEqual(data.boxes.map(b=>b.items[0].quantity),[1,3]);
  assert.equal(data.boxes[1].location,'27인치 파레트');
  assert.ok(data.boxes.every(b=>b.items[0].week==='05'));
  assert.deepEqual(data.pending.at(-1).ids.sort(),data.boxes.map(b=>b.id).sort());
  await page.selectOption('#zone','지하 2층');
  await page.selectOption('#zone','');
  await page.fill('#zoneName','외부 창고');
  await page.locator('#submit').click();
  data=await state(page);
  assert.deepEqual(data.boxes.map(b=>b.zone),['외부 창고','8층']);
  assert.ok(data.zones.includes('외부 창고'));
  assert.equal(sum(data.historyLog.map(h=>h.delta)),4);
  for (const [act,deltas] of [['박스간이동',[3,-3]],['출고',[-2]],['수정',[-2]],['구역이동',[0,0]]])
    assert.deepEqual(data.historyLog.filter(h=>h.action===act).map(h=>h.delta),deltas);
  await page.evaluate(()=>moveItems(active().id,active().items[0].id,1,db.boxes[1].id));
  assert.deepEqual((await state(page)).boxes.map(b=>b.items.map(i=>i.quantity)),[[],[4]]);
});

test('v1 자동 이관, 현재 박스, 추가 목록과 v2 재시작',async t=>{
  const key='panel-inventory-counter-v1';
  const v1=[{name:sample.model,categories:[
    {id:'zero',box:1,category:'이물',quantity:0},
    {id:'old',box:5,category:'폴 불량',year:'2025',grade:'Z',quantity:2,note:'검수',lastSavedOrder:8}
  ]},{name:'G156XTN01.0',categories:[
    {id:'x',box:5,category:'A존 불량화소',grade:'등급없음',quantity:1},
    {id:'y',box:7,category:'백화',quantity:4}
  ]}];
  const page=await openApp(t,{[key]:v1,'panel-inventory-counter-current-box-v1':5,
    'panel-inventory-counter-history-v1':{models:['ABC'],categories:{불량:['추가 증상']}}});
  const result=await state(page);
  assert.equal(result.version,2);
  assert.equal(result.order,8);
  assert.equal(result.activeId,result.boxes[0].id);
  assert.deepEqual(result.boxes.map(b=>[b.code,b.legacyCode]),[['BOX-001','8층-5'],['BOX-002','8층-7']]);
  assert.deepEqual(counts(result.boxes),{boxes:2,rows:3,mixed:1,panels:7});
  assert.deepEqual(result.boxes.flatMap(b=>b.items.map(i=>[i.year,i.week,i.grade,i.group])),
    [['25','없음','Z','불량'],['없음','없음','없음','없음'],['없음','없음','없음','폐기']]);
  assert.deepEqual(result.customLists.categories.불량,['추가 증상']);
  assert.deepEqual(result.customLists.models,['ABC']);
  assert.equal(result.pending.length,1);
  assert.deepEqual(await page.evaluate(k=>JSON.parse(localStorage.getItem(k)),key),v1);
  await page.reload();
  assert.deepEqual(await state(page),result);
});

test('주차 도입 전 v2 저장 데이터와 옛 위치 열, 파일명에서 새 구역 읽기',async t=>{
  const page=await openApp(t);
  await page.evaluate(item=>{
    receive(item);
    const old=panelInventoryCounter.getState();
    delete old.boxes[0].items[0].week;
    old.zones=['8층','지하'];
    localStorage.setItem(KEY,JSON.stringify(old));
  },sample);
  await page.reload();
  const result=await state(page);
  assert.equal(result.boxes[0].items[0].week,'없음');
  assert.deepEqual(result.zones,[...zones,'지하']);
  const restored=await page.evaluate(()=>{
    updateBox(active().id,{location:'예전 위치'});
    const doc=new DOMParser().parseFromString(exportXml(),'application/xml');
    const [list,detail]=doc.querySelectorAll('Worksheet');
    for (const sheet of [list,detail]) sheet.querySelector('Row').children[2].firstElementChild.textContent='세부 위치';
    for (const r of detail.querySelectorAll('Row')) r.children[6]?.remove();
    const old=parseImport(new XMLSerializer().serializeToString(doc),'old.xls');
    return old.data.boxes[0];
  });
  assert.equal(restored.location,'예전 위치');
  assert.equal(restored.items[0].week,'없음');
  const original=readFileSync(join(directory,inputs[0].file),'utf8');
  const fresh=await openApp(t);
  const zone=await fresh.evaluate(text=>{
    const file=parseImport(text,'패널_재고_2026-10-01 창고 A.xls');
    importData(file);
    return [file.zone,db.zones.at(-1),active().zone];
  },original);
  assert.deepEqual(zone,['창고 A','창고 A','창고 A']);
});

test('QR SVG XML, 여백, 좌표, 독립 기준 QR 패턴 및 인쇄 미리보기',async t=>{
  const page=await openApp(t);
  const result=await page.evaluate(()=>{
    const url='https://x.test/?box=BOX-001';
    const svg=new DOMParser().parseFromString(qrSvg(url),'image/svg+xml');
    const root=svg.documentElement,shape=svg.querySelector('path');
    const grid=qrMatrix(url);
    const fixed=qrMatrix(url,'M',3,0).map(row=>parseInt(row.join(''),2).toString(16));
    return {fixed,grid,tag:root.localName,ns:root.namespaceURI,size:root.getAttribute('viewBox'),
      path:shape.getAttribute('d'),background:svg.querySelector('rect').getAttribute('fill')};
  });
  assert.equal(result.tag,'svg');
  assert.equal(result.ns,'http://www.w3.org/2000/svg');
  assert.equal(result.background,'white');
  assert.equal(result.size,'0 0 37 37');
  // Python qrcode, byte mode, version 3, M, mask 0, border 0. One hex value per row.
  assert.deepEqual(result.fixed,[
    '1fcf487f','10538b41','174b265d','1745905d','17529c5d','104f7e41','1fd5557f','2c00','154d1d12',
    '30bf49','7757477','ebbdb42','1ce66ecb','7bc6c49','107b85db','ebc2a8a','3e41e6b','790bdcd',
    '106d7483','abddd5a','127567f0','156317','1fc28b5b','104c2119','175611f0','174c3bb4','175f7599','1049df62','1fd5e78b'
  ]);
  assert.match(result.path,/^(M\d+ \d+h1v1h-1z)+$/);
  const grid=Array.from({length:29},()=>Array(29).fill(0));
  for(const [,x,y] of result.path.matchAll(/M(\d+) (\d+)h1v1h-1z/g)) {
    assert.ok(+x>=4 && +x<33 && +y>=4 && +y<33);
    grid[y-4][x-4]++;
  }
  assert.deepEqual(grid,result.grid);
  await page.evaluate(item=>{receive(item);refresh();},sample);
  await page.locator('#strip [data-act="print"]').click();
  assert.equal(await page.locator('#modal .label svg.qr').count(),1);
  assert.equal(await page.locator('#modal .label h2').innerText(),'BOX-001');
});

// Exercise the actual Apps Script handlers with in-memory services. No account or network access.
function localSheets() {
  const sheets=new Map(),props=new Map([['SYNC_TOKEN','local-test']]);
  let locked=false;
  const lock={
    waitLock(){assert.equal(locked,false);locked=true;},
    hasLock:()=>locked,
    releaseLock(){assert.equal(locked,true);locked=false;}
  };
  const book={
    getId:()=>'test-book',
    getSheetByName:name=>sheets.get(name),
    insertSheet(name) {
      const sheet={
        rows:[],max:2,
        getMaxRows(){return this.max;},
        insertRowsAfter(start,n){assert.equal(start,this.max);this.max+=n;},
        getLastRow(){return this.rows.length;},
        setFrozenRows(){},setColumnWidths(){},
        getRange(row,col,height,width) {
          assert.ok(locked && row===1 && col===1 && height<=sheet.max);
          return {
            getValues:()=>sheet.rows.slice(0,height),
            setValues(values) {
              assert.equal(values.length,height);
              assert.ok(values.every(r=>r.length===width));
              sheet.rows=structuredClone(values);
            },
            setBackground(){return this;},setFontColor(){return this;},setFontWeight(){return this;}
          };
        }
      };
      sheets.set(name,sheet);
      return sheet;
    }
  };
  const api=runInNewContext(gs+'\n({setup,doGet,doPost})',{
    SpreadsheetApp:{getActiveSpreadsheet:()=>book,openById:id=>{assert.equal(id,book.getId());return book;},flush(){}},
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v)})},
    LockService:{getScriptLock:()=>lock},
    ContentService:{MimeType:{JSON:'json'},createTextOutput:body=>({setMimeType:()=>body})}
  });
  api.setup();
  const parse=out=>{assert.equal(locked,false);return JSON.parse(out);};
  const push=payload=>parse(api.doPost({postData:{contents:JSON.stringify({
    action:'sync',token:'local-test',zones,atomic:true,boxes:[],...payload
  })}}));
  const pull=(token='local-test')=>parse(api.doGet({parameter:{action:'pull',token}}));
  return {sheets,push,pull};
}
function serverBox(n,quantity,day=1) {
  return {id:'b'+n,code:'BOX-00'+n,zone:'8층',location:'P-1 파레트',updatedAt:`2026-10-0${day}T00:00:00Z`,
    items:[{...sample,id:'i'+n,quantity}]};
}
test('Code.gs 동시 수정, 서로 다른 박스 병합, 같은 박스 충돌과 이동 전체 보류',()=>{
  const {push,pull}=localSheets();
  assert.deepEqual(pull().zones,zones);
  assert.equal(pull('invalid').ok,false);
  const start=push({baseRevision:0,boxes:[serverBox(1,5),serverBox(2,3)]});
  assert.equal(start.accepted,true);
  assert.equal(start.state.boxes[0].items[0].week,'없음');
  const a=push({baseRevision:1,boxes:[serverBox(1,7,2)]});
  assert.equal(a.revision,2);
  const b=push({baseRevision:1,boxes:[serverBox(2,4,2)]});
  assert.ok(b.accepted && b.merged);
  assert.deepEqual(b.state.boxes.map(box=>box.items[0].quantity),[7,4]);
  const stale=push({baseRevision:2,boxes:[serverBox(1,5,3),serverBox(2,5,3)],
    newHistory:[{id:'stale',delta:2,timestamp:'2026-10-03T00:00:00Z'}]});
  assert.equal(stale.accepted,false);
  assert.deepEqual(stale.conflictBoxes,['BOX-002']);
  assert.deepEqual(stale.state,b.state);
  const duplicate=push({baseRevision:3,boxes:[{...serverBox(3,1),code:'box-002'}]});
  assert.equal(duplicate.accepted,false);
  const removed=push({baseRevision:3,deletedBoxes:[{id:'b1',code:'BOX-001',deletedAt:'2026-10-04T00:00:00Z'}]});
  assert.equal(removed.state.boxes.length,1);
  const revive=push({baseRevision:3,boxes:[serverBox(1,9,5)]});
  assert.equal(revive.accepted,false);
  assert.deepEqual(revive.state,removed.state);
  const invalid=serverBox(2,5,5);
  invalid.items[0].week='54';
  assert.equal(push({baseRevision:4,boxes:[invalid]}).ok,false);
  assert.equal(pull().revision,4);
});

test('Code.gs 재고상세 주차 열, 실제 71박스 동기화, 분할 저장·읽기와 이력 중복 방지',async t=>{
  const page=await openApp(t);
  for (const input of inputs) await upload(page,join(directory,input.file));
  const {sheets,push,pull}=localSheets();
  const send=async()=>{
    const payload=await page.evaluate(()=>syncPayload(db.pending));
    const reply=push({...payload,token:'local-test'});
    assert.ok(reply.ok && reply.accepted,reply.error);
    await page.evaluate(remote=>adoptState(validateData(remote),[]),reply.state);
    return payload;
  };
  const payload=await send();
  const remote=pull();
  assert.deepEqual(counts(remote.boxes),{boxes:71,rows:203,mixed:9,panels:634});
  assert.deepEqual(remote.boxes,payload.boxes);
  assert.ok(sheets.get('_SYNC_STATE').rows.length>1);
  assert.equal(sheets.get('재고상세').rows.length,204);
  assert.equal(sheets.get('박스목록').rows.length,72);
  assert.equal((await state(page)).pending.length,0);
  await page.evaluate(i=>receive(i),{...sample,week:'7',note:'검사'});
  const update=await send();
  assert.equal(update.boxes.length,1);
  const [headers,...detail]=sheets.get('재고상세').rows;
  assert.deepEqual(headers.slice(5,8),["'연도","'주차","'등급"]);
  assert.ok(detail.some(r=>r[6]==="'07" && r[10]==="'검사"));
  const retry=push({...update,token:'local-test'});
  assert.ok(retry.accepted);
  assert.equal(pull().historyLog.length,remote.historyLog.length+1);
  assert.deepEqual(pull().boxes,(await state(page)).boxes);
  assert.equal(counts(pull().boxes).panels,637);
});

test('다중 엑셀 한 번에 불러오기(병합·교체) 및 모바일 상단 작업자 버튼 잘림 없음',async t=>{
  const page=await openApp(t);
  await page.setViewportSize({width:390,height:844});
  const mobileHeader=await page.evaluate(()=>{
    const worker=document.querySelector('[data-act="worker"]');
    const name=document.getElementById('workerName');
    const sync=document.getElementById('syncButton');
    return {
      overflow:document.documentElement.scrollWidth>window.innerWidth,
      workerWidth:worker.getBoundingClientRect().width,
      nameClipped:name.scrollWidth>name.clientWidth+1,
      syncClipped:sync.scrollWidth>sync.clientWidth+1,
      sameRow:Math.abs(worker.getBoundingClientRect().top-sync.getBoundingClientRect().top)<4
    };
  });
  assert.equal(mobileHeader.overflow,false);
  assert.ok(mobileHeader.workerWidth>=72,'mobile worker button should fit label cleanly');
  assert.equal(mobileHeader.nameClipped,false);
  assert.equal(mobileHeader.syncClipped,false);
  assert.equal(mobileHeader.sameRow,true);

  await page.setViewportSize({width:1280,height:900});
  await page.locator('[data-act="import"]').click();
  await page.locator('#file').setInputFiles(inputs.map(i=>join(directory,i.file)));
  await page.locator('#importPreview').getByText('총 2개 파일 선택됨').waitFor();
  assert.match(await page.locator('#importPreview').innerText(),/71박스.*634개/);
  await page.locator('#importMode').selectOption('replace');
  await page.locator('#submit').click();
  const after=await state(page);
  assert.deepEqual(counts(after.boxes),{boxes:71,rows:203,mixed:9,panels:634});
  assert.equal(after.boxes[0].code,'8층-01');
  assert.equal(after.boxes[0].zone,'8층');
  assert.equal(after.boxes[34].code,'지하-01');
  assert.equal(after.boxes[34].zone,'지하');

  // Auto sequential numbering option still works when explicitly chosen.
  await page.locator('[data-act="import"]').click();
  await page.locator('#file').setInputFiles(inputs.map(i=>join(directory,i.file)));
  await page.locator('#importPreview').getByText('총 2개 파일 선택됨').waitFor();
  await page.locator('#importMode').selectOption('replace');
  await page.locator('#numbering').selectOption('auto');
  page.once('dialog',d=>d.accept());
  await page.locator('#submit').click();
  const autoAfter=await state(page);
  assert.equal(autoAfter.boxes[0].code,'BOX-001');
  assert.equal(autoAfter.boxes[34].code,'BOX-035');
});


// Q3 controls come from the saved Excel cells, independently of the app's ZIP reader.
const q3Dir=process.env.PANEL_Q3_DIR || join(directory,'3분기');
const q3Files=['260930 패널_재고_2026-09-30 8층.xlsx','260930 패널 재고 지하.xlsx'].map(f=>join(q3Dir,f));
const reference=join(q3Dir,'패널_재고_집계표 (1).xlsx');
function q3Output(name) {
  const staged=fileURLToPath(new URL('../.tmp_q3/'+name,import.meta.url));
  return existsSync(staged)?staged:join(q3Dir,name);
}
const workbookPath=q3Output('2026년_3분기_패널_재고_통합정리.xlsx');
const snapshotPath=q3Output('2026-Q3_앱불러오기용.json');
const q3Counts={boxes:157,rows:424,panels:1456,mixed:26};
async function inspectXlsx(page,path) {
  const zip=await dependency('jszip').loadAsync(readFileSync(path),{checkCRC32:true});
  const parts={};
  for (const name of Object.keys(zip.files).filter(p=>/\.(xml|rels)$/.test(p))) parts[name]=await zip.file(name).async('string');
  return page.evaluate(parts=>{
    const xml={};
    for (const [path,text] of Object.entries(parts)) {
      const doc=xml[path]=new DOMParser().parseFromString(text,'application/xml');
      if (doc.querySelector('parsererror') || /#(?:REF!|NAME\?|VALUE!|DIV\/0!|N\/A|NUM!|NULL!|SPILL!|CALC!)/i.test(text))
        throw Error('XML 또는 수식 오류 '+path);
    }
    const nodes=(el,name)=>[...el.getElementsByTagNameNS('*',name)];
    const strings=xml['xl/sharedStrings.xml']?nodes(xml['xl/sharedStrings.xml'],'si').map(c=>c.textContent):[];
    const rels=nodes(xml['xl/_rels/workbook.xml.rels'],'Relationship');
    return nodes(xml['xl/workbook.xml'],'sheet').map(sheet=>{
      const id=sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id');
      const path=rels.find(el=>el.getAttribute('Id')===id).getAttribute('Target');
      const doc=xml[path.startsWith('/')?path.slice(1):'xl/'+path];
      const cells={},formulas={};
      for (const c of nodes(doc,'c')) {
        const ref=c.getAttribute('r'),v=nodes(c,'v')[0]?.textContent,t=c.getAttribute('t');
        if (t==='e') throw Error('엑셀 오류 '+path+' '+ref+' '+v);
        if (t==='s') cells[ref]=strings[Number(v)];
        else if (t==='inlineStr') cells[ref]=nodes(c,'is')[0].textContent;
        else if (v!=null && v!=='') cells[ref]=!t || t==='n'?Number(v):v;
        const f=nodes(c,'f')[0];
        if (f) formulas[ref]=f.textContent;
      }
      return {name:sheet.getAttribute('name'),cells,formulas,rows:nodes(doc,'row').length,
        filter:nodes(doc,'autoFilter')[0]?.getAttribute('ref'),frozen:nodes(doc,'pane')[0]?.getAttribute('state')};
    });
  },parts);
}

function checkQuarterBoxes(boxes) {
  assert.deepEqual(counts(boxes),q3Counts);
  assert.deepEqual(counts(boxes.slice(0,34)),{boxes:34,rows:73,panels:367,mixed:3});
  assert.deepEqual(counts(boxes.slice(34)),{boxes:123,rows:351,panels:1089,mixed:23});
  for (const [n,b] of boxes.entries()) {
    const zone=n<34?'8층':'지하',old=String(n<34?n+1:n-33);
    assert.deepEqual([b.code,b.zone,b.legacyCode,b.legacyBoxNumber],[zone+'-'+old.padStart(2,'0'),zone,zone+'-'+old,old]);
  }
}
const inventoryLines=boxes=>boxes.flatMap(b=>b.items.map(i=>
  [b.code,b.zone,b.location,b.legacyCode,b.note,i.model,i.group,i.year,i.week,i.grade,i.category,i.quantity,i.note]));

function reconcileSorting(rows,ref) {
  // Reference columns O:X (8F) and O:AJ (B1) have different labels and orders.
  const zones=[
    ['8층',6,13,[7,8,10,14,16,22,24,25,26,28]],
    ['지하',20,75,[6,7,8,10,11,12,13,14,15,16,17,19,20,21,22,23,24,25,26,27,28,30]]
  ];
  const keys=new Set();
  rows.forEach(checkRow);
  for (const [zone,start,end,indices] of zones) for (let r=start;r<=end;r++) {
    const model=ref['M'+r],items=rows.filter(row=>row[0]===zone && row[3]===model);
    assert.ok(items.length,model);
    keys.add(zone+model);
    assert.equal(sum(items.map(v=>v[5])),ref['N'+r],zone+' '+model);
    for (let c=6;c<=30;c++) {
      if (c===9 || c===18) continue;
      const i=indices.indexOf(c),col=i<12?String.fromCharCode(79+i):'A'+String.fromCharCode(65+i-12);
      assert.equal(sum(items.map(v=>v[c])),i<0?0:ref[col+r],zone+' '+model+' '+columns[c]);
    }
  }
  assert.ok(rows.every(row=>keys.has(row[0]+row[3])));
  assert.equal(sum(rows.map(r=>r[5])),ref.N5+ref.N19);
}

test('v2.3 · 3분기 원본 XLSX 동시 업로드, 기초자료·품목표·화면·엑셀 전수 대조',async t=>{
  const page=await openApp(t);
  await action(page,'import');
  assert.equal(await page.locator('#file').getAttribute('accept'),'.xlsx,.xls,.xml,.json');
  await page.locator('#file').setInputFiles(q3Files);
  await page.waitForFunction(()=>!document.getElementById('submit').disabled || document.getElementById('error').textContent);
  assert.equal(await page.locator('#error').textContent(),'');
  assert.match(await page.locator('#importPreview').textContent(),/157박스 · 424행 · 1456개 · 혼합 26박스/);
  assert.deepEqual(await page.locator('[data-file-zone]').evaluateAll(a=>a.map(i=>i.value)),['8층','지하']);
  await page.click('#submit');
  assert.ok(await page.locator('#modal').isHidden());
  const {boxes}=await state(page);
  checkQuarterBoxes(boxes);
  assert.deepEqual(inventoryLines(boxes),inventoryLines(JSON.parse(readFileSync(snapshotPath,'utf8')).boxes));
  const [{cells:ref},...bases]=await inspectXlsx(page,reference);
  const catalog=await page.evaluate(()=>Object.fromEntries(DEFAULT_MODELS.map(m=>[m,MODEL_CATALOG.get(modelKey(m)).codes])));
  for (const [a,b] of [[6,13],[20,75]]) for (let n=a;n<=b;n++) {
    const model=ref['M'+n];
    assert.equal(catalog[model].default,ref['L'+n]||'',model+' 대표 품목코드');
  }
  for (let i=2;i<=201;i++) if (ref['AM'+i]) {
    const model=ref['AM'+i],code=ref['AL'+i];
    assert.ok(catalog[model],model);
    if (code) assert.ok(Object.values(catalog[model]).includes(code),model+' '+code);
  }
  for (const [i,base] of bases.entries()) {
    const raw=(await inspectXlsx(page,q3Files[i]))[0].cells;
    const zone=i?'지하':'8층';
    const lines=boxes.filter(b=>b.zone===zone).flatMap(b=>b.items.map(item=>[b.legacyBoxNumber,item]));
    for (const [j,[box,item]] of lines.entries()) {
      const n=j+4,s=base.cells['B'+n];
      assert.ok(catalog[item.model],item.model);
      assert.deepEqual([item.model,item.category,item.quantity],[base.cells['C'+n],base.cells['D'+n],base.cells['E'+n]]);
      assert.deepEqual([box,item.group,item.year,item.week,item.grade,item.note],
        [String(raw['A'+s]),raw['C'+s].replace('구분 없음','없음'),raw['D'+s]||'없음','없음',raw['E'+s].replace('등급없음','없음'),raw['H'+s]||'']);
    }
  }
  const report=await exported(page),matrix=report.sheets['Sorting LCD'];
  assert.deepEqual(report.imported.boxes,boxes);
  await action(page,'view','list');
  await action(page,'tab','2');
  assert.deepEqual(await previewRows(page),matrix.map(row=>row.map(String)));
  assert.deepEqual(await page.evaluate(()=>panelInventoryCounter.getSortingRows().map(sortingValues)),matrix.slice(1));
  reconcileSorting(matrix.slice(1),ref);
});

test('v2.3 · XLSX 선택 순서를 바꿔도 같은 구역과 박스 번호 유지',async t=>{
  const page=await openApp(t);
  await action(page,'import');
  await page.locator('#file').setInputFiles([...q3Files].reverse());
  await page.click('#submit');
  const {boxes}=await state(page);
  checkQuarterBoxes(boxes);
  assert.deepEqual(inventoryLines(boxes),inventoryLines(JSON.parse(readFileSync(snapshotPath,'utf8')).boxes));
});

for (const file of [workbookPath,snapshotPath]) {
  test('v2.3 · '+basename(file)+' 전체 복원, Q4 실사 및 Q3 원본 보관',async t=>{
    const page=await openApp(t);
    const {preview}=await upload(page,file);
    assert.match(preview,/157박스 · 424행 · 1456개 · 혼합 26박스/);
    const before=await state(page),snapshot=JSON.parse(readFileSync(snapshotPath,'utf8'));
    assert.equal(snapshot.version,2);
    assert.equal(snapshot.historyLog.length,1);
    assert.equal(snapshot.historyLog[0].summary,'2026년 3분기 공식 데이터 등록');
    assert.deepEqual([before.quarter.current,before.quarter.previous,before.quarter.auditActive,before.nextNumber],['2026-Q3','',false,1]);
    checkQuarterBoxes(before.boxes);
    assert.deepEqual(inventoryLines(before.boxes),inventoryLines(snapshot.boxes));
    if (file===snapshotPath) assert.deepEqual(before.boxes,snapshot.boxes);
    const [{cells:ref}]=await inspectXlsx(page,reference);
    reconcileSorting((await exported(page)).sheets['Sorting LCD'].slice(1),ref);
    await action(page,'quarter');
    assert.equal(await page.inputValue('#targetQuarter'),'2026-Q4');
    await action(page,'startQuarter');
    await page.click('#submit');
    await page.reload();
    const q4=await state(page);
    assert.deepEqual([q4.quarter.previous,q4.quarter.current,q4.quarter.auditActive,q4.quarter.confirmedOnly],
      ['2026-Q3','2026-Q4',true,true]);
    assert.deepEqual(q4.quarterArchives[0].boxes,before.boxes);
    assert.deepEqual(q4.quarterArchives[0].counts,q3Counts);
    checkQuarterBoxes(q4.boxes);
    for (const [idx,b] of q4.boxes.entries()) {
      assert.equal(b.audit.status,'pending');
      assert.deepEqual(b.audit.baselineItems,before.boxes[idx].items);
      assert.equal(b.audit.baselineQty,counts([b]).panels);
    }
    assert.equal((await exported(page)).total,0);
    await action(page,'scope','all');
    assert.equal((await exported(page)).total,q3Counts.panels);
  });
}

test('v2.3 · 5개 시트의 ZIP CRC·XML·수식 범위·저장된 계산값 및 모델별 합계',async t=>{
  const page=await openApp(t),sheets=await inspectXlsx(page,workbookPath);
  assert.deepEqual(sheets.map(s=>s.name),['요약 대시보드','Sorting LCD 집계표','박스 현황','박스별 재고 상세','모델별 합계']);
  const [dash,lcd,boxes,lines,models]=sheets;
  assert.equal(dash.cells.A1,'2026년 3분기 패널 재고 통합 정리');
  const snapshot=JSON.parse(readFileSync(snapshotPath,'utf8'));
  const last=q3Counts.rows+1;
  assert.deepEqual(sheets.map(s=>s.rows),[27,92,158,last+1,252]);
  assert.deepEqual(sheets.slice(1).map(s=>s.filter),['A1:AG89','A1:I158','A1:L'+last,'A1:H251']);
  for (const s of sheets.slice(1)) assert.equal(s.frozen,'frozen');
  for (const s of sheets) for (const [addr,formula] of Object.entries(s.formulas)) {
    assert.ok(formula && s.cells[addr]!=null,s.name+' '+addr+' 계산값');
    for (const match of formula.matchAll(/'박스별 재고 상세'!\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)/g)) {
      assert.equal(match[1],match[3]);
      assert.deepEqual([+match[2],+match[4]],[2,last]);
    }
  }
  const column=n=>n<=26?String.fromCharCode(n+64):'A'+String.fromCharCode(n+38);
  const row=(s,n,w)=>Array.from({length:w},(_,i)=>s.cells[column(i+1)+n]??'');
  assert.deepEqual(row(lcd,1,33),columns.map((c,i)=>i===31?'연도·세부내역':c));
  assert.deepEqual(row(dash,14,8),['합계',222,549,159,154,372,0,1456]);
  assert.deepEqual(row(dash,19,8),['지하',1089,1089,1089,0,267,822,'일치']);
  assert.match(dash.cells.C22,/1~37번.*267개.*38~123번.*822개/);
  assert.match(dash.cells.C27,/22건.*깨진 문자 0건/);
  assert.deepEqual([dash.cells.B8,dash.cells.C8,dash.cells.D8,dash.cells.E8],[157,26,57,1456]);
  assert.equal(lines.formulas['K'+(last+1)],'SUM(K2:K'+last+')');
  assert.equal(models.formulas.G252,'SUM(G2:G251)');
  for (const n of [90,91,92]) assert.equal(lcd.cells['F'+n],[367,1089,1456][n-90]);
  for (let j=6;j<=31;j++) {
    const c=column(j);
    assert.equal(lcd.formulas[c+'92'],'SUM('+c+'90:'+c+'91)');
    for (const n of [90,91]) if (![6,10,19].includes(j))
      assert.equal(lcd.formulas[c+n],'SUMIFS('+c+'$2:'+c+'$89,$A$2:$A$89,"'+(n===90?'8층':'지하')+'")');
  }
  const [{cells:ref}]=await inspectXlsx(page,reference);
  const rows=Array.from({length:88},(_,i)=>row(lcd,i+2,33));
  reconcileSorting(rows,ref);
  const expected=await page.evaluate(data=>sortingRows(data.boxes).map(sortingValues).map(r=>[r[0],+r[1],...r.slice(2)]),snapshot);
  assert.deepEqual(rows,expected);
  const groups=new Map();
  for (const [idx,b] of snapshot.boxes.entries()) {
    const n=idx+2;
    assert.equal(boxes.cells['G'+n],counts([b]).panels);
    assert.equal(boxes.formulas['G'+n],"SUMIFS('박스별 재고 상세'!$K$2:$K$425,'박스별 재고 상세'!$A$2:$A$425,A"+n+')');
    for (const i of b.items) {
      const [,inch,sku]=rows.find(r=>r[0]===b.zone && r[3]===i.model && r[4]===i.grade);
      const key=JSON.stringify([b.zone,inch,sku,i.model,i.group==='없음'?'구분 없음':i.group,i.category]);
      if (!groups.has(key)) groups.set(key,{qty:0,list:new Set()});
      groups.get(key).qty+=i.quantity;groups.get(key).list.add(b.code);
    }
  }
  for (let n=2;n<models.rows;n++) {
    const fields=row(models,n,8),key=JSON.stringify(fields.slice(0,6)),entry=groups.get(key);
    assert.ok(entry,key);
    assert.deepEqual(fields.slice(6),[entry.qty,[...entry.list].join(', ')],key);
    groups.delete(key);
  }
  assert.equal(groups.size,0);
  assert.equal(lines.cells.K426,1456);
  assert.equal(models.cells.G252,1456);
});

test('v2.3 · 저장·압축 ZIP, 데이터 설명자, 인라인·공유 문자열, 빈 열, XML·JSON 혼합 업로드',async t=>{
  const page=await openApp(t);
  const Zip=dependency('jszip'),zip=new Zip();
  const main='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  zip.file('xl/workbook.xml','<workbook xmlns="'+main+'" xmlns:r="'+rel+'"><sheets><sheet name="재고 상세" sheetId="17" r:id="data"/></sheets></workbook>');
  zip.file('xl/_rels/workbook.xml.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    '<Relationship Id="data" Type="'+rel+'/worksheet" Target="/xl/worksheets/sheet17.xml"/>'+
    '<Relationship Id="text" Type="'+rel+'/sharedStrings" Target="sharedStrings.xml"/></Relationships>');
  zip.file('xl/sharedStrings.xml','<sst xmlns="'+main+'"><si><r><t>G150</t></r><r><t>XTN03.5</t></r><rPh sb="0" eb="1"><t>발음</t></rPh></si></sst>');
  const inline=(ref,s)=>'<c r="'+ref+'" t="inlineStr"><is><t>'+s+'</t></is></c>';
  const head=['박스','항목명','구분','연도','등급','상세 분류','수량','비고'].map((s,i)=>inline('ABCDEFGH'[i]+1,s)).join('');
  zip.file('xl/worksheets/sheet17.xml','<worksheet xmlns="'+main+'"><sheetData><row r="1">'+head+'</row><row r="2"/>'+
    '<row r="10"><c r="A10"><v>1</v></c><c r="B10" t="s"><v>0</v></c>'+inline('C10',' 불량 ')+
    '<c r="F10" t="str"><f>"바코드 없음"</f><v>바코드 없음</v></c><c r="G10"><v>2</v></c>'+inline('H10','A &amp; B')+
    '</row><row r="11">'+inline('A11','총 수량')+'<c r="G11"><f>SUM(G2:G10)</f><v>2</v></c></row></sheetData></worksheet>');
  const inputs=[];
  for (const [i,compression] of ['STORE','DEFLATE'].entries()) {
    const buffer=await zip.generateAsync({type:'nodebuffer',compression,streamFiles:true,comment:'descriptor end'});
    assert.notEqual(buffer.indexOf(Buffer.from([80,75,7,8])),-1);
    inputs.push({name:'패널_재고_2026-11-01 '+(i?'연구소':'7층')+'.xlsx',mimeType:'application/octet-stream',buffer});
  }
  const [xml,json]=await page.evaluate(sample=>{
    const box=code=>makeBox(code,'8층',{items:[makeItem(sample)]});
    return [exportXml([box('X')],[]),JSON.stringify({...backupData(),boxes:[box('Y')]})];
  },sample);
  inputs.push({name:'data.xml',mimeType:'application/xml',buffer:Buffer.from(xml)},
    {name:'data.json',mimeType:'application/json',buffer:Buffer.from(json)});
  await action(page,'import');
  await page.locator('#file').setInputFiles(inputs);
  await page.waitForFunction(()=>!document.getElementById('submit').disabled || document.getElementById('error').textContent);
  assert.equal(await page.textContent('#error'),'');
  await page.click('#submit');
  const {boxes}=await state(page);
  assert.deepEqual(counts(boxes),{boxes:4,rows:4,panels:10,mixed:0});
  assert.deepEqual(boxes.map(b=>b.zone),['7층','연구소','8층','8층']);
  for (const b of boxes.slice(0,2)) {
    const [i]=b.items;
    assert.deepEqual([i.model,i.group,i.year,i.grade,i.category,i.note,i.quantity],
      ['G150XTN03.5','불량','없음','없음','바코드 없음','A & B',2]);
  }
  await action(page,'import');
  await page.locator('#file').setInputFiles({...inputs[0],buffer:inputs[0].buffer.subarray(0,50)});
  await page.waitForFunction(()=>!!document.getElementById('error').textContent);
  assert.ok(await page.locator('#submit').isDisabled());
  assert.deepEqual((await state(page)).boxes,boxes);
});

const v2Key='panel-inventory-counter-v2';
const activeBox=page=>page.evaluate(()=>active());
async function downloaded(page,selector) {
  const [file]=await Promise.all([page.waitForEvent('download'),page.locator(selector).click()]);
  const text=readFileSync(await file.path(),'utf8');
  return {name:file.suggestedFilename(),text};
}
async function changeAmount(page,value) {
  const amount=page.locator('#previewList .amount').first();
  await amount.fill(String(value));
  await amount.press('Enter');
}
async function checkScope(page,boxes,panels) {
  await action(page,'view','list');
  assert.deepEqual(await page.locator('#metrics .metricValue strong').allTextContents(),[String(boxes),String(panels)]);
  await action(page,'tab','1');
  assert.equal(sum((await page.locator('#results .count').allTextContents()).map(s=>s.match(/\d+/)[0])),panels);
  const label=(await state(page)).quarter.confirmedOnly?'4분기 확정 기준':'미확인 포함 전체 기준';
  assert.equal(await page.locator('.scopeBadge').innerText(),label);
  await action(page,'tab','2');
  assert.equal(await page.locator('.scopeBadge').innerText(),label);
  assert.equal(await page.locator('#sortingPreview .count').innerText(),`총 ${panels}개`);
  assert.equal(sum((await previewRows(page)).slice(1).map(r=>r[5])),panels);
  assert.equal(sum((await page.locator('.groupCard h3>span:last-child').allTextContents()).map(s=>s.match(/\d+/)[0])),panels);
  assert.equal(sum((await page.evaluate(()=>panelInventoryCounter.getSortingRows())).map(r=>r.total)),panels);
  const report=await exported(page);
  assert.equal(report.total,panels);
  assert.equal(report.imported.boxes.length,boxes);
  assert.equal(counts(report.imported.boxes).panels,panels);
  for (const [sheet,index] of [['박스 현황',6],['박스별 재고 상세',9],['모델별 합계',6],['Sorting LCD',5]])
    assert.equal(sum(report.sheets[sheet].slice(1).map(r=>r[index])),panels,sheet);
  await action(page,'view','work');
  return report;
}

describe('v2.2 분기 이식 · 실사',()=>{
  let q3,q4;
  before(async()=>{
    const page=await openApp();
    try {
      for (const input of inputs) await upload(page,join(directory,input.file));
      q3=await state(page);
      await action(page,'quarter');
      assert.equal(await page.locator('#targetQuarter').inputValue(),'2026-Q4');
      assert.equal(await page.locator('#autoAdvance').isChecked(),true);
      await action(page,'startQuarter');
      assert.equal((await state(page)).quarter.auditActive,false);
      await page.locator('#submit').click();
      q4=await state(page);
    } finally { await page.close(); }
  });
  const during=t=>openApp(t,{[v2Key]:q4});

  test('실제 71박스 원본 보관과 Excel·JSON 다운로드, 실사 시작 시 확정 0개',async t=>{
    const page=await during(t),data=await state(page);
    assert.equal(q3.quarter.current,'2026-Q3');
    assert.equal(data.quarter.current,'2026-Q4');
    assert.equal(data.quarter.previous,'2026-Q3');
    assert.equal(data.quarter.auditActive,true);
    assert.equal(data.quarter.confirmedOnly,true);
    assert.equal(data.quarter.startedBy,'기본 작업자');
    assert.ok(Date.parse(data.quarter.startedAt));
    assert.equal(data.historyLog[0].action,'분기이식');
    assert.equal(data.quarterArchives.length,1);
    const archive=data.quarterArchives[0];
    assert.equal(archive.label,'2026-Q3');
    assert.deepEqual(archive.counts,{boxes:71,panels:634,rows:203,mixed:9});
    assert.deepEqual(archive.boxes,q3.boxes);
    assert.equal(data.boxes.length,71);
    for (const [idx,b] of data.boxes.entries()) {
      assert.equal(b.audit.status,'pending');
      assert.deepEqual(b.audit.baselineItems,q3.boxes[idx].items);
      assert.equal(b.audit.baselineQty,counts([b]).panels);
    }
    assert.match(await page.locator('#auditBanner').innerText(),/0 \/ 71박스 확인 \(0%\)/);
    await checkScope(page,0,0);
    await action(page,'quarter');
    const xls=await downloaded(page,'[data-act=archiveExcel]');
    assert.match(xls.name,/^패널_재고_2026-Q3_\d{4}-\d\d-\d\d\.xls$/);
    assert.deepEqual(await page.evaluate(text=>parseImport(text,'Q3.xls').data.boxes,xls.text),q3.boxes);
    const json=await downloaded(page,'[data-act=archiveJson]');
    const saved=JSON.parse(json.text);
    assert.equal(saved.quarter.current,'2026-Q3');
    assert.deepEqual(saved.boxes,q3.boxes);
    assert.deepEqual(saved.quarterArchives,[]);
    assert.deepEqual(await page.evaluate(text=>parseImport(text,'Q3.json').data.boxes,json.text),q3.boxes);
  });

  test('8층-01 통과, 8층-02 4→2 수정 후 확정, 범위 전환과 Excel 17열',async t=>{
    const page=await during(t);
    assert.equal((await activeBox(page)).code,'8층-01');
    assert.match(await page.locator('#auditStrip').innerText(),/변동 없음 · 4분기 적용/);
    await action(page,'confirmAudit');
    const first=(await state(page)).boxes[0];
    assert.equal(first.audit.status,'unchanged');
    assert.equal(first.audit.verifiedBy,'기본 작업자');
    assert.ok(Date.parse(first.audit.verifiedAt));
    assert.equal((await state(page)).historyLog[0].action,'실사통과');
    assert.equal((await activeBox(page)).code,'8층-02');
    assert.equal((await activeBox(page)).items[0].quantity,4);
    await changeAmount(page,2);
    assert.equal((await activeBox(page)).audit.status,'pending');
    assert.match(await page.locator('#auditStrip').innerText(),/3분기 4개 → 2개 \(-2\)/);
    assert.match(await page.locator('#auditStrip').innerText(),/수정 내용으로 4분기 적용/);
    assert.deepEqual(await page.evaluate(()=>auditDiff(active())),{baselineQty:4,currentQty:2,delta:-2,changed:true});
    await checkScope(page,1,9);
    await action(page,'confirmAudit');
    const applied=await state(page);
    assert.equal(applied.boxes[1].audit.status,'modified');
    assert.equal(applied.historyLog[0].action,'실사수정');
    assert.equal(applied.historyLog[0].delta,-2);
    assert.match(applied.historyLog[0].summary,/3분기 4→2 \(-2\)/);
    assert.equal((await activeBox(page)).code,'8층-03');
    const report=await checkScope(page,2,11);
    const [head,one,two]=report.sheets['박스 현황'];
    assert.equal(head.length,17);
    assert.deepEqual(head.slice(-5),['실사상태','이전분기수량','증감','확인일시','확인자']);
    assert.deepEqual(one.slice(-5),['통과',9,0,first.audit.verifiedAt,'기본 작업자']);
    assert.deepEqual(two.slice(-5),['수정',4,-2,applied.boxes[1].audit.verifiedAt,'기본 작업자']);
    assert.ok(report.imported.historyLog.every(h=>['8층-01','8층-02'].includes(h.boxCode)));
    const file=await downloaded(page,'header [data-act=excel]');
    assert.match(file.name,/^패널_재고_2026-Q4_\d{4}-\d\d-\d\d\.xls$/);
    assert.deepEqual(await page.evaluate(text=>parseImport(text,'Q4.xls').data.boxes,file.text),report.imported.boxes);
    await action(page,'scope','all');
    const all=await checkScope(page,71,632);
    assert.equal(all.sheets['박스 현황'][3].at(-5),'미확인');
    await action(page,'scope','confirmed');
    await checkScope(page,2,11);
    assert.deepEqual((await state(page)).quarterArchives[0].boxes,q3.boxes);
  });

  test('원본 복원, 미확인 취소, 비움 적용, 신규 자동 확인과 JSON 실사 복구',async t=>{
    const page=await during(t);
    await action(page,'quarter');
    await page.locator('#autoAdvance').uncheck();
    await page.locator('#modal .modalFoot [data-act=close]').click();
    await action(page,'next');
    await changeAmount(page,2);
    await action(page,'restoreAudit');
    assert.deepEqual((await activeBox(page)).items,q3.boxes[1].items);
    assert.equal((await activeBox(page)).audit.status,'pending');
    await changeAmount(page,1);
    await action(page,'confirmAudit');
    assert.equal((await activeBox(page)).audit.status,'modified');
    await action(page,'restoreAudit');
    assert.equal((await activeBox(page)).audit.status,'unchanged');
    assert.deepEqual((await activeBox(page)).items,q3.boxes[1].items);
    await action(page,'resetAudit');
    assert.equal((await activeBox(page)).audit.verifiedAt,'');
    await page.locator('#auditStrip [data-act=emptyAudit]').click();
    assert.match(await page.locator('#modal').innerText(),/8층-02를 비움 처리하고 4분기 적용할까요/);
    await page.locator('#submit').click();
    assert.equal((await activeBox(page)).audit.status,'empty');
    assert.deepEqual((await activeBox(page)).items,[]);
    assert.equal((await state(page)).historyLog[0].delta,-4);
    await action(page,'new');
    await page.locator('#submit').click();
    const added=await activeBox(page);
    assert.equal(added.code,'8층-35');
    assert.equal(added.audit.status,'new');
    assert.equal(added.audit.baselineQty,0);
    await page.evaluate(item=>{receive(item);refresh();},sample);
    assert.equal((await activeBox(page)).audit.status,'new');
    await checkScope(page,2,3);
    const raw=await page.evaluate(()=>JSON.stringify(backupData()));
    const restored=await openApp(t);
    await upload(restored,{name:'Q4.json',mimeType:'application/json',buffer:Buffer.from(raw)});
    await restored.reload();
    const saved=await state(restored);
    assert.deepEqual(saved.quarter,(await state(page)).quarter);
    assert.deepEqual(saved.boxes,(await state(page)).boxes);
    assert.deepEqual(saved.quarterArchives[0].boxes,q3.boxes);
    await checkScope(restored,2,3);
  });


  test('동일 수량의 위치·항목 변경, 혼합 박스 부분 수정과 박스 간 이동, 재확인 상태',async t=>{
    const page=await during(t);
    const result=await page.evaluate(item=>{
      const b=active(),second=db.boxes[1],diff=()=>auditDiff(b).changed;
      b.items.reverse();
      const reordered=diff();
      const changes=Object.entries({model:'다른모델',group:'기타',year:'24',week:'13',grade:'P',category:'다른 분류',note:'검사'})
        .map(([key,value])=>{
          const i=b.items[1],old=i[key];
          i[key]=value;
          const changed=diff();
          i[key]=old;
          return changed;
        });
      updateBox(b.id,{location:'P-2'});
      const location=diff();
      updateBox(b.id,{location:'',zone:'7층'});
      const zone=diff();
      receive(item);undo();outbound(b.id,b.items[0].id,1,'출고');
      moveItems(second.id,second.items[0].id,1,b.id);
      const modified=auditDiff(b);
      const pending=[b,second].map(x=>x.audit.status);
      reviseAudit(b.id,true);reviseAudit(second.id,true);
      db.quarter.autoAdvance=false;
      confirmAudit(second.id);
      prefs.actor='재확인자';
      updateBox(second.id,{location:'P-9'});
      const moved=structuredClone(second.audit);
      updateBox(second.id,{location:''});
      const back=second.audit.status;
      outbound(second.id,second.items[0].id,4,'삭제','삭제');
      return {reordered,changes,location,zone,modified,pending,moved,back,end:second.audit.status};
    },sample);
    assert.equal(result.reordered,false);
    assert.ok(result.changes.every(Boolean));
    assert.ok(result.zone && result.location);
    assert.deepEqual(result.modified,{changed:true,currentQty:9,baselineQty:9,delta:0});
    assert.deepEqual(result.pending,['pending','pending']);
    assert.equal(result.moved.verifiedBy,'재확인자');
    assert.equal(result.moved.status,'modified');
    assert.equal(result.back,'unchanged');
    assert.equal(result.end,'empty');
    assert.deepEqual((await state(page)).quarterArchives[0].boxes,q3.boxes);
  });

  test('목록 상태 필터·빠른 통과와 같은 구역 우선 이동',async t=>{
    const page=await during(t);
    await page.selectOption('#zone','지하');
    await action(page,'view','list');
    await action(page,'filterAudit','changed');
    assert.equal(await page.locator('[data-card]').count(),1);
    assert.equal(await page.locator('[data-act=quickPass]').count(),0);
    await action(page,'view','work');
    await action(page,'confirmAudit');
    assert.equal((await activeBox(page)).code,'지하-01');
    await action(page,'view','list');
    await action(page,'filterAudit','pending');
    assert.equal(await page.locator('[data-card]').count(),70);
    await action(page,'quickPass',q4.boxes[1].id);
    assert.equal((await activeBox(page)).code,'8층-03');
    await action(page,'filterAudit','confirmed');
    assert.deepEqual(await page.locator('.auditBadge').allTextContents(),['수정 0','통과']);
    await page.locator('#auditBanner [data-act=nextPending]').click();
    assert.equal((await activeBox(page)).code,'8층-04');
    await action(page,'view','list');
    await action(page,'filterAudit','');
    assert.equal(await page.locator('[data-card]').count(),71);
  });

  test('마감 시 미확인 유지와 명시적 일괄 통과, 연도 변경 및 최근 8개 보관',async t=>{
    const page=await during(t);
    await action(page,'confirmAudit');
    await action(page,'quarter');
    await action(page,'finishQuarter');
    assert.equal(await page.locator('#passPending').isChecked(),false);
    assert.match(await page.locator('#modal').innerText(),/미확인 70박스/);
    await page.locator('#submit').click();
    const closed=await state(page);
    assert.equal(closed.quarter.auditActive,false);
    assert.equal(closed.boxes.filter(b=>b.audit.status==='pending').length,70);
    assert.equal(closed.historyLog[0].action,'실사마감');
    assert.equal(await page.locator('#auditBanner').isVisible(),false);
    assert.equal((await exported(page)).total,634);
    await action(page,'quarter');
    assert.equal(await page.locator('#targetQuarter').inputValue(),'2027-Q1');
    await action(page,'startQuarter');
    await page.locator('#submit').click();
    await action(page,'quarter');
    await action(page,'finishQuarter');
    await page.locator('#passPending').check();
    await page.locator('#submit').click();
    assert.ok((await state(page)).boxes.every(b=>b.audit.status==='unchanged'));
    const labels=await page.evaluate(()=>{
      for (let i=0;i<8;i++) {
        startQuarter(nextQuarter(db.quarter.current));
        finishQuarter();
      }
      return db.quarterArchives.map(a=>a.label);
    });
    assert.deepEqual(labels,['2028-Q4','2028-Q3','2028-Q2','2028-Q1','2027-Q4','2027-Q3','2027-Q2','2027-Q1']);
  });

  test('v2 구버전 기본값, 빈 재고 이식 차단, 분기 이름 변경과 잘못된 백업 거부',async t=>{
    const page=await openApp(t);
    await action(page,'quarter');
    assert.equal(await page.locator('[data-act=startQuarter]').isDisabled(),true);
    await page.fill('#currentQuarter','2026-Q4');
    await action(page,'saveQuarter');
    assert.equal(await page.locator('#quarterButton').innerText(),'2026-Q4');
    assert.equal(await page.locator('#targetQuarter').inputValue(),'2027-Q1');
    const old=structuredClone(q3);
    delete old.quarter;delete old.quarterArchives;
    for (const b of old.boxes) delete b.audit;
    const legacy=await openApp(t,{[v2Key]:old});
    assert.equal((await state(legacy)).quarter.auditActive,false);
    assert.equal((await exported(legacy)).total,634);
    const broken=structuredClone(q4);
    broken.boxes[0].audit.baselineQty=8;
    await assert.rejects(page.evaluate(b=>parseImport(JSON.stringify(b),'Q4.json'),broken),/이전 분기/);
  });


  test('Code.gs 관리자 이식 전파, 같은 버전에서 작업자별 통과·수정 병합, 마감과 시트 열',async t=>{
    const {sheets,push,pull}=localSheets();
    const manager=await openApp(t,{[v2Key]:q3});
    const payload=page=>page.evaluate(()=>syncPayload(db.pending));
    const submit=async page=>push({...await payload(page),token:'local-test'});
    const adopt=(page,remote)=>page.evaluate(s=>adoptState(validateData(s),[]),remote);
    const initial=await submit(manager);
    assert.ok(initial.ok && initial.accepted,initial.error);
    await adopt(manager,initial.state);
    await action(manager,'quarter');
    await action(manager,'startQuarter');
    await manager.locator('#submit').click();
    const rollover=await submit(manager);
    assert.ok(rollover.ok && rollover.accepted,rollover.error);
    const shared=pull();
    assert.equal(shared.quarter.auditActive,true);
    assert.equal(shared.quarter.current,'2026-Q4');
    assert.deepEqual(shared.quarterArchives[0].boxes,q3.boxes);
    assert.equal(push({baseRevision:initial.revision,boxes:[serverBox(8,2)]}).accepted,false);
    const a=await openApp(t),b=await openApp(t);
    for (const [page,actor] of [[a,'김담당'],[b,'이담당']]) {
      await adopt(page,shared);
      await action(page,'worker');
      await page.fill('#actor',actor);
      await page.locator('#submit').click();
      assert.equal(await page.locator('#quarterButton').innerText(),'2026-Q4 실사');
    }
    await action(a,'confirmAudit');
    await action(b,'next');
    await changeAmount(b,2);
    await action(b,'confirmAudit');
    const pa=await payload(a),pb=await payload(b);
    assert.equal(pa.baseRevision,pb.baseRevision);
    assert.equal(pa.boxes.length,1);assert.equal(pb.boxes.length,1);
    assert.equal(pa.quarterArchives,undefined);
    const sent=push({...pa,token:'local-test'});
    assert.ok(sent.ok && sent.accepted,sent.error);
    const merged=push({...pb,token:'local-test'});
    assert.ok(merged.ok && merged.accepted && merged.merged,merged.error);
    assert.deepEqual(merged.conflictBoxes,[]);
    const remote=pull();
    assert.deepEqual(remote.boxes.slice(0,2).map(x=>[x.audit.status,x.audit.verifiedBy]),[['unchanged','김담당'],['modified','이담당']]);
    assert.equal(remote.boxes[1].items[0].quantity,2);
    assert.deepEqual(remote.quarterArchives,shared.quarterArchives);
    const [head,one,two]=sheets.get('박스목록').rows;
    assert.deepEqual(head.slice(-5),["'실사상태","'이전분기수량","'증감","'확인시각","'확인자"]);
    assert.deepEqual(one.slice(-5),["'통과",9,0,"'"+remote.boxes[0].audit.verifiedAt,"'김담당"]);
    assert.deepEqual(two.slice(-5),["'수정",4,-2,"'"+remote.boxes[1].audit.verifiedAt,"'이담당"]);
    const broken=structuredClone(remote.boxes[1]);
    broken.audit.baselineItems[0].quantity=9;
    assert.equal(push({baseRevision:remote.revision,boxes:[broken]}).ok,false);
    broken.audit.baselineQty=9;
    assert.equal(push({baseRevision:remote.revision,boxes:[broken]}).ok,false,'이식 원본은 덮어쓸 수 없음');
    const mismatch=structuredClone(remote.boxes[0]);
    mismatch.items[0].note='변경됨';
    assert.equal(push({baseRevision:remote.revision,boxes:[mismatch]}).ok,false,'내용이 다르면 통과할 수 없음');
    const badArchive=structuredClone(remote.quarterArchives);
    badArchive[0].counts.panels=0;
    assert.equal(push({baseRevision:remote.revision,quarterArchives:badArchive}).ok,false);
    assert.equal(push({baseRevision:remote.revision,quarter:{...remote.quarter,current:'2026-Q9'}}).ok,false);
    assert.equal(pull().revision,remote.revision);
    await adopt(manager,remote);
    await checkScope(manager,2,11);
    await manager.evaluate(()=>finishQuarter());
    assert.ok((await submit(manager)).accepted);
    assert.equal(pull().quarter.auditActive,false);
    assert.equal(push({baseRevision:remote.revision,boxes:[remote.boxes[2]]}).accepted,false);
  });

  test('분기 미지원 서버에는 전송 보류, 업데이트 후 재시도와 기기별 집계 범위 유지',async t=>{
    const {push,pull}=localSheets(),manager=await during(t),worker=await openApp(t);
    let old=true;
    const methods=[];
    for (const page of [manager,worker]) {
      await page.route('https://example.test/exec**',async route=>{
        const request=route.request();
        methods.push(request.method());
        const data=request.method()==='POST'?push(request.postDataJSON()):pull();
        if (old) {delete data.quarter;delete data.quarterArchives;}
        await route.fulfill({json:data,headers:{'Access-Control-Allow-Origin':'*'}});
      });
      await page.evaluate(()=>{prefs.syncUrl='https://example.test/exec';prefs.token='local-test';});
    }
    await action(manager,'scope','all');
    const sync=(page,mode)=>page.evaluate(async mode=>{
      await syncNow(mode);
      return {pending:db.pending.length,message:syncMessage};
    },mode);
    const blocked=await sync(manager,'push');
    assert.ok(blocked.pending>0);
    assert.match(blocked.message,/Apps Script v2.2/);
    assert.deepEqual(methods,['GET']);
    assert.equal(pull().revision,0);
    old=false;
    const result=await sync(manager,'push');
    assert.equal(result.pending,0,result.message);
    assert.equal((await state(manager)).quarter.confirmedOnly,false);
    await sync(worker,'pull');
    assert.equal((await state(worker)).quarter.confirmedOnly,true);
    assert.equal((await state(worker)).quarter.current,'2026-Q4');
    await action(worker,'confirmAudit');
    const sent=await sync(worker,'push');
    assert.equal(sent.pending,0,sent.message);
    await sync(manager,'pull');
    assert.equal((await state(manager)).quarter.confirmedOnly,false);
    assert.equal((await state(manager)).boxes[0].audit.status,'unchanged');
    assert.deepEqual((await state(manager)).quarterArchives[0].boxes,q3.boxes);
  });

  test('실사 중 320·390·1280·1440px 가로 넘침, 상단 기본 작업자·동기화와 실사 버튼 잘림 없음',async t=>{
    const page=await during(t);
    await action(page,'confirmAudit');
    await changeAmount(page,2);
    for (const width of [320,390,1280,1440]) {
      await page.setViewportSize({width,height:844});
      await page.waitForFunction(mobile=>document.getElementById('auditStrip').previousElementSibling.id===
        (mobile?'strip':'previewTitle'),width<1080);
      const checkLayout=async()=>{
        const info=await page.evaluate(()=>{
          const rect=sel=>document.querySelector(sel).getBoundingClientRect();
          const clipped=[...document.querySelectorAll('header button,#workerName,#syncButton span,#auditBanner button,#auditStrip button,#modal[open] button')]
            .filter(el=>el.scrollWidth>el.clientWidth+1 || el.getBoundingClientRect().right>innerWidth+1)
            .map(el=>el.textContent);
          return {overflow:document.documentElement.scrollWidth>innerWidth,clipped,
            worker:document.getElementById('workerName').textContent,
            sameRow:Math.abs(rect('header [data-act=worker]').top-rect('#syncButton').top)<4,
            row2:rect('#quarterButton').top>rect('#syncButton').bottom,
            modalFits:!document.getElementById('modal').open || document.getElementById('modal').scrollWidth<=document.getElementById('modal').clientWidth};
        });
        assert.deepEqual(info,{overflow:false,clipped:[],worker:'기본 작업자',sameRow:true,row2:width<=780,modalFits:true},width+'px');
      };
      await action(page,'view','work');
      await checkLayout();
      await action(page,'view','list');
      for (const tab of ['0','1','2','3']) {
        await action(page,'tab',tab);
        await checkLayout();
      }
      await action(page,'view','work');
      await action(page,'quarter');
      await checkLayout();
      await page.locator('#modal .modalFoot [data-act=close]').click();
      // Pending sync text is wider than local mode. Both states must fit.
      await page.evaluate(()=>{prefs.syncUrl='https://example.test';drawStatus();});
      await checkLayout();
      await page.evaluate(()=>{prefs.syncUrl='';drawStatus();});
    }
  });
});

const q4Dir=process.env.PANEL_Q4_DIR || join(directory,'2026 4분기');
const q4WorkbookPath=join(q4Dir,'2026년_4분기_패널_재고_통합정리.xlsx');
const q4SnapshotPath=join(q4Dir,'2026-Q4_앱불러오기용.json');
const q4Counts={boxes:160,rows:430,panels:1446,mixed:29};

test('신규 접속 시 2026-Q4 기본 베이스 데이터(160박스·1,446개, 지하1~123·8층124~158) 자동 로드 및 자동 전환',async t=>{
  const page=await openApp(t,{},{withBase:true});
  const loaded=await state(page);
  assert.equal(loaded.quarter.current,'2026-Q4');
  assert.equal(loaded.quarter.previous,'2026-Q3');
  assert.equal(loaded.quarter.auditActive,false);
  assert.equal(loaded.quarterArchives.length,1);
  assert.equal(loaded.quarterArchives[0].label,'2026-Q3');
  assert.deepEqual(counts(loaded.quarterArchives[0].boxes),q3Counts);
  assert.deepEqual(counts(loaded.boxes),q4Counts);
  assert.equal(loaded.boxes[0].code,'지하-01');
  assert.equal(loaded.boxes[122].code,'지하-123');
  assert.equal(loaded.boxes[123].code,'8층-124');
  assert.equal(loaded.boxes[157].code,'8층-158');
  assert.equal(loaded.boxes[158].code,'8층-30');
  assert.equal(loaded.boxes[158].items.length,0);
  assert.equal(loaded.boxes[159].code,'8층-33');
  assert.equal(loaded.boxes[159].items.length,0);

  // Box picker searches by model/defect & ranks numeric jump cleanly across global 1~158 codes.
  await page.locator('#code').click();
  await page.locator('#jump').fill('노란얼룩');
  const stainTexts=await page.locator('#boxList button').allInnerTexts();
  assert.ok(stainTexts.length>0 && stainTexts.every(s=>s.includes('노란얼룩')));
  await page.locator('#jump').fill('124');
  assert.equal(await page.locator('#boxList button b').first().innerText(),'8층-124');
  await page.locator('#jump').fill('158');
  assert.equal(await page.locator('#boxList button b').first().innerText(),'8층-158');
  await page.locator('#jump').fill('15');
  assert.equal(await page.locator('#boxList button b').first().innerText(),'지하-15');
  await page.keyboard.press('Escape');

  // New box modal continues global 1~158 numbering (지하-159 / 8층-159).
  await action(page,'new');
  assert.equal(await page.locator('#newCode').inputValue(),'지하-159');
  await page.locator('#newZone').selectOption('8층');
  assert.equal(await page.locator('#newCode').inputValue(),'8층-159');
  await page.locator('#modal .modalFoot [data-act=close]').click();

  // Existing localStorage with untouched Q3 seed auto-upgrades to Q4 on reload.
  const q3Seed=JSON.parse(readFileSync(snapshotPath,'utf8'));
  await page.evaluate(([k,v])=>localStorage.setItem(k,JSON.stringify(v)),[v2Key,q3Seed]);
  await page.reload();
  const upgradedFromQ3=await state(page);
  assert.equal(upgradedFromQ3.quarter.current,'2026-Q4');
  assert.equal(upgradedFromQ3.boxes[123].code,'8층-124');
  assert.equal(upgradedFromQ3.boxes[157].code,'8층-158');

  // Existing localStorage with pre-renumbered Q4 (8층-01..37, 1,446 panels) auto-upgrades to 1~158 on reload.
  const preRenumber=structuredClone(loaded);
  preRenumber.boxes.forEach(b=>{
    if (b.zone==='8층' && b.legacyCode) b.code='8층-'+b.legacyCode.replace('8층-','').padStart(2,'0');
  });
  await page.evaluate(([k,v])=>localStorage.setItem(k,JSON.stringify(v)),[v2Key,preRenumber]);
  await page.reload();
  const upgradedFromPre=await state(page);
  assert.equal(upgradedFromPre.boxes[123].code,'8층-124');
  assert.equal(upgradedFromPre.boxes[157].code,'8층-158');

  // Explicit reset keeps empty state across reload (never re-seeds unexpectedly).
  await page.locator('#dataMenu summary').click();
  await action(page,'clearData');
  await page.locator('#confirmReset').fill('초기화');
  await page.locator('#submit').click();
  await page.reload();
  assert.equal((await state(page)).boxes.length,0);

  // 1-click base data button in Import modal restores full Q4 dataset immediately.
  await action(page,'import');
  await page.locator('#modal [data-act="loadBase"]').click();
  const restored=await state(page);
  assert.equal(restored.quarter.current,'2026-Q4');
  assert.equal(restored.boxes[0].code,'지하-01');
  assert.equal(restored.boxes[123].code,'8층-124');
  assert.equal(restored.boxes[157].code,'8층-158');
  assert.deepEqual(counts(restored.boxes),q4Counts);
});

const q4Range=(a,b)=>Array.from({length:b-a+1},(_,i)=>a+i);
const q4Cols='L M N O P Q R S T U V W X Y Z AA AB AC AD AE AF AG AH AI AJ'.split(' ');

// inspectXlsx already parses every XML/relationship in Chromium and verifies ZIP CRCs.
// Check the native Excel structures, including the VML part and actual <v> presence.
async function checkQ4Package(page,sheets) {
  const Zip=dependency('jszip');
  const [original,actual]=await Promise.all([reference,q4WorkbookPath].map(p=>Zip.loadAsync(readFileSync(p))));
  const files=zip=>Object.keys(zip.files).filter(p=>!zip.files[p].dir).sort();
  assert.deepEqual(files(actual),files(original));
  const get=(zip,path)=>zip.file(path).async('string');
  for (const path of files(original)) {
    if (/^xl\/(worksheets\/sheet[123]\.xml|sharedStrings\.xml|calcChain\.xml|comments1\.xml|drawings\/vmlDrawing1\.vml)$/.test(path)) continue;
    assert.ok((await original.file(path).async('nodebuffer')).equals(await actual.file(path).async('nodebuffer')),path);
  }
  const {xml2js}=dependency('xml-js');
  const parse=text=>xml2js(text,{compact:true,attributesKey:'a',textKey:'text'});
  const sst=parse(await get(actual,'xl/sharedStrings.xml')).sst;
  assert.equal(sst.si.length,+sst.a.uniqueCount);
  const ids=[];
  for (const [i,sheet] of sheets.entries()) {
    const path='xl/worksheets/sheet'+(i+1)+'.xml';
    const source=parse(await get(original,path)).worksheet,doc=parse(await get(actual,path)).worksheet;
    for (const key of ['sheetViews','sheetFormatPr','cols','pageMargins','phoneticPr','legacyDrawing'])
      assert.deepEqual(doc[key],source[key],sheet.name+' '+key);
    assert.equal(doc.dimension.a.ref,['B2:AM201','B2:G86','B2:G350'][i]);
    sheet.merges=[doc.mergeCells.mergeCell].flat().map(m=>m.a.ref).sort();
    assert.equal(sheet.merges.length,+doc.mergeCells.a.count);
    sheet.styles={};
    for (const [j,row] of doc.sheetData.row.entries()) {
      assert.equal(+row.a.r,j+2);
      assert.equal(row.a.ht,i===0 && j+2<=77?'16.5':'21.95');
      for (const cell of row.c) {
        const {r,t,s}=cell.a;
        assert.ok(!Object.hasOwn(sheet.styles,r),r);
        assert.equal(Number(r.match(/\d+$/)[0]),j+2,r);
        sheet.styles[r]=Number(s);
        if (t==='s') {
          assert.match(cell.v.text,/^\d+$/,r);
          assert.ok(+cell.v.text<sst.si.length,r);
          ids.push(+cell.v.text);
        }
        if (cell.f) {
          assert.ok(cell.f.text && !cell.f.a && cell.v && !Array.isArray(cell.v),r);
          const isText=/^(_xlfn\.XLOOKUP|")/.test(cell.f.text);
          assert.equal(t??'n',isText?'str':'n',r);
          if (isText) assert.equal(sheet.cells[r]??'',cell.v.text??'',r);
          else assert.match(cell.v.text,/^\d+$/,r);
        }
      }
    }
    if (!i) {
      assert.equal(doc.autoFilter.a.ref,'G3:J201');
      assert.equal(doc.legacyDrawing.a['r:id'],'rId1');
      assert.deepEqual(doc.conditionalFormatting.map(f=>f.cfRule),source.conditionalFormatting.map(f=>f.cfRule));
      assert.equal(doc.conditionalFormatting[1].a.sqref,'Y4:Y14 Y19:Y77');
    } else {
      assert.deepEqual(sheet.merges,['B2:E2']);
      assert.deepEqual(sheet.formulas,{});
      assert.equal(sheet.filter,undefined);
    }
  }
  assert.equal(ids.length,+sst.a.count);
  assert.equal(new Set(ids).size,sst.si.length);
  const chain=parse(await get(actual,'xl/calcChain.xml')).calcChain.c;
  assert.ok(chain.every(c=>c.a.i==='1'));
  assert.deepEqual(chain.map(c=>c.a.r).sort(),Object.keys(sheets[0].formulas).sort());
  const comments=await get(actual,'xl/comments1.xml');
  assert.equal(comments,(await get(original,'xl/comments1.xml')).replace('ref="Y43"','ref="Y44"'));
  assert.match(await page.evaluate(text=>new DOMParser().parseFromString(text,'application/xml')
    .getElementsByTagNameNS('*','comment')[0].textContent,comments),/바코드 없음$/);
  const vml=await get(actual,'xl/drawings/vmlDrawing1.vml');
  assert.deepEqual(await page.evaluate(text=>{
    const doc=new DOMParser().parseFromString(text,'application/xml');
    const tag=name=>doc.getElementsByTagNameNS('urn:schemas-microsoft-com:office:excel',name)[0];
    return [!!doc.querySelector('parsererror'),tag('ClientData').getAttribute('ObjectType'),+tag('Row').textContent,
      +tag('Column').textContent,tag('Anchor').textContent.split(',').map(Number)];
  },vml),[false,'Note',43,24,[16,17,42,12,17,64,46,3]]);
  assert.match(vml,/margin-top:699\.75pt/);
  assert.doesNotMatch(vml,/#(?:REF!|NAME\?|VALUE!|DIV\/0!|N\/A)/i);
}

function checkQ4Base(base,expected) {
  const fields=['B','C','D','E'];
  assert.equal(base.rows,expected.length+2);
  assert.equal(base.cells.B2,base.name);
  assert.deepEqual(fields.map(c=>base.cells[c+3]),['박스 번호','모델명','상세분류','수량']);
  assert.equal(Object.keys(base.cells).length,5+expected.length*4);
  for (const [i,row] of expected.entries()) {
    assert.deepEqual(fields.map(c=>base.cells[c+(i+4)]),row,base.name+' '+(i+4));
    assert.deepEqual(fields.map(c=>base.styles[c+(i+4)]),[3,4,4,5]);
  }
  for (const c of fields) assert.deepEqual([base.styles[c+2],base.styles[c+3]],[8,2]);
}

function checkQ4Zone({main,base,ref,boxes,app,expectedMerges,formula},top) {
  const zone=top?'8층':'지하',total=top?371:1075;
  const [modelCol,groupCol,detailCol,qtyCol]=top?'BCDE':'GHIJ';
  const title=top?2:17,header=title+1,totals=title+3,first=totals+1,end=top?14:77;
  const detailEnd=top?32:201,baseEnd=top?86:350;
  const models=top?[...q4Range(6,13).map(r=>ref['M'+r]),'M215HAN01.2']
    :[...q4Range(20,75).map(r=>ref['M'+r]),'P270HVN01.0'];
  const zoneBoxes=boxes.filter(b=>b.zone===zone && b.items.length)
    .sort((a,b)=>Number(a.code.split('-')[1])-Number(b.code.split('-')[1]));
  assert.deepEqual(zoneBoxes.map(b=>b.code),q4Range(top?124:1,top?158:123).map(n=>zone+'-'+String(n).padStart(2,'0')));
  const lines=zoneBoxes.flatMap(b=>b.items.map(i=>[Number(b.code.split('-')[1]),i.model,i.category,i.quantity]));
  checkQ4Base(base,lines);
  const baseRows=q4Range(4,baseEnd),data=base.cells;
  assert.equal(sum(baseRows.map(n=>data['E'+n])),total);
  assert.deepEqual(new Set(lines.map(line=>line[1])),new Set(models));
  const {cells:v,styles}=main;
  assert.deepEqual([v[modelCol+2],v['M'+title]],[zone+' 재고',zone+' 재고']);
  const left=[modelCol,groupCol,detailCol,qtyCol];
  assert.deepEqual(left.map(c=>v[c+3]),['모델명','구분','상세분류','수량']);
  for (const c of left) assert.deepEqual([styles[c+2],styles[c+3]],[9,2]);

  // These are indices in the app's existing sortingValues(), not generator mappings.
  const indices=top?[7,8,10,14,16,19,22,23,24,25,26,27,28]
    :[6,7,8,10,11,12,13,14,15,16,17,19,20,21,22,23,24,25,26,27,28,30];
  const cols=q4Cols.slice(3,3+indices.length);
  const fixed=top?['품목코드','모델','현재 수량','불량화소\nSpecOut','B존 불량화소']
    :['품목코드','모델','현재 수량','양품','불량화소\nSpecOut','B존 불량화소'];
  fixed.forEach((label,i)=>{
    const c=q4Cols[i];
    assert.equal(v[c+header],label);
    expectedMerges.push(c+header+':'+c+(i?header+1:totals));
    for (const r of q4Range(header,i?header+1:totals)) {
      const wrap=r===header && label.includes('\n');
      assert.equal(styles[c+r],c==='O'?(wrap?24:25):(wrap?18:17),c+r);
      if (r>header) assert.equal(v[c+r],undefined);
    }
  });
  for (const [i,index] of indices.entries()) {
    if (index<10) continue;
    const c=cols[i],label=top && index===28?'나사 홀 없음':[17,30].includes(index)?'기타':columns[index];
    assert.equal(v[c+(header+1)],label);
    assert.deepEqual([styles[c+header],styles[c+(header+1)]],[15,16]);
  }
  assert.equal(v['M'+totals],'총 수량');
  assert.equal(styles['M'+totals],19);
  let row=4;
  const used=[];
  for (const [i,model] of models.entries()) {
    const r=i+first,start=row;
    const categories=[...new Set(lines.filter(line=>line[1]===model).map(line=>line[2]))];
    if (categories.length>1) expectedMerges.push(modelCol+start+':'+modelCol+(start+categories.length-1));
    const sources=new Map();
    for (const category of categories) {
      const index=columns.indexOf(app.buckets[JSON.stringify([zone,model,category])]);
      assert.ok(indices.includes(index),model+' '+category);
      const group=/^(양품$|기타$|불량화소)/.test(category)?undefined:index<18?'불량':'폐기';
      assert.deepEqual(left.slice(0,3).map(c=>v[c+row]),[row===start?model:undefined,group,category],zone+' '+row);
      assert.deepEqual(left.map(c=>styles[c+row]),[categories.length>1?7:1,1,1,10]);
      const range=c=>`'${base.name}'!$${c}$4:$${c}$${baseEnd}`;
      const expression=`SUMIFS(${range('E')},${range('C')},$${modelCol}$${start},${range('D')},${detailCol}${row})`;
      const hits=baseRows.filter(n=>data['C'+n]===v[modelCol+start] && data['D'+n]===v[detailCol+row]);
      assert.ok(hits.length,qtyCol+row);
      formula(qtyCol+row,expression,sum(hits.map(n=>data['E'+n])));
      if (!sources.has(index)) sources.set(index,[]);
      sources.get(index).push(row++);
    }

    assert.equal(v['M'+r],model);
    assert.deepEqual(['L','M','N'].map(c=>styles[c+r]),[29,21,22]);
    const originalRow=q4Range(2,85).find(n=>ref['AM'+n]===model);
    const blankKey=originalRow!==undefined && !ref['AL'+originalRow];
    const lookup=blankKey?'$AM$86:$AM$102,$AL$86:$AL$102':'$AM:$AM,$AL:$AL';
    const match=q4Range(blankKey?86:2,102).find(n=>v['AM'+n]===v['M'+r]);
    const sku=match===undefined?'':v['AL'+match];
    assert.equal(sku,app.skus[model],model);
    if (r!==end) assert.equal(sku,ref['L'+(top?r:r-1)]??'',model);
    formula('L'+r,`_xlfn.XLOOKUP(M${r},${lookup},"")`,sku);

    const sorted=app.rows.filter(line=>line[0]===zone && line[3]===model);
    assert.ok(sorted.length,model);
    for (const [j,index] of indices.entries()) {
      const address=cols[j]+r,refs=sources.get(index)??[];
      assert.equal(styles[address],r===first?(j?23:27):(j?14:28),address);
      const expression=refs.length?'SUM('+refs.map(n=>'$'+qtyCol+'$'+n).join(',')+')':'0';
      formula(address,expression,sum(refs.map(n=>v[qtyCol+n])));
      assert.equal(v[address],sum(sorted.map(line=>line[index])),zone+' '+model+' '+columns[index]);
      used.push(...refs);
    }
    formula('N'+r,`SUM(O${r}:${cols.at(-1)}${r})`,sum(cols.map(c=>v[c+r])));
    assert.equal(v['N'+r],sum(sorted.map(line=>line[5])),zone+' '+model);
  }
  assert.equal(row,detailEnd+1);
  assert.deepEqual(used.sort((a,b)=>a-b),q4Range(4,detailEnd));
  assert.equal(sum(used.map(r=>v[qtyCol+r])),total);
  for (const c of ['N',...cols]) {
    assert.equal(styles[c+totals],c==='O'?26:20);
    formula(c+totals,`SUM(${c}${first}:${c}${end})`,sum(q4Range(first,end).map(r=>v[c+r])));
  }
  assert.equal(v['N'+totals],total);
  const groups=top?[['불량','Q','S'],['폐기','T','AA']]:[['불량','R','Y'],['폐기','Z','AJ']];
  for (const [label,from,to] of groups) {
    expectedMerges.push(from+header+':'+to+header);
    const prefix=label+' 총 수량 : ',groupCols=cols.slice(cols.indexOf(from),cols.indexOf(to)+1);
    formula(from+header,`"${prefix}"&SUM(${from}${totals}:${to}${totals})`,prefix+sum(groupCols.map(c=>v[c+totals])));
    for (const c of groupCols.slice(1)) assert.equal(v[c+header],undefined);
  }
}

test('2026-Q4 통합 정리 엑셀(3시트·1~158번) 서식·수식·저장값·분류 전수 대조 및 JSON 복원',async t=>{
  const page=await openApp(t);
  const snapshot=JSON.parse(readFileSync(q4SnapshotPath,'utf8'));
  assert.equal(snapshot.quarter.current,'2026-Q4');
  assert.deepEqual(counts(snapshot.boxes),q4Counts);
  assert.deepEqual(snapshot.boxes.filter(b=>!b.items.length).map(b=>b.code),['8층-30','8층-33']);
  const {preview}=await upload(page,q4SnapshotPath);
  assert.match(preview,/160박스 · 430행 · 1446개 · 혼합 29박스/);
  const imported=await state(page);
  assert.deepEqual(counts(imported.boxes),q4Counts);
  assert.deepEqual(inventoryLines(imported.boxes),inventoryLines(snapshot.boxes));
  const app=await page.evaluate(boxes=>{
    const buckets={},skus={};
    for (const box of boxes) for (const item of box.items) {
      buckets[JSON.stringify([box.zone,item.model,item.category])]=bucketOf(item);
      skus[item.model]=MODEL_CATALOG.get(modelKey(item.model))?.codes.default;
    }
    return {rows:sortingRows(boxes).map(sortingValues),buckets,skus};
  },snapshot.boxes);
  app.rows.forEach(checkRow);
  assert.deepEqual([6,7,8,9,18,5].map(i=>sum(app.rows.map(row=>row[i]))),[220,539,145,156,386,1446]);
  const sheets=await inspectXlsx(page,q4WorkbookPath);
  assert.deepEqual(sheets.map(s=>s.name),['재고 목록','8층 기초자료','지하 기초자료']);
  await checkQ4Package(page,sheets);
  const [main,upper,lower]=sheets,[{cells:ref}]=await inspectXlsx(page,reference);
  const v=main.cells;
  assert.deepEqual([main.filter,main.rows],['G3:J201',200]);
  for (const r of q4Range(2,85)) for (const c of ['AL','AM']) {
    assert.equal(v[c+r],ref[c+r],c+r);
    assert.equal(main.styles[c+r],29);
  }
  const supplement=new Set();
  for (const r of q4Range(86,102)) {
    const model=v['AM'+r],sku=v['AL'+r];
    assert.ok(sku && !supplement.has(model),model);
    assert.equal(sku,app.skus[model],model);
    assert.ok(!q4Range(2,85).some(n=>ref['AM'+n]===model && ref['AL'+n]),model);
    supplement.add(model);
  }
  const expectedMerges=[],checked=new Set();
  function formula(address,expression,result) {
    assert.ok(!checked.has(address),address);
    checked.add(address);
    assert.equal(main.formulas[address],expression,address);
    assert.equal(v[address]??'',result,address+' 저장값');
  }
  for (const base of [upper,lower])
    checkQ4Zone({main,base,ref,boxes:snapshot.boxes,app,expectedMerges,formula},base===upper);
  assert.deepEqual(checked,new Set(Object.keys(main.formulas)));
  assert.deepEqual(main.merges,expectedMerges.sort());
  for (const r of [15,16]) for (const c of q4Cols) assert.equal(v[c+r],undefined);
  assert.deepEqual([v.M44,v.Y44,v.M37,v.AI37,v.M77],['G150XTN03.5',1,'LM238WF1-SLK1',3,'P270HVN01.0']);
  assert.deepEqual([v.O20,v.O5+v.P20,v.P5+v.Q20,v.N5+v.N20],[220,539,145,1446]);
  assert.deepEqual([v.Q3,v.T3,v.R18,v.Z18],['불량 총 수량 : 21','폐기 총 수량 : 19','불량 총 수량 : 135','폐기 총 수량 : 367']);
});

test('v2.4 · 작업/전체목록 페이지 분리 및 QR(?box=...) 접속 시 즉시 박스·내용물 표시',async t=>{
  const page=await openApp(t,{},{withBase:true});
  // Page separation: default work page hides full list; list page hides workbench.
  assert.equal(await page.locator('#workbench').isVisible(),true);
  assert.equal(await page.locator('#listView').isHidden(),true);
  await action(page,'view','list');
  assert.equal(await page.locator('#workbench').isHidden(),true);
  assert.equal(await page.locator('#listView').isVisible(),true);
  assert.equal(await page.locator('[data-card]').count(),160);
  // Clicking '입력' on a box card switches straight back to work page with that box active.
  await page.locator('[data-card] [data-act="select"]').first().click();
  assert.equal(await page.locator('#workbench').isVisible(),true);
  assert.equal(await page.locator('#listView').isHidden(),true);

  // QR scan landing (?box=8층-124 and legacy ?box=8층-1) on mobile 390px immediately shows box & all items.
  await page.setViewportSize({width:390,height:844});
  await page.goto(appURL.href+'?box='+encodeURIComponent('8층-124'),{waitUntil:'load'});
  assert.equal((await activeBox(page)).code,'8층-124');
  assert.equal(await page.locator('#workbench').isVisible(),true);
  assert.equal(await page.locator('#listView').isHidden(),true);
  assert.equal(await page.locator('#picker .step.open').count(),0);
  assert.equal(await page.locator('#preview').evaluate(el=>el.classList.contains('expanded')),true);
  assert.equal(await page.locator('#previewList .item').count(),9);
  assert.equal(await page.locator('#previewList .item').first().isVisible(),true);

  // Legacy QR code (?box=8층-1) also resolves cleanly to 8층-124!
  await page.goto(appURL.href+'?box='+encodeURIComponent('8층-1'),{waitUntil:'load'});
  assert.equal((await activeBox(page)).code,'8층-124');
  assert.equal(await page.locator('#previewList .item').count(),9);

  // Unknown QR (?box=지하-999) warns user and opens box search instead of silently acting on wrong box.
  await page.goto(appURL.href+'?box='+encodeURIComponent('지하-999'),{waitUntil:'load'});
  assert.equal(await page.locator('#boxMenu').isVisible(),true);
  assert.equal(await page.locator('#jump').inputValue(),'지하-999');
  assert.match(await page.locator('#toast').innerText(),/지하-999.*찾을 수 없습니다/);

  // Guided flow starting from initial symptom auto-prompts missing model after grade instead of dead-ending.
  await page.goto(appURL.href+'?empty=1',{waitUntil:'load'});
  await action(page,'symptom','이물');
  assert.equal(await page.locator('#picker .step.open').getAttribute('data-step'),'year');
  await action(page,'year','26');
  assert.equal(await page.locator('#picker .step.open').getAttribute('data-step'),'grade');
  await action(page,'grade','Z');
  assert.equal(await page.locator('#picker .step.open').getAttribute('data-step'),'model');
  await action(page,'model',sample.model);
  assert.equal(await page.locator('#picker .step.open').getAttribute('data-step'),'qty');

  // Validation error in a closed step opens that step visibly.
  await page.fill('#qtyEdit','');
  assert.equal(await page.locator('#sum-qty').innerText(),'수량 입력');
  await action(page,'step','qty'); // close qty
  assert.equal(await page.locator('#picker .step.open').count(),0);
  await action(page,'apply');
  assert.equal(await page.locator('#picker .step.open').getAttribute('data-step'),'qty');

  // QR generated URL points to live HTTPS site when opened from file://.
  const qrHref=await page.evaluate(()=>qrUrlForBox({code:'8층-124'}));
  assert.equal(qrHref,'https://gravitt.github.io/panel-inventory-counter/?box='+encodeURIComponent('8층-124'));
});
