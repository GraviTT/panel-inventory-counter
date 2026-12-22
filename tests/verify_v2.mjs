// Run with node tests/verify_v2.mjs. Uses an isolated Playwright browser and read-only desktop inputs.
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import { readFileSync, existsSync, readdirSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, basename } from 'node:path';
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
  assert.equal(sourceOf('appsSource'),gs.trim().replaceAll('\r\n','\n'));
  const guide=readFileSync(new URL('../docs/GOOGLE_SHEETS_SYNC_GUIDE.md',import.meta.url),'utf8');
  assert.equal(sourceOf('guideSource'),guide.trim().replaceAll('\r\n','\n'));
});

// Prefer a project installation, then the bundled Codex runtime. Never download a browser.
async function launch() {
  const require=createRequire(import.meta.url);
  const runtime=join(homedir(),'.cache','codex-runtimes','codex-primary-runtime','dependencies','node');
  const {chromium}=require(require.resolve('playwright',{paths:[process.cwd(),runtime]}));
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
async function openApp(t,seed={}) {
  browser ??= await launch();
  const page=await browser.newPage({viewport:{width:1360,height:900}});
  if (t) t.after(()=>page.close());
  page.setDefaultTimeout(7000);
  page.on('pageerror',err=>errors.push(err.stack));
  await page.route(/^https?:/i,route=>route.abort());
  await page.addInitScript(data=>{
    for (const [key,value] of Object.entries(data)) localStorage.setItem(key,JSON.stringify(value));
  },seed);
  await page.goto(appURL.href);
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
  test('BOX-001~071 연속 번호, 634개, v2 재입력 후 원본 상세와 이력 보존',()=>{
    assert.deepEqual(counts(combined.boxes),{boxes:71,panels:634,rows:203,mixed:9});
    assert.deepEqual(combined.boxes.map(b=>b.code),Array.from({length:71},(_,i)=>'BOX-'+String(i+1).padStart(3,'0')));
    assert.deepEqual(combined.zones,[...zones,'지하']);
    assert.equal(combined.nextNumber,72);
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
      'RX097G-0102':'097015','BI097XN02 V.Y':'','NO9.7':''},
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
  assert.deepEqual(result.models,models.sort());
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
      assert.equal(r.itemCode,id?`12-${id}-${suffix}`:'',model+' '+r.grade);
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

test('한 화면 입력, 선택 주차, 수정·병합, 파레트, 엑셀과 JSON 복원',async t=>{
  const page=await openApp(t);
  assert.deepEqual((await state(page)).zones,zones);
  for (const id of ['modelQuery','group','years','grades','symptoms','qtyEdit'])
    assert.ok(await page.locator('#'+id).isVisible(),id);
  assert.deepEqual(await page.locator('#quickNotes button').allInnerTexts(),
    ['라벨교체품','제거불가','보호필름X','1 No Label','재검수 필요']);
  const shelf=page.getByLabel('파레트 / 세부 위치',{exact:true});
  assert.equal(await shelf.getAttribute('placeholder'),'파레트 / 위치');
  await shelf.fill('P-1 파레트');
  await shelf.press('Enter');
  await action(page,'model',sample.model);
  await page.selectOption('#group','불량');
  assert.equal(await page.locator('#weekInput').inputValue(),'');
  await page.fill('#weekInput','4');
  await action(page,'clearWeek');
  await action(page,'year','25');
  await page.fill('#weekInput','54');
  await action(page,'grade','Z');
  assert.match(await page.locator('#toast').innerText(),/주차/);
  await page.fill('#weekInput','14');
  await action(page,'grade','Z');
  await action(page,'symptom','이물');
  assert.match(await page.locator('#live').innerText(),/25년 14주 · Z등급/);
  await action(page,'quantity','3');
  await action(page,'apply');
  assert.equal(await page.locator('#weekInput').inputValue(),'');
  await page.fill('#weekInput','5');
  await action(page,'clearWeek');
  await action(page,'apply');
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
  assert.equal(after.boxes[0].code,'BOX-001');
  assert.equal(after.boxes[0].zone,'8층');
  assert.equal(after.boxes[34].code,'BOX-035');
  assert.equal(after.boxes[34].zone,'지하');
});
