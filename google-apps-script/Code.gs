// 패널 재고 v2.5 · 스프레드시트에 연결된 Apps Script
// 스크립트 속성에 SYNC_TOKEN을 등록하고 setup을 한 번 실행하세요.
const INVENTORY_TABS = ['박스목록', '재고상세', '변경이력', '_SYNC_STATE'];
const AUDIT_NAMES = {pending:'미확인',unchanged:'통과',modified:'수정',new:'신규',empty:'비움'};
const INVENTORY_ACTIONS = ['입고','출고','수정','박스생성','구역이동','박스간이동','삭제','엑셀가져오기','분기이식','실사통과','실사수정','실사마감'];

function setup() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book) throw new Error('스프레드시트에서 Apps Script를 열어 주세요.');
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SYNC_TOKEN')) throw new Error('스크립트 속성에 SYNC_TOKEN을 설정하세요.');
  props.setProperty('INVENTORY_SHEET_ID', book.getId());
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (!book.getSheetByName('_SYNC_STATE')) {
      if (INVENTORY_TABS.some(name => book.getSheetByName(name))) throw new Error('새 스프레드시트를 사용하세요.');
      writeInventory_(book, emptyInventory_());
    } else {
      readInventory_(book);
    }
  } finally { lock.releaseLock(); }
}

function inventoryWeek_(value) {
  const s=String(value == null ? '' : value).trim();
  if (!s || s==='없음') return '없음';
  if (!/^\d{1,2}$/.test(s) || +s<1 || +s>53) throw new Error('주차는 1~53 사이의 숫자로 입력하세요.');
  return s.padStart(2,'0');
}

function emptyInventory_() {
  return { revision: 0, updatedAt: '', boxes: [], historyLog: [], zones: ['8층','7층','지하 2층','지하 3층','연구소'],
    quarter: {current:'2026-Q3',previous:'',auditActive:false,startedAt:'',startedBy:'',confirmedOnly:true,autoAdvance:true},
    quarterArchives: [], quarterRevision: 0,
    deletedBoxes: [], boxRevisions: {}, zoneRevision: 0 };
}

function publicState_(state) {
  const {revision,updatedAt,boxes,historyLog,zones,deletedBoxes,quarter,quarterArchives} = state;
  return {revision,updatedAt,boxes,historyLog,zones,deletedBoxes,quarter,quarterArchives};
}

function check_(ok) { if (!ok) throw new Error('잘못된 재고 데이터입니다.'); }
function validText_(s) { return typeof s==='string' && s.trim()!==''; }
function validDate_(s) { return typeof s==='string' && Number.isFinite(Date.parse(s)); }
function quarterLabel_(s) { return typeof s==='string' && /^\d{4}-Q[1-4]$/.test(s); }
function validateQuarter_(q) {
  check_(q && quarterLabel_(q.current) && (q.previous==='' || quarterLabel_(q.previous)) &&
    [q.auditActive,q.autoAdvance,q.confirmedOnly].every(v=>typeof v==='boolean') &&
    typeof q.startedAt==='string' && typeof q.startedBy==='string' &&
    (!q.auditActive || (q.previous && q.previous!==q.current && validDate_(q.startedAt) && validText_(q.startedBy))));
  return q;
}
function validateItems_(items) {
  check_(Array.isArray(items));
  let quantity=0;
  const ids=new Set();
  for (const i of items) {
    check_(i && validText_(i.id) && !ids.has(i.id) && validText_(i.model) &&
      ['양품','불량','폐기','없음','기타'].includes(i.group) && validText_(i.category) &&
      Number.isSafeInteger(i.quantity) && i.quantity>0);
    ids.add(i.id);
    i.week=inventoryWeek_(i.week);
    quantity+=i.quantity;
  }
  return quantity;
}
function auditLines_(items) {
  const norm=s=>String(s || '').trim().toUpperCase();
  return JSON.stringify(items.map(i=>JSON.stringify([
    norm(i.model).replace(/[\s-]+/g,'').replace(/(\d)\.?V(\d)$/,'$1.$2'),i.group,i.year,i.week,
    norm(i.grade),norm(i.category),i.quantity,String(i.note || '').trim()
  ])).sort());
}
function validateBox_(b,auditing) {
  check_(b && validText_(b.id) && validText_(b.code) && validText_(b.zone) && validDate_(b.updatedAt) && !b.quarterArchives);
  const quantity=validateItems_(b.items);
  const a=b.audit;
  if (!auditing && (a==null || a.status==='confirmed')) return quantity;
  check_(a && Object.prototype.hasOwnProperty.call(AUDIT_NAMES,a.status) &&
    Number.isSafeInteger(a.baselineQty) && validateItems_(a.baselineItems)===a.baselineQty &&
    typeof a.baselineLocation==='string' && typeof a.baselineZone==='string' &&
    (a.status==='new'?a.baselineQty===0 && !a.baselineZone && !a.baselineLocation:validText_(a.baselineZone)) &&
    (a.status==='pending'?a.verifiedAt==='' && a.verifiedBy==='':validDate_(a.verifiedAt) && validText_(a.verifiedBy)));
  if (auditing && a.status==='empty') check_(quantity===0);
  if (auditing && a.status==='unchanged') check_(quantity===a.baselineQty && b.zone===a.baselineZone &&
    (b.location || '')===a.baselineLocation && auditLines_(b.items)===auditLines_(a.baselineItems));
  return quantity;
}
function validateArchives_(archives) {
  check_(Array.isArray(archives) && archives.length<=8);
  for (const a of archives) {
    check_(a && quarterLabel_(a.label) && validDate_(a.archivedAt) && validText_(a.archivedBy) &&
      !a.quarterArchives && Array.isArray(a.boxes) && a.counts && a.counts.boxes===a.boxes.length);
    const ids=new Set(),codes=new Set();
    let rows=0,panels=0,mixed=0;
    for (const b of a.boxes) {
      panels+=validateBox_(b,false);
      const code=b.code.trim().toUpperCase();
      check_(!ids.has(b.id) && !codes.has(code));
      ids.add(b.id);codes.add(code);
      rows+=b.items.length;
      if (new Set(b.items.map(i=>i.model.trim().toUpperCase())).size>1) mixed++;
    }
    // The client can group known model aliases under the same catalogue name.
    check_(a.counts.rows===rows && a.counts.panels===panels && Number.isSafeInteger(a.counts.mixed) &&
      a.counts.mixed>=0 && a.counts.mixed<=mixed);
  }
  return archives;
}

function doGet(e) { return handleInventory_(e.parameter, false); }
function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); }
  catch (err) { return response_({ok:false, error:'요청을 읽을 수 없습니다.'}); }
  // v2.5 keeps the token in the POST body for reads too. Older clients still use doGet.
  return handleInventory_(data, !data || data.action !== 'pull');
}

function response_(body) {
  return ContentService.createTextOutput(JSON.stringify(body)).setMimeType(ContentService.MimeType.JSON);
}

function handleInventory_(input, writing) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('SYNC_TOKEN');
  if (!token || !input || input.token !== token) return response_({ok:false,error:'연결 토큰을 확인하세요.'});
  if (input.action !== (writing ? 'sync' : 'pull')) return response_({ok:false,error:'요청 종류를 확인하세요.'});
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const book = SpreadsheetApp.openById(props.getProperty('INVENTORY_SHEET_ID'));
    const current = readInventory_(book);
    if (!writing) return response_(Object.assign({ok:true}, publicState_(current)));
    const result = mergeInventory_(current, input);
    if (result.state !== current) writeInventory_(book, result.state);
    return response_({ok:true,revision:result.state.revision,merged:result.merged,
      conflictBoxes:result.conflictBoxes, accepted:result.accepted, state:publicState_(result.state)});
  } catch (err) {
    return response_({ok:false,error:String(err.message || err)});
  } finally { if (lock.hasLock()) lock.releaseLock(); }
}

// Standalone merge. The app submits changed records only. Accept full snapshots
// too, but never treat an absent record as a deletion.
function mergeInventory_(current, input) {
  const base = input.baseRevision;
  if (!Number.isSafeInteger(base) || base < 0 || base > current.revision)
    throw new Error('시트 버전을 확인한 뒤 다시 받아 주세요.');
  const revision = current.revision + 1;
  const merged = base < current.revision;
  const boxes = new Map(current.boxes.map(b => [b.id, b]));
  const deleted = new Map((current.deletedBoxes || []).map(d => [d.id,d]));
  const versions = new Map(Object.entries(current.boxRevisions || {}));
  const history = new Map(current.historyLog.map(h => [h.id,h]));
  const conflicts = new Set();
  const changed = new Set();
  const key = s => s.trim().toUpperCase();
  const strict = input.atomic === true;
  check_(Array.isArray(input.boxes) && Array.isArray(input.zones) && input.zones.every(validText_));
  const quarter=input.quarter===undefined?current.quarter:validateQuarter_(input.quarter);
  const archives=input.quarterArchives===undefined?current.quarterArchives:validateArchives_(input.quarterArchives);
  const quarterChanged=JSON.stringify(quarter)!==JSON.stringify(current.quarter) ||
    (archives!==current.quarterArchives && JSON.stringify(archives)!==JSON.stringify(current.quarterArchives));
  // A rollover or close spans the entire inventory. Never merge a stale snapshot
  // across that boundary, even if an old client sends only a newly added box.
  if (merged && (quarterChanged || (current.quarterRevision>base && !input.quarter))) {
    return {state:current,merged:true,accepted:false,conflictBoxes:['분기 설정']};
  }
  function apply(record, removing) {
    const id = record.id;
    const time = removing ? record.deletedAt : record.updatedAt;
    check_(validText_(id) && validDate_(time) && !changed.has(id));
    changed.add(id);
    const previous = boxes.get(id), tombstone = deleted.get(id);
    if (!removing) validateBox_(record,quarter.auditActive);
    if (previous && current.quarter.auditActive && quarter.auditActive && current.quarter.startedAt===quarter.startedAt) {
      // Existing carried boxes can be emptied, but their source inventory is immutable.
      const a=previous.audit;
      if (removing) check_(a.status==='new');
      else check_(record.audit.baselineZone===a.baselineZone && record.audit.baselineLocation===a.baselineLocation &&
        record.audit.baselineQty===a.baselineQty && auditLines_(record.audit.baselineItems)===auditLines_(a.baselineItems));
    }
    const previousTime = tombstone ? tombstone.deletedAt : previous && previous.updatedAt;
    const code = (previous && previous.code) || record.code || (tombstone && tombstone.code) || id;
    if (JSON.stringify(removing ? tombstone : previous) === JSON.stringify(record)) return;
    // Never revive a deleted ID from a delayed device. Re-imports use fresh IDs.
    if (tombstone && !removing) { conflicts.add(code); return; }
    if (merged && previousTime) {
      const newer = Date.parse(time) > Date.parse(previousTime);
      const overlap = (versions.get(id) || 0) > base;
      if (overlap && strict) { conflicts.add(code); return; }
      if (!strict && !newer) return;
      if (overlap) conflicts.add(code);
    }
    if (removing) {
      boxes.delete(id);
      const removed={id:id, code:code, deletedAt:time};
      if (validText_(record.updatedBy)) removed.updatedBy=record.updatedBy;
      deleted.set(id,removed);
    } else {
      boxes.set(id, record);
      deleted.delete(id);
    }
    versions.set(id,revision);
  }
  for (const record of input.deletedBoxes || []) apply(record, true);
  for (const record of input.boxes) apply(record, false);
  const codes = new Set();
  let duplicate = false;
  for (const b of boxes.values()) {
    if (quarter.auditActive) check_(b.audit && Object.prototype.hasOwnProperty.call(AUDIT_NAMES,b.audit.status));
    if (codes.has(key(b.code))) { duplicate = true; conflicts.add(b.code); }
    codes.add(key(b.code));
  }
  if (input.zonesChanged && current.zoneRevision > base &&
      JSON.stringify(input.zones) !== JSON.stringify(current.zones)) conflicts.add('구역 목록');
  // A transfer is a single transaction. If either side changed, keep both
  // pending on the device until the operator resolves the overlap.
  if (duplicate || (strict && conflicts.size)) {
    return {state:current,merged:merged,accepted:false,conflictBoxes:Array.from(conflicts)};
  }
  for (const h of input.newHistory || []) {
    check_(h && validText_(h.id) && validDate_(h.timestamp) && Number.isSafeInteger(h.delta) &&
      (h.action===undefined || INVENTORY_ACTIONS.includes(h.action)) &&
      [h.reason,h.model,h.note,h.group,h.category].every(v=>v===undefined || typeof v==='string'));
    if (!history.has(h.id)) history.set(h.id,h);
  }
  const zones = new Set(input.zonesChanged ? input.zones : current.zones);
  if (!strict) input.zones.forEach(z => zones.add(z));
  boxes.forEach(b => zones.add(b.zone));
  const state = {revision:revision,updatedAt:new Date().toISOString(),boxes:Array.from(boxes.values()),
    quarter:quarter,quarterArchives:archives,quarterRevision:quarterChanged?revision:current.quarterRevision || 0,
    historyLog:Array.from(history.values()).sort((a,b) => b.timestamp.localeCompare(a.timestamp)),
    zones:Array.from(zones),deletedBoxes:Array.from(deleted.values()),
    boxRevisions:Object.fromEntries(versions),zoneRevision:input.zonesChanged ? revision : current.zoneRevision || 0};
  return {state:state,merged:merged,accepted:true,conflictBoxes:Array.from(conflicts)};
}

function readInventory_(book) {
  const sheet = book.getSheetByName('_SYNC_STATE');
  if (!sheet || !sheet.getLastRow()) throw new Error('setup 실행과 _SYNC_STATE 시트를 확인하세요.');
  const rows = sheet.getRange(1,1,sheet.getLastRow(),1).getValues();
  const state = JSON.parse(rows.map(row => String(row[0]).slice(1)).join(''));
  if (!Array.isArray(state.boxes) || !Array.isArray(state.historyLog)) throw new Error('저장 상태를 확인하세요.');
  state.quarter=validateQuarter_(state.quarter===undefined?emptyInventory_().quarter:state.quarter);
  state.quarterArchives=validateArchives_(state.quarterArchives===undefined?[]:state.quarterArchives);
  state.quarterRevision=state.quarterRevision || 0;
  for (const b of state.boxes) validateBox_(b,state.quarter.auditActive);
  if (JSON.stringify(state.zones)===JSON.stringify(['8층','지하']))
    state.zones=emptyInventory_().zones.concat('지하');
  return state;
}

function writeInventory_(book, state) {
  function write(index, rows) {
    const name = INVENTORY_TABS[index];
    const sheet = book.getSheetByName(name) || book.insertSheet(name);
    const height = rows.length, width = rows[0].length;
    const before = sheet.getLastRow();
    if (height > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), height - sheet.getMaxRows());
    // A single range write replaces the old snapshot, including any surplus rows.
    while (rows.length < before) rows.push(Array(width).fill(''));
    const range = sheet.getRange(1,1,rows.length,width);
    range.setValues(rows.map(row => row.map(v => {
      if (typeof v === 'number') return v;
      const s = String(v == null ? '' : v);
      return index === 3 || !s ? s : "'" + s;
    })));
    if (index !== 3) {
      sheet.setFrozenRows(1);
      sheet.getRange(1,1,1,width).setBackground('#10172A').setFontColor('#FFFFFF').setFontWeight('bold');
      if (!before) sheet.setColumnWidths(1,width,145);
    }
  }
  const list = [['박스 코드','구역','파레트 / 세부 위치','이전 번호','박스 메모','모델 수','총 수량','수정 시각','작업자','박스 ID',
    '실사상태','이전분기수량','증감','확인시각','확인자']];
  const items = [['박스 코드','구역','파레트 / 세부 위치','모델','구분','연도','주차','등급','상세 분류','수량','비고','수정 시각','작업자','항목 ID']];
  const log = [['시각','작업자','작업','박스 코드','증감','사유','모델','내용','기록 ID']];
  for (const b of state.boxes.slice().sort((a,b) => a.code.localeCompare(b.code,'ko',{numeric:true}))) {
    const a=b.audit,n=b.items.reduce((sum,i)=>sum+i.quantity,0);
    list.push([b.code,b.zone,b.location,b.legacyCode,b.note,new Set(b.items.map(i => i.model.toUpperCase())).size,
      n,b.updatedAt,b.updatedBy,b.id,...(a && a.status!=='confirmed'?
        [AUDIT_NAMES[a.status],a.baselineQty,n-a.baselineQty,a.verifiedAt,a.verifiedBy]:['','','','',''])]);
    for (const i of b.items) items.push([b.code,b.zone,b.location,i.model,i.group,i.year,inventoryWeek_(i.week),i.grade,i.category,i.quantity,i.note,i.updatedAt,i.updatedBy,i.id]);
  }
  for (const h of state.historyLog) log.push([h.timestamp,h.actor,h.action,h.boxCode,h.delta,
    h.reason || '',h.model || '',h.summary || h.note || '',h.id]);
  write(0,list);
  write(1,items);
  write(2,log);
  // Prefix chunks to preserve leading zeros, dates and formulas as literal text.
  const raw = JSON.stringify(state), chunks = [];
  for (let start = 0; start < raw.length;) {
    let end = Math.min(start+40000,raw.length);
    if (/[\uD800-\uDBFF]/.test(raw.charAt(end-1))) end--;
    chunks.push(['#'+raw.slice(start,end)]);
    start = end;
  }
  write(3,chunks);
  SpreadsheetApp.flush();
}
