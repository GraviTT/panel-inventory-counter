// 패널 재고 관리 v2 · 스프레드시트에 연결된 Apps Script
// 스크립트 속성에 SYNC_TOKEN을 등록하고 setup을 한 번 실행하세요.
const INVENTORY_TABS = ['박스목록', '재고상세', '변경이력', '_SYNC_STATE'];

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
    deletedBoxes: [], boxRevisions: {}, zoneRevision: 0 };
}

function publicState_(state) {
  const {revision,updatedAt,boxes,historyLog,zones,deletedBoxes} = state;
  return {revision,updatedAt,boxes,historyLog,zones,deletedBoxes};
}

function doGet(e) { return handleInventory_(e.parameter, false); }
function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); }
  catch (err) { return response_({ok:false, error:'요청을 읽을 수 없습니다.'}); }
  return handleInventory_(data, true);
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
  function check(ok) { if (!ok) throw new Error('잘못된 재고 데이터입니다.'); }
  const validText = s => typeof s === 'string' && s.trim() !== '';
  const validDate = t => typeof t === 'string' && Number.isFinite(Date.parse(t));
  const key = s => s.trim().toUpperCase();
  const strict = input.atomic === true;
  check(Array.isArray(input.boxes) && Array.isArray(input.zones) && input.zones.every(validText));
  function apply(record, removing) {
    const id = record.id;
    const time = removing ? record.deletedAt : record.updatedAt;
    check(validText(id) && validDate(time) && !changed.has(id));
    changed.add(id);
    const previous = boxes.get(id), tombstone = deleted.get(id);
    if (!removing) {
      check(validText(record.code) && validText(record.zone) && Array.isArray(record.items));
      record = {...record,items:record.items.map(item=>({...item,week:inventoryWeek_(item.week)}))};
      const itemIds = new Set();
      for (const item of record.items) {
        check(validText(item.id) && !itemIds.has(item.id) && validText(item.model) &&
          ['양품','불량','폐기','없음','기타'].includes(item.group) && validText(item.category) &&
          Number.isSafeInteger(item.quantity) && item.quantity > 0);
        itemIds.add(item.id);
      }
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
      deleted.set(id,{id:id, code:code, deletedAt:time});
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
    check(validText(h.id) && validDate(h.timestamp) && Number.isSafeInteger(h.delta));
    if (!history.has(h.id)) history.set(h.id,h);
  }
  const zones = new Set(input.zonesChanged ? input.zones : current.zones);
  if (!strict) input.zones.forEach(z => zones.add(z));
  boxes.forEach(b => zones.add(b.zone));
  const state = {revision:revision,updatedAt:new Date().toISOString(),boxes:Array.from(boxes.values()),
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
  for (const box of state.boxes) for (const item of box.items) item.week=inventoryWeek_(item.week);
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
  const list = [['박스 코드','구역','파레트 / 세부 위치','이전 번호','박스 메모','모델 수','총 수량','수정 시각','작업자','박스 ID']];
  const items = [['박스 코드','구역','파레트 / 세부 위치','모델','구분','연도','주차','등급','상세 분류','수량','비고','수정 시각','작업자','항목 ID']];
  const log = [['시각','작업자','작업','박스 코드','증감','내용','기록 ID']];
  for (const b of state.boxes.slice().sort((a,b) => a.code.localeCompare(b.code,'ko',{numeric:true}))) {
    list.push([b.code,b.zone,b.location,b.legacyCode,b.note,new Set(b.items.map(i => i.model.toUpperCase())).size,
      b.items.reduce((n,i) => n+i.quantity,0),b.updatedAt,b.updatedBy,b.id]);
    for (const i of b.items) items.push([b.code,b.zone,b.location,i.model,i.group,i.year,inventoryWeek_(i.week),i.grade,i.category,i.quantity,i.note,i.updatedAt,i.updatedBy,i.id]);
  }
  for (const h of state.historyLog) log.push([h.timestamp,h.actor,h.action,h.boxCode,h.delta,h.summary,h.id]);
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
