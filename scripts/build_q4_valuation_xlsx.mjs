// node scripts/build_q4_valuation_xlsx.mjs
// PANEL_Q4_DIR and PANEL_Q4_TEMPLATE select the inputs. PANEL_VALUATION_DIR stages
// the same fixed filename elsewhere, e.g. for testing before publishing.
import assert from 'node:assert/strict';
import { readFile, rename, stat, unlink, writeFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const runtime = join(homedir(), '.cache/codex-runtimes/codex-primary-runtime/dependencies/node');
const require = createRequire(join(runtime, 'package.json'));
const JSZip = require('jszip');
const { xml2js, js2xml } = require('xml-js');
const { Workbook, SpreadsheetFile } = await import(pathToFileURL(require.resolve('@oai/artifact-tool')));

const root = process.env.PANEL_XLS_DIR || join(homedir(), 'Desktop/업무/02_패널_재고');
const q4 = process.env.PANEL_Q4_DIR || join(root, '2026 4분기');
const template = process.env.PANEL_Q4_TEMPLATE || join(homedir(),
  '.gemini/antigravity/brain/ca13361a-56c8-497f-a0e4-9c765300528c/.user_uploaded/media_1798019009579_6403d8c1.xlsx');
const output = join(process.env.PANEL_VALUATION_DIR || q4, '2026년_4분기_패널_재고_금액집계표.xlsx');
const summary = join(q4, '2026년_4분기_패널_재고_통합정리.xlsx');
async function summaryState() {
  const info = await stat(summary, { bigint: true }).catch(e => {
    if (e.code !== 'ENOENT') throw e;
  });
  return [info?.size, info?.mtimeNs];
}
const before = await summaryState();
const parse = xml => xml2js(xml, { compact: true, attributesKey: 'attr', textKey: 'text' });
const range = (lo, hi) => Array.from({ length: hi - lo + 1 }, (_, i) => i + lo);
const col = i => (i > 26 ? 'A' : '') + String.fromCharCode(65 + (i - 1) % 26);
const sum = numbers => numbers.reduce((s, n) => s + n, 0);
const esc = s => String(s).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');

const source = await JSZip.loadAsync(await readFile(template), { checkCRC32: true });
const part = path => source.file('xl/' + path).async('string');
assert.deepEqual(parse(await part('workbook.xml')).workbook.sheets.sheet.map(s => s.attr.name),
  ['재고 목록', 'Sheet4', '8층 기초자료', '지하 기초자료']);
const strings = parse(await part('sharedStrings.xml')).sst.si.map(si => si.t.text.replace(/\r\n?/g, '\n'));
function sheetCells(sheet) {
  return new Map(sheet.sheetData.row.flatMap(row => [row.c].flat().filter(Boolean).map(c => [c.attr.r, c])));
}
function value(cells, address) {
  const cell = cells.get(address);
  return cell?.attr.t === 's' ? strings[cell.v.text] : cell?.v?.text ?? '';
}
// Sheet4 has over a million styled, empty rows. Only parse the actual data area.
const raw = await part('worksheets/sheet2.xml');
const end = raw.indexOf('<row r="202"');
assert.ok(end > 0 && raw.includes('location="TTL!A1"'));
const layout = parse(raw.slice(0, end) + raw.slice(raw.indexOf('</sheetData>'))).worksheet;
const base = sheetCells(layout);
const inventory = sheetCells(parse(await part('worksheets/sheet1.xml')).worksheet);
const original = address => value(base, address);
const current = address => value(inventory, address);
const stylesXml = await part('styles.xml');
const styles = parse(stylesXml).styleSheet;
const theme = await part('theme/theme1.xml');
assert.equal(original('O3'), '재고금액');
assert.ok(range(25, 201).every(r => original('E' + r) === ''));
assert.equal(original('AO41'), 'P270HVN01.0');

// Read the literal decimal strings before any conversion to the spreadsheet
// engine's doubles. All source prices have at most three decimal places.
const catalog = new Map();
for (const r of [...range(6, 13), ...range(20, 75)]) {
  const model = original('M' + r), sku = original('L' + r);
  const n = base.get('N' + r);
  assert.ok(model && !n.f && (!n.attr.t || n.attr.t === 'n'));
  const price = n.v?.text ?? null;
  if (price !== null) assert.match(price, /^\d+(?:\.\d{1,3})?$/);
  if (catalog.has(model)) assert.deepEqual(catalog.get(model), { sku, price }, model);
  catalog.set(model, { sku, price });
}
function milliwon(price) {
  const [integer, fraction = ''] = (price ?? '0').split('.');
  return BigInt(integer + fraction.padEnd(3, '0'));
}
function decimal(amount) {
  return `${amount / 1000n}.${String(amount % 1000n).padStart(3, '0')}`.replace(/\.?0+$/, '');
}

const data = JSON.parse(await readFile(join(q4, '2026-Q4_앱불러오기용.json'), 'utf8'));
assert.equal(data.quarter.current, '2026-Q4');
assert.equal(data.boxes.length, 160);
const xls = parse(await readFile(join(q4, '패널_재고_2026-Q4_2026-12-23.xls'), 'utf8'));
const details = xls.Workbook.Worksheet.find(s => s.attr['ss:Name'] === '박스별 재고 상세').Table.Row;
const items = new Map();
for (const row of details.slice(1)) {
  if (!row.Cell) continue; // box separators
  const v = row.Cell.map(c => c.Data.text ?? '');
  assert.ok(v[13] && !items.has(v[13]));
  items.set(v[13], [v[1], v[3], v[4] === '구분 없음' ? '없음' : v[4], v[8], Number(v[9])]);
}
assert.equal(items.size, 430);
const boxes = [...data.boxes].sort((a, b) => Number(a.code.split('-')[1]) - Number(b.code.split('-')[1]));
for (const box of boxes) {
  assert.ok(['8층', '지하'].includes(box.zone));
  for (const item of box.items) {
    const { id, model, group, category, quantity } = item;
    assert.ok(Number.isSafeInteger(quantity) && quantity > 0);
    assert.deepEqual(items.get(id), [box.zone, model, group, category, quantity], id);
    items.delete(id);
  }
}
assert.equal(items.size, 0);

const pixels = ['불량화소\nSpecOut', 'B존 불량화소'];
const aliases = new Map([
  ['불량화소 A존', pixels[0]], ['불량화소 SpecOut', pixels[0]], ['불량화소 B존', pixels[1]],
  ['이물 A존', '이물'], ['이물 B존', '이물'], ['바코드 없음', '불량 기타'],
  ['커넥터 파손', '커넥터파손'], ['홀 없음', '나사 홀 없음'], ['백화면', '백화'],
  ['백라이트바 불량', '백라이트 불량'], ['백라이트 더러움', '백라이트 불량'],
]);
function bucket(model, category) {
  // Same assignment as the confirmed Sorting LCD and 재고 목록 matrices.
  if (category === '기타') return model === 'LM238WF1-SLK1' ? '기구불량' : '폐기 기타';
  return aliases.get(category) ?? category;
}
function collect(zone, start, finish, added, plain, defects, scrap) {
  const order = [...range(start, finish).map(r => original('M' + r)), added];
  const models = new Map(order.map(name => [name, new Map()]));
  for (const box of boxes.filter(b => b.zone === zone)) {
    for (const { model, category, quantity } of box.items) {
      const counts = models.get(model);
      assert.ok(counts, `${zone} 미등록 모델 ${model}`);
      counts.set(category, (counts.get(category) ?? 0) + quantity);
    }
  }
  const keys = [...plain, ...defects, ...scrap];
  const active = new Set();
  let rows = 0, total = 0;
  for (const [model, counts] of models) {
    assert.ok(counts.size, model);
    for (const [category, quantity] of counts) {
      const key = bucket(model, category);
      assert.ok(keys.includes(key), `미분류 ${zone} ${model} ${category}`);
      active.add(key);
      total += quantity;
      rows++;
    }
  }
  assert.deepEqual(new Set(keys), active, zone);
  return { zone, models, keys, plain, defects, scrap, rows, total };
}
const upper = collect('8층', 6, 13, 'M215HAN01.2', pixels, ['이물', '빛샘', '기포'],
  ['커넥터파손', '출력불량', '라인디펙트', '화면미출력', '백화', '시트지 불량', '스크래치', '나사 홀 없음']);
const lower = collect('지하', 20, 75, 'P270HVN01.0', ['양품', ...pixels],
  ['이물', '녹', '얼룩', '무라', '빛샘', '노란얼룩', '기포', '불량 기타'],
  ['커넥터파손', '파손', '백라이트 불량', '출력불량', '라인디펙트', '화면미출력', '백화',
    '시트지 불량', '스크래치', '기구불량', '폐기 기타']);
assert.deepEqual([upper, lower].map(a => [a.models.size, a.rows, a.total]), [[9, 29, 371], [57, 198, 1075]]);

const book = Workbook.create();
const name = '4분기 재고 금액집계';
const sheet = book.worksheets.add(name);
const lastRow = lower.rows + 3;
const grid = range(2, lastRow).map(() => Array(37).fill(null)); // B2:AL201
const xf = new Map(), exact = new Map(), merges = [];
function put(r, c, donor, content = null) {
  const address = col(c) + r;
  const style = base.get(donor)?.attr.s;
  assert.ok(styles.cellXfs.xf[style], donor);
  assert.ok(!xf.has(address), address);
  grid[r - 2][c - 2] = content;
  xf.set(address, style);
}

function list(area, start) {
  const modelCol = col(start), qtyCol = col(start + 3);
  merges.push(`${modelCol}2:${qtyCol}2`);
  for (const c of range(start, start + 3)) {
    for (const r of [2, 3]) put(r, c, col(c) + r, original(col(c) + r) || null);
  }
  const links = new Map();
  let row = 4;
  for (const [model, counts] of area.models) {
    const first = row, last = row + counts.size - 1;
    if (last > first) merges.push(`${modelCol}${first}:${modelCol}${last}`);
    const refs = new Map();
    for (const [category, quantity] of counts) {
      const key = bucket(model, category);
      if (!refs.has(key)) refs.set(key, []);
      refs.get(key).push(`$${qtyCol}$${row}`);
      const group = area.plain.includes(key) || category === '기타' ? '' : area.defects.includes(key) ? '불량' : '폐기';
      const line = [row === first ? model : '', group, category, quantity];
      // Preserve the Q4 list's normalized groups even where raw group flags differ.
      assert.deepEqual(line.map(String), range(start, start + 3).map(c => current(col(c) + row)), model + row);
      const edge = last === first ? 'B12' : row === first ? 'B4' : row === last ? 'B7' : 'B5';
      [edge, 'C4', 'D4', 'E4'].forEach((donor, i) => put(row, start + i, donor, line[i] || null));
      row++;
    }
    links.set(model, refs);
  }
  return links;
}

function matrix(area, title, links) {
  const { zone, keys, plain, defects, models } = area;
  const top = area === upper, templateTitle = top ? 2 : 16;
  const header = title + 1, total = title + 3, first = total + 1, last = total + models.size;
  const defect = 17 + plain.length, scrap = defect + defects.length, end = 16 + keys.length;
  const donor = (c, offset) => col(c) + (templateTitle + offset);
  for (const c of range(13, 38)) put(title, c, donor(c, 0), c === 13 ? zone + ' 재고' : null);
  for (const c of range(12, defect - 1)) {
    const bottom = [12, 14, 15].includes(c) ? total : header + 1;
    merges.push(`${col(c)}${header}:${col(c)}${bottom}`);
    for (const r of range(header, bottom)) {
      const ref = donor(c, r - title);
      put(r, c, ref, original(ref) || null);
    }
  }
  for (const [label, from, to] of [['불량', defect, scrap - 1], ['폐기', scrap, end]]) {
    merges.push(`${col(from)}${header}:${col(to)}${header}`);
    for (const c of range(from, to)) {
      // Reuse all three parts of the merged border for the extended V:AC band.
      const style = c === from ? 'S3' : c === to ? 'U3' : 'T3';
      put(header, c, style, c === from ? `="${label} 총 수량 : "&SUM(${col(from)}${total}:${col(to)}${total})` : null);
      put(header + 1, c, 'S4', keys[c - 17].replace(/^(불량|폐기) 기타$/, '기타'));
    }
  }
  put(total, 13, 'M5', '총 수량');
  for (const c of range(16, end)) {
    put(total, c, c === 17 ? 'Q5' : 'P5', `=SUM(${col(c)}${first}:${col(c)}${last})`);
  }

  let r = total, amount = 0n;
  for (const [model, counts] of models) {
    r++;
    assert.equal(current('M' + r), model);
    const record = catalog.get(model);
    if (!record) assert.equal(model, 'P270HVN01.0');
    const sku = current('L' + r);
    if (record?.sku) assert.equal(sku, record.sku, model);
    if (model === 'P270HVN01.0') assert.equal(sku, '12-270013-01');
    const price = record?.price ?? null;
    const quantity = sum([...counts.values()]);
    const cost = milliwon(price) * BigInt(quantity);
    amount += cost;
    if (price !== null) exact.set('N' + r, price);
    exact.set('O' + r, decimal(cost));
    put(r, 12, 'L6', sku || null);
    put(r, 13, 'M6', model);
    put(r, 14, 'N6', price === null ? null : Number(price));
    put(r, 15, 'O6', `=N${r}*P${r}`);
    put(r, 16, 'P6', `=SUM(Q${r}:${col(end)}${r})`);
    keys.forEach((key, i) => {
      const refs = links.get(model).get(key);
      const style = (i ? 'R' : 'Q') + (r === first ? 6 : 7);
      put(r, 17 + i, style, refs ? `=SUM(${refs.join(',')})` : null);
    });
  }
  const subtotal = last + 1;
  if (top) {
    put(subtotal, 14, 'N14');
    put(subtotal + 1, 14, 'N15');
  }
  put(subtotal, 15, top ? 'O14' : 'O76', `=SUM(O${first}:O${last})`);
  exact.set('O' + subtotal, decimal(amount));
  return { subtotal, amount };
}

const a = matrix(upper, 2, list(upper, 2));
const b = matrix(lower, a.subtotal + 2, list(lower, 7));
const final = b.subtotal + 2;
assert.deepEqual([a.subtotal, b.subtotal, final], [15, 78, 80]);
put(final, 14, 'N78', 'TOTAL');
put(final, 15, 'O78', `=O${a.subtotal}+O${b.subtotal}`);
exact.set('O' + final, decimal(a.amount + b.amount));

sheet.getRange('B2').write(grid);
for (const ref of merges) sheet.mergeCells(ref);
book.recalculate();
for (const [address, value] of Object.entries({ P5: 371, P20: 1075, O77: 0, S3: '불량 총 수량 : 21',
  V3: '폐기 총 수량 : 19', T18: '불량 총 수량 : 135', AB18: '폐기 총 수량 : 367' })) {
  assert.equal(sheet.getRange(address).values[0][0], value, address);
}
const scan = await book.inspect({ kind: 'match', searchTerm: '#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!',
  options: { useRegex: true, maxResults: 5 } });
assert.doesNotMatch(scan.ndjson, /#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!)/);

// Retain the single-sheet export's relationships, formula results and content
// types. Transfer the native template styles and substitute exact decimal caches.
const exported = await JSZip.loadAsync((await SpreadsheetFile.exportXlsx(book)).data);
const path = 'xl/worksheets/sheet1.xml';
const read = key => exported.file(key).async('string');
const unprefix = xml => xml.replace(/(<\/?)x:/g, '$1').replace('xmlns:x=', 'xmlns=');
const result = parse(unprefix(await read(path))).worksheet;
const calculated = sheetCells(result);
assert.deepEqual(result.mergeCells.mergeCell.map(m => m.attr.ref).sort(), [...merges].sort());

// AA was a narrow "기타" column in the basement only. Keep its width and the
// original 11 pt header font, but let Excel fit the new longer label in AA4.
const fit = structuredClone(styles.cellXfs.xf[xf.get('AA4')]);
fit.alignment.attr.shrinkToFit = '1';
const extraStyle = js2xml({ xf: fit }, { compact: true, attributesKey: 'attr' });
const styleCount = styles.cellXfs.xf.length;
xf.set('AA4', String(styleCount));
const shared = new Map();
let references = 0, formulaCount = 0;
function serialize(r, c) {
  const ref = col(c) + r;
  if (!xf.has(ref)) return '';
  const start = `<c r="${ref}" s="${xf.get(ref)}"`;
  const cell = calculated.get(ref);
  const cached = cell?.v?.text, formula = cell?.f?.text;
  const input = grid[r - 2][c - 2];
  if (input === null) {
    assert.equal(cached, undefined, ref);
    return start + '/>';
  }
  assert.ok(cached !== undefined, ref);
  if (formula) {
    formulaCount++;
    assert.equal('=' + formula, input, ref);
    const text = cell.attr.t === 'str';
    assert.ok(text || Number.isFinite(Number(cached)), ref);
    if (exact.has(ref)) assert.equal(Math.round(Number(cached) * 1000), Number(milliwon(exact.get(ref))), ref);
    return start + (text ? ' t="str"' : '') + `><f>${esc(formula)}</f><v>${esc(exact.get(ref) ?? cached)}</v></c>`;
  }
  if (cell.attr.t === 'n') {
    assert.equal(Number(cached), input, ref);
    return start + `><v>${exact.get(ref) ?? cached}</v></c>`;
  }
  assert.equal(cached, input, ref);
  if (!shared.has(cached)) shared.set(cached, shared.size);
  references++;
  return start + ` t="s"><v>${shared.get(cached)}</v></c>`;
}
const rows = range(1, lastRow).map(r => {
  const donorRow = layout.sheetData.row[(r <= b.subtotal - 1 ? 1 : 76) - 1].attr;
  const cells = r === 1 ? '' : range(2, 38).map(c => serialize(r, c)).join('');
  return `<row r="${r}" s="${donorRow.s}" customFormat="1" ht="${donorRow.ht}" customHeight="1">${cells}</row>`;
}).join('');
const mergeXml = merges.map(ref => `<mergeCell ref="${ref}"/>`).join('');
const head = raw.slice(0, raw.indexOf('<sheetData>'))
  .replace(/<dimension [^>]+>/, `<dimension ref="B2:AL${lastRow}"/>`)
  .replace(/<col min="39"[^]*?<\/cols>/, '</cols>');
const tail = raw.slice(raw.lastIndexOf('</mergeCells>') + '</mergeCells>'.length)
  .replace(/<hyperlinks>[^]*?<\/hyperlinks>/, '');
const worksheet = head + `<sheetData>${rows}</sheetData><mergeCells count="${merges.length}">${mergeXml}</mergeCells>` + tail;
const xmlStart = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const sst = xmlStart + `<sst xmlns="${ns}" count="${references}" uniqueCount="${shared.size}">`
  + [...shared.keys()].map(s => `<si><t>${esc(s)}</t></si>`).join('') + '</sst>';

// Remove the two obsolete highlight definitions without renumbering any used XF.
const cleanStyles = stylesXml
  .replace(`<cellXfs count="${styleCount}">`, `<cellXfs count="${styleCount + 1}">`)
  .replace('</cellXfs>', extraStyle + '</cellXfs>')
  .replace(/<fill><patternFill patternType="solid"><fgColor rgb="(?:FFFFFF00|FFFFC000)"[^]*?<\/fill>/g,
    '<fill><patternFill patternType="none" /></fill>');
assert.doesNotMatch(cleanStyles, /FFFFFF00|FFFFC000/);
const workbook = unprefix(await read('xl/workbook.xml'))
  .replace('<sheets>', '<bookViews><workbookView activeTab="0"/></bookViews><sheets>')
  .replace('</workbook>', '<calcPr calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/></workbook>');
const parts = new Map([
  ['[Content_Types].xml', await read('[Content_Types].xml')],
  ['_rels/.rels', await read('_rels/.rels')],
  ['xl/_rels/workbook.xml.rels', await read('xl/_rels/workbook.xml.rels')],
  ['xl/workbook.xml', workbook], [path, worksheet], ['xl/sharedStrings.xml', sst],
  ['xl/styles.xml', cleanStyles], ['xl/theme/theme1.xml', theme],
]);
// Stable relationship IDs and ZIP timestamps make rebuilds byte reproducible.
const ids = new Map();
const zip = new JSZip();
for (const [key, xml] of parts) {
  const stable = xml.replace(/( (?:Id|r:id)=")(R[a-f0-9]+)"/gi, (_, prefix, id) => {
    if (!ids.has(id)) ids.set(id, 'rId' + (ids.size + 1));
    return prefix + ids.get(id) + '"';
  });
  zip.file(key, stable, { createFolders: false, date: new Date('2026-12-23T00:00:00Z') });
}
const bytes = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
await JSZip.loadAsync(bytes, { checkCRC32: true });
const tmp = output + '.' + process.pid + '.tmp';
await writeFile(tmp, bytes, { flag: 'wx' });
try {
  await rename(tmp, output);
} catch (e) {
  await unlink(tmp);
  throw e;
}
assert.deepEqual(await summaryState(), before, '기존 통합정리 파일 변경');
console.log(output);
for (const r of [15, 78, 80]) console.log(`O${r}  ${exact.get('O' + r)}원`);
console.log(`8층 ${upper.total}개 + 지하 ${lower.total}개 = ${upper.total + lower.total}개, 수식 ${formulaCount}개`);
