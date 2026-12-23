// node tests/verify_q4_valuation.mjs
// Read-only with respect to both desktop workbooks. No imports from the builder.
// --valuation-only omits the slower, separate application regression suite.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { copyFile, mkdtemp, readFile, rmdir, stat, unlink } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { homedir, tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const runtime = join(homedir(), '.cache/codex-runtimes/codex-primary-runtime/dependencies/node');
const require = createRequire(join(runtime, 'package.json'));
const JSZip = require('jszip'), sax = require('sax');
const root = process.env.PANEL_XLS_DIR || join(homedir(), 'Desktop/업무/02_패널_재고');
const q4 = process.env.PANEL_Q4_DIR || join(root, '2026 4분기');
const template = process.env.PANEL_Q4_TEMPLATE || join(homedir(),
  '.gemini/antigravity/brain/ca13361a-56c8-497f-a0e4-9c765300528c/.user_uploaded/media_1798019009579_6403d8c1.xlsx');
const output = join(process.env.PANEL_VALUATION_DIR || q4, '2026년_4분기_패널_재고_금액집계표.xlsx');
const snapshot = '2026-Q4_앱불러오기용.json', summaryName = '2026년_4분기_패널_재고_통합정리.xlsx';
const summary = join(q4, summaryName);
async function fingerprint(path) {
  const { size, mtimeNs } = await stat(path, { bigint: true });
  return { size, mtimeNs, sha256: createHash('sha256').update(await readFile(path)).digest('hex') };
}
const before = await fingerprint(summary);
if (!process.env.PANEL_XLS_DIR && !process.env.PANEL_Q4_DIR) {
  // Baseline taken on this machine before the valuation was built.
  assert.deepEqual(before, { size: 34968n, mtimeNs: 1798017664596509200n,
    sha256: '82ca15f93de43c4c717f7a45056d5f9c39cd7b3bb6b0dd3d503a4ad62462073d' });
}
const seq = (a, b) => Array.from({ length: b - a + 1 }, (_, i) => i + a);
const cols = ' A B C D E F G H I J K L M N O P Q R S T U V W X Y Z AA AB AC AD AE AF AG AH AI AJ AK AL'.split(' ');
const sum = values => values.reduce((a, b) => a + b, 0);
const key = (...fields) => JSON.stringify(fields);
const add = (map, k, n) => map.set(k, (map.get(k) ?? 0) + n);
const open = async path => JSZip.loadAsync(await readFile(path), { checkCRC32: true });
const xml = (zip, path) => zip.file(path).async('string');
const all = (node, tag) => node.children.filter(child => child.tag === tag);
function one(node, tag) {
  const found = all(node, tag);
  assert.equal(found.length, 1, node.tag + '/' + tag);
  return found[0];
}
function parse(text) {
  // Strict namespace-aware parsing, retaining text such as the literal <v> lexeme.
  const parser = sax.parser(true, { xmlns: true, strictEntities: true });
  const stack = [{ children: [] }];
  parser.ondoctype = () => assert.fail('Unexpected DOCTYPE');
  parser.onopentag = e => {
    const a = Object.fromEntries(Object.entries(e.attributes).map(([k, v]) => [k, v.value]));
    const node = { tag: e.name, a, children: [], text: '' };
    stack.at(-1).children.push(node);
    stack.push(node);
  };
  parser.ontext = parser.oncdata = text => { if (stack.length > 1) stack.at(-1).text += text; };
  parser.onclosetag = () => stack.pop();
  parser.write(text.replace(/\r\n?/g, '\n')).close();
  assert.equal(stack[0].children.length, 1);
  return stack[0].children[0];
}
const readPart = async (zip, path) => parse(await xml(zip, path));
function sharedStrings(doc) {
  return all(doc, 'si').map(si => si.children.map(v => v.tag === 't' ? v.text
    : v.tag === 'r' ? one(v, 't').text : '').join(''));
}
function cells(doc, strings) {
  const map = new Map();
  for (const row of all(one(doc, 'sheetData'), 'row')) {
    for (const c of all(row, 'c')) {
      const ref = c.a.r, v = all(c, 'v'), f = all(c, 'f');
      assert.ok(!map.has(ref) && v.length <= 1 && f.length <= 1, ref);
      const raw = v[0]?.text;
      const value = c.a.t === 's' ? strings[Number(raw)] : raw;
      map.set(ref, { c, value, raw, f: f[0]?.text, style: Number(c.a.s) });
    }
  }
  return map;
}

const input = await open(template);
const names = all(one(await readPart(input, 'xl/workbook.xml'), 'sheets'), 'sheet');
assert.deepEqual(names.map(s => s.a.name), ['재고 목록', 'Sheet4', '8층 기초자료', '지하 기초자료']);
const oldSst = sharedStrings(await readPart(input, 'xl/sharedStrings.xml'));
const oldSheet = async i => cells(await readPart(input, 'xl/worksheets/sheet' + i + '.xml'), oldSst);
const list = await oldSheet(1);
const sheet4Xml = await xml(input, 'xl/worksheets/sheet2.xml');
// Do not materialize a million empty formatted rows from the source.
const cut = sheet4Xml.indexOf('</row>', sheet4Xml.indexOf('<row r="201"')) + 6;
const sheet4 = parse(sheet4Xml.slice(0, cut) + sheet4Xml.slice(sheet4Xml.indexOf('</sheetData>')));
const old = cells(sheet4, oldSst);
const prior = ref => old.get(ref)?.value ?? '';
const listed = ref => list.get(ref)?.value ?? '';
assert.equal(prior('L1'), 'TTL');
assert.ok(seq(25, 201).every(i => !prior('E' + i)));
const catalog = new Map();
for (const row of [...seq(6, 13), ...seq(20, 75)]) {
  const m = prior('M' + row), n = old.get('N' + row);
  assert.ok(m && !n.f && (!n.c.a.t || n.c.a.t === 'n'));
  const record = { code: prior('L' + row), price: n.raw };
  if (catalog.has(m)) assert.deepEqual(record, catalog.get(m), m);
  catalog.set(m, record);
}
assert.deepEqual(catalog.get('M215HAN01.2'), { code: '12-215010-01', price: '80311' });
assert.equal(catalog.get('M270HAN01.0').price, '0');
assert.ok(!catalog.has('P270HVN01.0'));
assert.equal(prior('AN41'), '12-270013-01');
assert.equal(prior('AO41'), 'P270HVN01.0');

// Match the two exports at box ID and item ID level. The 8F box codes were
// renumbered after the XLS export, so they are local keys within each export.
const json = JSON.parse(await readFile(join(q4, snapshot), 'utf8'));
assert.equal(json.quarter.current, '2026-Q4');
const xls = parse(await readFile(join(q4, '패널_재고_2026-Q4_2026-12-23.xls'), 'utf8'));
function table(name) {
  const sheet = all(xls, 'Worksheet').find(w => w.a['ss:Name'] === name);
  return all(one(sheet, 'Table'), 'Row').map(row => all(row, 'Cell').map(c => one(c, 'Data').text))
    .filter(row => row.length);
}
const boxRows = table('박스 현황').slice(1), rawRows = table('박스별 재고 상세').slice(1);
const [columns, ...sorting] = table('Sorting LCD');
assert.deepEqual([json.boxes.length, boxRows.length, rawRows.length, sorting.length], [160, 160, 430, 90]);
const byId = new Map(json.boxes.map(b => [b.id, b])), byCode = new Map(), byItem = new Map();
const rawCounts = new Map(), gradeCounts = new Map();
for (const row of boxRows) {
  const box = byId.get(row[10]);
  assert.ok(box && !byCode.has(row[0]), row[0]);
  assert.deepEqual([row[1], Number(row[6])], [box.zone, sum(box.items.map(i => i.quantity))], row[0]);
  byId.delete(box.id);
  byCode.set(row[0], box);
  for (const i of box.items) {
    assert.ok(i.id && !byItem.has(i.id) && Number.isSafeInteger(i.quantity) && i.quantity > 0);
    byItem.set(i.id, [box.id, box.zone, i.model, i.group, i.year, i.week, i.grade, i.category, i.quantity, i.note]);
    add(gradeCounts, key(box.zone, i.model, i.grade), i.quantity);
  }
}
assert.equal(byId.size, 0);
assert.equal(byItem.size, 430);
const normalizeGroup = g => g === '구분 없음' ? '없음' : g;
for (const row of rawRows) {
  const [code, zone, , model, type, year, week, grade, detail, n, note, , , id] = row;
  assert.deepEqual([byCode.get(code).id, zone, model, normalizeGroup(type), year, week, grade, detail, +n, note],
    byItem.get(id), id);
  byItem.delete(id);
  add(rawCounts, key(zone, model, detail), +n);
}
assert.equal(byItem.size, 0);
const byModel = new Map();
for (const row of sorting) {
  const [zone, , , model, grade, total] = row;
  assert.equal(row.length, 33);
  assert.equal(+total, gradeCounts.get(key(zone, model, grade)), model);
  gradeCounts.delete(key(zone, model, grade));
  const values = row.map(Number);
  assert.ok(values.slice(5, 31).every(n => Number.isSafeInteger(n) && n >= 0));
  assert.equal(values[9], sum(values.slice(10, 18)), model);
  assert.equal(values[18], sum(values.slice(19, 31)), model);
  assert.equal(+total, sum([6, 7, 8, 9, 18].map(i => values[i])), model);
  const k = key(zone, model), counts = byModel.get(k) ?? Array(31).fill(0);
  for (const i of seq(5, 30)) counts[i] += values[i];
  byModel.set(k, counts);
}
assert.equal(gradeCounts.size, 0);
assert.equal(byModel.size, 66);

const xlsModels = new Map();
for (const [model, group, year, week, grade, detail, qty] of table('모델별 합계').slice(1)) {
  const k = key(model, normalizeGroup(group), year, week, grade, detail);
  assert.ok(!xlsModels.has(k), k);
  xlsModels.set(k, +qty);
}
const jsonModels = new Map();
for (const box of json.boxes) for (const i of box.items) {
  add(jsonModels, key(i.model, i.group, i.year, i.week, i.grade, i.category), i.quantity);
}
assert.deepEqual(xlsModels, jsonModels);

// Verify the ZIP directory, every XML part, content type and relationship.
const bytes = await readFile(output);
const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
const files = Object.keys(zip.files);
const paths = { officeDocument: 'xl/workbook.xml', worksheet: 'xl/worksheets/sheet1.xml',
  styles: 'xl/styles.xml', theme: 'xl/theme/theme1.xml', sharedStrings: 'xl/sharedStrings.xml' };
const contentTypes = '[Content_Types].xml', rootRels = '_rels/.rels', workbookRels = 'xl/_rels/workbook.xml.rels';
assert.deepEqual(files.sort(), [contentTypes, rootRels, workbookRels, ...Object.values(paths)].sort());
const eocd = bytes.length - 22;
assert.equal(bytes.readUInt32LE(eocd), 0x06054b50);
assert.equal(bytes.readUInt16LE(eocd + 10), files.length);
assert.equal(bytes.readUInt32LE(eocd + 12) + bytes.readUInt32LE(eocd + 16), eocd);
const docs = {};
for (const path of files) {
  const text = await xml(zip, path);
  assert.doesNotMatch(text, /#(?:REF!|VALUE!|DIV\/0!|N\/A|NAME\?|NUM!|NULL!|SPILL!|CALC!)|_xlfn\.|TTL!|<hyperlink|externalLink|TargetMode="External"/i, path);
  docs[path] = parse(text);
}
const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const wb = docs[paths.officeDocument], sheet = docs[paths.worksheet], sst = docs[paths.sharedStrings];
const styles = docs[paths.styles], types = docs[contentTypes];
for (const doc of [wb, sheet, sst, styles]) assert.equal(doc.a.xmlns, ns);
assert.deepEqual([wb.tag, sheet.tag, sst.tag, styles.tag], ['workbook', 'worksheet', 'sst', 'styleSheet']);
assert.equal(types.a.xmlns, 'http://schemas.openxmlformats.org/package/2006/content-types');
const overrides = new Map(all(types, 'Override').map(o => [o.a.PartName, o.a.ContentType]));
const defaults = new Map(all(types, 'Default').map(o => [o.a.Extension, o.a.ContentType]));
assert.equal(types.children.length, overrides.size + defaults.size);
const media = 'application/vnd.openxmlformats-officedocument.';
assert.equal(defaults.get('rels'), 'application/vnd.openxmlformats-package.relationships+xml');
for (const [kind, type] of Object.entries({ officeDocument: 'spreadsheetml.sheet.main', worksheet: 'spreadsheetml.worksheet',
  styles: 'spreadsheetml.styles', sharedStrings: 'spreadsheetml.sharedStrings', theme: 'theme' })) {
  assert.equal(overrides.get('/' + paths[kind]) ?? defaults.get('xml'), media + type + '+xml', kind);
}
for (const path of overrides.keys()) assert.ok(files.includes(path.slice(1)), path);
const name = '4분기 재고 금액집계';
const tab = one(one(wb, 'sheets'), 'sheet');
assert.equal(tab.a.name, name);
assert.equal(tab.a.sheetId, '1');
assert.equal(tab.a.state ?? 'visible', 'visible');
assert.equal(tab.a['xmlns:r'] ?? wb.a['xmlns:r'], rel);
assert.deepEqual(wb.children.map(n => n.tag), ['bookViews', 'sheets', 'calcPr']);
assert.equal(one(one(wb, 'bookViews'), 'workbookView').a.activeTab, '0');
assert.deepEqual(one(wb, 'calcPr').a, { calcMode: 'auto', fullCalcOnLoad: '1', forceFullCalc: '1' });
for (const [file, expected] of [[rootRels, ['officeDocument']], [workbookRels, ['worksheet', 'styles', 'theme', 'sharedStrings']]]) {
  const ids = new Set(), links = all(docs[file], 'Relationship');
  assert.equal(docs[file].a.xmlns, 'http://schemas.openxmlformats.org/package/2006/relationships');
  assert.equal(links.length, expected.length);
  for (const kind of expected) {
    const link = links.find(n => n.a.Type === rel + '/' + kind);
    assert.ok(link && !link.a.TargetMode && link.a.Id && !ids.has(link.a.Id), kind);
    ids.add(link.a.Id);
    assert.equal(link.a.Target, '/' + paths[kind]);
    if (kind === 'worksheet') assert.equal(tab.a['r:id'], link.a.Id);
  }
}

// Every used style must be the original XF with the matching borders, fonts,
// alignment, number formats and colors. Only the new AA4 uses shrink-to-fit.
const originalStyles = await readPart(input, paths.styles);
assert.equal(await xml(input, paths.theme), await xml(zip, paths.theme));
for (const element of styles.children) {
  assert.equal(+element.a.count, element.children.length, element.tag);
  if (!['fills', 'cellXfs'].includes(element.tag)) assert.deepEqual(element, one(originalStyles, element.tag));
}
const baseStyles = one(originalStyles, 'cellXfs').children, xfs = one(styles, 'cellXfs').children;
const fills = one(styles, 'fills').children;
assert.deepEqual(xfs.slice(0, -1), baseStyles);
const adjusted = structuredClone(baseStyles[48]);
one(adjusted, 'alignment').a.shrinkToFit = '1';
assert.deepEqual(xfs.at(-1), adjusted);
assert.deepEqual(fills.slice(0, 38), one(originalStyles, 'fills').children.slice(0, 38));
assert.equal(fills.length, 40);
assert.doesNotMatch(await xml(zip, paths.styles), /FFFFFF00|FFFFC000/i);
assert.deepEqual([35, 36, 37].map(i => one(one(fills[i], 'patternFill'), 'fgColor').a.rgb),
  ['FFDDEBF7', 'FFB3E5A1', 'FFBDD7EE']);
const accounting = one(one(styles, 'numFmts'), 'numFmt').a;
assert.equal(accounting.formatCode.replace('\\-', '-'), '_-* #,##0_-;-* #,##0_-;_-* "-"_-;_-@');
for (const i of [54, 64]) assert.equal(xfs[i].a.numFmtId, accounting.numFmtId);
for (const i of [44, 51, 52, 55, 56, 57, 59, 60, 71]) assert.equal(xfs[i].a.numFmtId, '3');
for (const node of xfs) for (const type of ['font', 'fill', 'border']) {
  assert.ok(one(styles, type + 's').children[node.a[type + 'Id']]);
}
assert.deepEqual(sheet.children.map(n => n.tag),
  ['dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'mergeCells', 'phoneticPr', 'pageMargins', 'pageSetup']);
for (const tag of ['sheetViews', 'sheetFormatPr', 'phoneticPr', 'pageMargins', 'pageSetup']) {
  assert.deepEqual(one(sheet, tag), one(sheet4, tag), tag);
}
assert.equal(one(sheet, 'dimension').a.ref, 'B2:AL201');
assert.deepEqual(one(sheet, 'cols').children, one(sheet4, 'cols').children.filter(col => +col.a.max <= 38));
const rows = one(sheet, 'sheetData').children;
assert.equal(rows.length, 201);
for (const [i, row] of rows.entries()) {
  const r = i + 1;
  assert.equal(row.tag, 'row');
  assert.deepEqual(row.a, { r: String(r), s: '72', customFormat: '1',
    ht: r <= 77 ? '13.500000' : '21.750000', customHeight: '1' });
  let previous = 0;
  for (const cell of row.children) {
    assert.equal(cell.tag, 'c');
    const [ref, letter, num] = /^([A-Z]+)(\d+)$/.exec(cell.a.r);
    assert.ok(+num === r && cols.indexOf(letter) > previous, ref);
    previous = cols.indexOf(letter);
  }
}
const strings = sharedStrings(sst);
assert.equal(+sst.a.uniqueCount, strings.length);
assert.equal(new Set(strings).size, strings.length);
for (const item of sst.children) {
  assert.equal(item.tag, 'si');
  assert.deepEqual(item.children.map(child => child.tag), ['t']);
}
const actual = cells(sheet, strings);
assert.ok(!actual.has('L1'));
const checked = new Set(), usedStrings = new Set(), merges = new Set();
let stringCount = 0, formulaCount = 0;
function check(ref, style, value = null, formula = null, text = typeof value === 'string') {
  const entry = actual.get(ref);
  assert.ok(entry && !checked.has(ref), ref);
  checked.add(ref);
  assert.equal(entry.style, style, ref + ' 서식');
  const { c, raw } = entry;
  const type = text ? formula ? 'str' : 's' : 'n';
  assert.equal(c.a.t ?? 'n', type, ref + ' 형식');
  assert.deepEqual(c.children.map(x => x.tag), formula ? ['f', 'v'] : value === null ? [] : ['v'], ref);
  if (formula) {
    formulaCount++;
    assert.deepEqual(one(c, 'f').a, {}, ref);
    assert.equal(entry.f, formula, ref + ' 수식');
  }
  if (type === 's') {
    assert.match(raw, /^\d+$/, ref);
    usedStrings.add(+raw);
    stringCount++;
  }
  if (value !== null) {
    assert.equal(entry.value, String(value), ref + ' 값');
    assert.deepEqual(one(c, 'v').children, [], ref);
  }
}
function number(ref, style, decimal, formula = null) {
  check(ref, style, decimal, formula, false);
}

const missing = new Map(), noCodes = new Set();
let priced = 0, zeroPriced = 0, references = 0;
// Store products as (integer, decimal places), normalizing scales only when adding.
function product(price, count) {
  if (price === undefined) return [0n, 0];
  assert.match(price, /^\d+(\.\d+)?$/);
  return [BigInt(price.replace('.', '')) * BigInt(count), price.split('.')[1]?.length ?? 0];
}
function plus([a, i], [b, j]) {
  const n = Math.max(i, j);
  return [a * 10n ** BigInt(n - i) + b * 10n ** BigInt(n - j), n];
}
function show([value, places]) {
  const digits = String(value).padStart(places + 1, '0');
  if (!places) return digits;
  return digits.slice(0, -places) + ('.' + digits.slice(-places)).replace(/0+$/, '').replace(/\.$/, '');
}
async function verifyArea(top) {
  const zone = top ? '8층' : '지하';
  const first = top ? 6 : 21, last = top ? 14 : 77, total = first - 1, header = first - 3;
  const [mc, gc, dc, qc] = top ? 'BCDE' : 'GHIJ';
  const sourceRows = top ? seq(6, 13) : seq(20, 75);
  const models = sourceRows.map(i => prior('M' + i)).concat(top ? 'M215HAN01.2' : 'P270HVN01.0');
  const boxes = json.boxes.filter(b => b.zone === zone);
  const lines = boxes.flatMap(b => b.items.map(i => [b.code.split('-')[1].replace(/^0+/, ''), i.model, i.category, i.quantity]));
  const base = await oldSheet(top ? 3 : 4);
  assert.equal(lines.length, top ? 83 : 347);
  for (const [i, line] of lines.entries()) {
    assert.deepEqual('BCDE'.split('').map(c => base.get(c + (i + 4)).value), line.map(String), zone + ' 기초자료 ' + i);
  }
  assert.deepEqual(new Set(lines.map(line => line[1])), new Set(models));
  const expected = sorting.filter(row => row[0] === zone);
  // Independent column authority: grade-level XLS Sorting LCD counts. The Q4
  // inventory XML gives exact source row identities, including same-count ties.
  const indices = top ? [7, 8, 10, 14, 16, 19, 22, 23, 24, 25, 26, 27, 28]
    : [6, 7, 8, 10, 11, 12, 13, 14, 15, 16, 17, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 30];
  const totals = columns.map((_, i) => sum(expected.map(row => +row[i])));
  assert.deepEqual([5, 6, 7, 8, 9, 18].map(i => totals[i]),
    top ? [371, 0, 192, 139, 21, 19] : [1075, 220, 347, 6, 135, 367]);
  assert.equal(sum(indices.map(i => totals[i])), totals[5]);
  const title = zone + ' 재고';
  merges.add(`${mc}2:${qc}2`);
  [mc, gc, dc, qc].forEach((letter, i) => {
    check(letter + 2, 32, i ? null : title);
    check(letter + 3, 35, ['모델명', '구분', '상세분류', '수량'][i]);
  });
  for (const letter of cols.slice(13)) {
    const style = letter === 'AA' ? 30 : !top && letter === 'N' ? 66 : 33;
    check(letter + (header - 1), style, letter === 'M' ? title : null);
  }
  const fixed = ['품목코드', '모델', '매입단가', '재고금액', '현재 수량',
    ...(top ? [] : ['양품']), '불량화소\nSpecOut', 'B존 불량화소'];
  fixed.forEach((label, i) => {
    const letter = cols[12 + i], tall = ['L', 'N', 'O'].includes(letter);
    merges.add(`${letter}${header}:${letter}${tall ? total : header + 1}`);
    const style = top ? [36, 36, 36, 37, 36, 38, 36] : [36, 36, 36, 37, 36, 67, 68, 36];
    check(letter + header, style[i], label);
    check(letter + (header + 1), tall ? 45 : letter === 'Q' ? 47 : 46);
    if (tall) check(letter + total, 46);
  });
  const groups = top ? [['불량', 19, 21, 9], ['폐기', 22, 29, 18]] : [['불량', 20, 27, 9], ['폐기', 28, 38, 18]];
  for (const [label, from, to, index] of groups) {
    const prefix = label + ' 총 수량 : ';
    merges.add(`${cols[from]}${header}:${cols[to]}${header}`);
    check(cols[from] + header, 39, prefix + totals[index], `"${prefix}"&SUM(${cols[from]}${total}:${cols[to]}${total})`);
    for (const c of seq(from + 1, to)) check(cols[c] + header, c === to ? 41 : 40);
    for (const c of seq(from, to)) {
      const i = indices[c - 17], ref = cols[c] + (header + 1);
      const label = top && i === 28 ? '나사 홀 없음' : [17, 30].includes(i) ? '기타' : columns[i];
      check(ref, ref === 'AA4' ? 73 : 48, label);
    }
  }
  check('M' + total, 50, '총 수량');
  for (const [i, index] of [5, ...indices].entries()) {
    const letter = cols[16 + i];
    check(letter + total, i === 1 ? 52 : 51, totals[index], `SUM(${letter}${first}:${letter}${last})`);
  }

  let next = 4, amount = [0n, 0], count = 0;
  const used = [];
  for (const [m, model] of models.entries()) {
    const r = first + m, start = next;
    const details = lines.filter(row => row[1] === model);
    const categories = [...new Set(details.map(row => row[2]))];
    const end = start + categories.length - 1;
    if (start < end) merges.add(`${mc}${start}:${mc}${end}`);
    for (const category of categories) {
      const row = next++;
      const quantity = sum(details.filter(line => line[2] === category).map(line => line[3]));
      const k = key(zone, model, category);
      assert.equal(rawCounts.get(k), quantity, k);
      rawCounts.delete(k);
      const style = start === end ? 43 : row === start ? 42 : row === end ? 58 : 49;
      check(mc + row, style, row === start ? model : null);
      check(gc + row, 43, listed(gc + row) || null);
      check(dc + row, 43, category);
      check(qc + row, 44, quantity);
      for (const l of [mc, gc, dc, qc]) assert.equal(actual.get(l + row).value ?? '', listed(l + row), l + row);
    }
    const line = byModel.get(key(zone, model));
    const qty = sum(details.map(d => d[3]));
    assert.equal(qty, line[5], model);
    assert.equal(listed('M' + r), model);
    assert.equal(listed('N' + r), String(qty));
    assert.equal(sum(indices.map(i => line[i])), qty, model);
    for (const [j, index] of indices.entries()) {
      const ref = cols[17 + j] + r, inventoryRef = cols[15 + j] + r;
      const source = list.get(inventoryRef);
      const n = line[index], style = r === first ? j ? 57 : 56 : j ? 60 : 59;
      assert.equal(source.value, String(n), inventoryRef);
      if (!n) {
        check(ref, style);
        continue;
      }
      assert.match(source.f, /^SUM\(\$[EJ]\$\d+(,\$[EJ]\$\d+)*\)$/, inventoryRef);
      check(ref, style, n, source.f);
      const hits = actual.get(ref).f.slice(4, -1).split(',');
      const values = hits.map(hit => {
        const [empty, letter, number] = hit.split('$');
        assert.deepEqual([empty, letter], ['', qc], ref);
        assert.ok(+number >= start && +number <= end, ref + ' 모델 범위');
        used.push(+number);
        const category = actual.get(dc + number).value;
        const group = /^(양품$|기타$|불량화소)/.test(category) ? undefined : index < 18 ? '불량' : '폐기';
        assert.equal(actual.get(gc + number).value, group, ref + ' 구분');
        return Number(actual.get(qc + number).value);
      });
      assert.equal(sum(values), n, ref + ' 명세 합');
    }
    const price = catalog.get(model)?.price, sku = listed('L' + r);
    if (catalog.has(model)) assert.equal(sku, catalog.get(model).code, model);
    assert.ok(expected.some(row => row[3] === model && row[2] === sku), model + ' 품목코드');
    if (!sku) {
      assert.ok(expected.filter(row => row[3] === model).every(row => !row[2]), model);
      noCodes.add(model);
    }
    check('L' + r, 34, sku || null);
    check('M' + r, 53, model);
    if (price === undefined) {
      check('N' + r, 54);
      add(missing, model, qty);
    } else {
      number('N' + r, 54, price);
      if (price === '0') zeroPriced += qty;
      else priced += qty;
    }
    const cost = product(price, qty);
    number('O' + r, 54, show(cost), `N${r}*P${r}`);
    check('P' + r, 55, qty, `SUM(Q${r}:${top ? 'AC' : 'AL'}${r})`);
    amount = plus(amount, cost);
    count += qty;
  }
  assert.equal(next - 4, top ? 29 : 198);
  assert.equal(count, totals[5]);
  assert.deepEqual(used.sort((a, b) => a - b), seq(4, next - 1), zone + ' 누락·중복 참조');
  references += used.length;
  number('O' + (last + 1), 64, show(amount), `SUM(O${first}:O${last})`);
  return amount;
}
const floor8 = await verifyArea(true), basement = await verifyArea(false), total = plus(floor8, basement);
assert.equal(rawCounts.size, 0);
assert.equal(references, 227);
check('N15', 63);
check('N16', 65);
check('N80', 70, 'TOTAL');
number('O80', 71, show(total), 'O15+O78');
assert.deepEqual([floor8, basement, total].map(show), ['26282700.3', '69339512.656', '95622212.956']);
const val = ref => actual.get(ref)?.value;
assert.deepEqual(['P5', 'P20', 'P10', 'P43', 'P11', 'P24', 'P14', 'P77'].map(val),
  ['371', '1075', '63', '15', '216', '57', '4', '1']);
assert.deepEqual(['L14', 'N14', 'N28', 'L77', 'N77', 'O77'].map(val),
  ['12-215010-01', '80311', '0', '12-270013-01', undefined, '0']);
assert.equal(+val('P5') + +val('P20'), 1446);
assert.deepEqual([priced, zeroPriced, missing.size, sum([...missing.values()])], [1413, 3, 14, 30]);
assert.equal(noCodes.size, 7);
assert.deepEqual(checked, new Set(actual.keys()), '예상 범위 밖 셀');
assert.equal(stringCount, +sst.a.count);
assert.equal(usedStrings.size, strings.length);
const occupied = new Set(), mergeDoc = one(sheet, 'mergeCells');
assert.equal(+mergeDoc.a.count, merges.size);
assert.equal(mergeDoc.children.length, merges.size);
for (const node of mergeDoc.children) {
  const range = node.a.ref;
  assert.ok(node.tag === 'mergeCell' && merges.delete(range), range);
  const [, from, first, to, last] = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(range);
  for (const r of seq(+first, +last)) for (const col of seq(cols.indexOf(from), cols.indexOf(to))) {
    const ref = cols[col] + r;
    assert.ok(!occupied.has(ref), '중첩 병합 ' + ref);
    occupied.add(ref);
    if (ref !== from + first) assert.equal(val(ref), undefined, ref);
  }
}
assert.equal(merges.size, 0);

// Re-open the final bytes and calculate in memory, never re-save the test edits.
const { SpreadsheetFile } = await import(pathToFileURL(require.resolve('@oai/artifact-tool')));
const book = await SpreadsheetFile.importXlsx(bytes);
const page = book.worksheets.getItem(name);
book.recalculate();
const tableValues = page.getRange('A1:AL201').values;
for (const [ref, { f, value, c }] of actual) {
  if (!f) continue;
  const [, column, row] = /^([A-Z]+)(\d+)$/.exec(ref);
  const result = tableValues[row - 1][cols.indexOf(column) - 1];
  if (c.a.t === 'str') assert.equal(result, value, ref);
  // The engine uses binary floats. The XML comparisons above are exact.
  else assert.equal(result.toFixed(3), Number(value).toFixed(3), ref + ' 재계산');
}
function change(address, number, expected) {
  page.getRange(address).values = [[number]];
  book.recalculate();
  for (const [ref, target] of Object.entries(expected)) {
    assert.equal(page.getRange(ref).values[0][0].toFixed(3), target.toFixed(3), address + ' → ' + ref);
  }
}
change('N77', 101.25, { O77: 101.25, O78: 69339613.906, O80: 95622314.206 });
change('J201', 2, { T77: 2, P77: 2, P20: 1076, O77: 202.5, O78: 69339715.156, O80: 95622415.456 });
change('E4', 7, { S6: 13, P6: 60, P5: 372, O15: 26337760.3, O80: 95677475.456 });
assert.ok(bytes.equals(await readFile(output)), '검증 중 출력 파일 변경');

console.log(`시트 1개 · 전체 ${checked.size}셀 · 수식 ${formulaCount}개 · 병합 ${mergeDoc.a.count}개 · 누락/중복/하드코딩/링크/오류 0`);
console.log('JSON·XLS 160박스 430건 일치 · 명세 227행 참조 각 1회 · 단가 및 양쪽 명세 변경 재계산 통과');
console.log(`8층 9모델 29행 371개 (SpecOut 192, B존 139, 불량 21, 폐기 19)  ${show(floor8)}원`);
console.log(`지하 57모델 198행 1,075개 (양품 220, SpecOut 347, B존 6, 불량 135, 폐기 367)  ${show(basement)}원`);
console.log(`TOTAL 1,446개  ${show(total)}원 · 단가 입력 ${priced + zeroPriced}개 (양수 ${priced}개, M270HAN01.0 0원 ${zeroPriced}개)`);
console.log('단가 공란 14모델 30개  ' + [...missing].map(([m, n]) => m + '(' + n + ')').join(', '));
console.log('품목코드 원본 공란  ' + [...noCodes].join(', '));

// GridCraft re-saved the desktop summary, removing calcChain and re-indexing
// styles. Keep the original package assertions intact. Before running those on
// a fresh build, compare *all* populated cells/formulas, filters and merges with
// the actual desktop summary. Never give the summary builder the live path.
async function summaryContents(path) {
  const pkg = await open(path);
  const strings = sharedStrings(await readPart(pkg, 'xl/sharedStrings.xml'));
  const tabs = all(one(await readPart(pkg, 'xl/workbook.xml'), 'sheets'), 'sheet');
  return Promise.all(tabs.map(async (tab, i) => {
    const doc = await readPart(pkg, 'xl/worksheets/sheet' + (i + 1) + '.xml');
    const populated = new Map();
    for (const [ref, cell] of cells(doc, strings)) {
      if (cell.f || cell.value != null) populated.set(ref, [cell.f, cell.value ?? '', cell.c.a.t ?? 'n']);
    }
    return { name: tab.a.name, populated, filter: all(doc, 'autoFilter')[0]?.a.ref,
      merges: all(one(doc, 'mergeCells'), 'mergeCell').map(m => m.a.ref).sort() };
  }));
}
function run(script, directory) {
  return execFileSync(process.execPath, [fileURLToPath(new URL(script, import.meta.url))], {
    cwd: directory === q4 ? tmpdir() : directory, encoding: 'utf8', windowsHide: true, timeout: 240000,
    env: { ...process.env, PANEL_Q4_DIR: directory },
  });
}
async function regress() {
  const desktop = await open(summary);
  if (desktop.file('xl/calcChain.xml')) {
    console.log(run('./verify_v2.mjs', q4).trim().split('\n').slice(-8).join('\n'));
    return;
  }
  assert.match(await xml(desktop, 'docProps/app.xml'), /<Application>GridCraft<\/Application>/);
  const fixture = await mkdtemp(join(tmpdir(), 'panel-valuation-check-'));
  const copy = join(fixture, snapshot), rebuilt = join(fixture, summaryName);
  try {
    await copyFile(join(q4, snapshot), copy);
    run('../scripts/build_q4_summary_xlsx.mjs', fixture);
    const archived = await summaryContents(summary);
    assert.deepEqual(archived, await summaryContents(rebuilt), '통합정리 원본과 재생성본의 셀·수식·병합·필터 차이');
    console.log(`기존 GridCraft 통합정리본 calcChain 없음 · ${sum(archived.map(s => s.populated.size))}셀 일치`);
    console.log('verify_v2.mjs · 임시 재생성본');
    console.log(run('./verify_v2.mjs', fixture).trim().split('\n').slice(-8).join('\n'));
  } finally {
    for (const path of [copy, rebuilt, join(fixture, 'debug.log')]) {
      await unlink(path).catch(e => { if (e.code !== 'ENOENT') throw e; });
    }
    await rmdir(fixture);
  }
}
try {
  if (!process.argv.includes('--valuation-only')) await regress();
} finally {
  assert.deepEqual(await fingerprint(summary), before, '기존 통합정리 변경');
  console.log(`통합정리 미변경 · ${before.size}바이트 · mtimeNs ${before.mtimeNs} · SHA-256 일치`);
}
