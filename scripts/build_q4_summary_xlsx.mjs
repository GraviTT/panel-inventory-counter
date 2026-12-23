// node scripts/build_q4_summary_xlsx.mjs
// Use the same desktop inputs and bundled Node dependencies as tests/verify_v2.mjs.
import assert from 'node:assert/strict';
import { readFile, rename, unlink, writeFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const require = createRequire(import.meta.url);
const runtime = join(homedir(), '.cache/codex-runtimes/codex-primary-runtime/dependencies/node');
const resolve = name => require.resolve(name, { paths: [runtime, process.cwd()] });
const JSZip = require(resolve('jszip'));
const { xml2js } = require(resolve('xml-js'));
const { Workbook, SpreadsheetFile } = await import(pathToFileURL(resolve('@oai/artifact-tool')));

const root = process.env.PANEL_XLS_DIR || join(homedir(), 'Desktop/업무/02_패널_재고');
const q3 = process.env.PANEL_Q3_DIR || join(root, '3분기');
const q4 = process.env.PANEL_Q4_DIR || join(root, '2026 4분기');
const output = join(q4, '2026년_4분기_패널_재고_통합정리.xlsx');
const data = JSON.parse(await readFile(join(q4, '2026-Q4_앱불러오기용.json'), 'utf8'));
const zip = await JSZip.loadAsync(await readFile(join(q3, '패널_재고_집계표 (1).xlsx')), { checkCRC32: true });
const part = name => zip.file(name).async('string');
const replacePart = (name, xml) => zip.file(name, xml, { createFolders: false, date: zip.file(name).date });
const sheetPath = i => `xl/worksheets/sheet${i}.xml`;
const parse = xml => xml2js(xml, { compact: true, attributesKey: 'attr', textKey: 'text' });
const sequence = (start, end) => Array.from({ length: end - start + 1 }, (_, i) => start + i);
const col = n => (n > 26 ? 'A' : '') + String.fromCharCode(65 + (n - 1) % 26);
const sum = items => items.reduce((a, b) => a + b, 0);
const escapeXml = s => String(s).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
const source = await Promise.all([1, 2, 3].map(i => part(sheetPath(i))));
const sst = (await part('xl/sharedStrings.xml')).replace('<t>원본 행</t>', '<t>박스 번호</t>');
const strings = parse(sst).sst.si.map(si => si.t.text.replaceAll('\r\n', '\n'));
const original = parse(source[0]).worksheet;
const cells = new Map(original.sheetData.row.flatMap(row => row.c.map(c => [c.attr.r, c])));
function value(address) {
  const cell = cells.get(address);
  return cell?.attr.t === 's' ? strings[cell.v.text] : cell?.v?.text ?? '';
}

// Keep the original model order, then append new models in physical box order.
function inventory(zone, first, last) {
  const rows = data.boxes.filter(b => b.zone === zone).map(b => ({ ...b, number: Number(b.code.split('-')[1]) }))
    .sort((a, b) => a.number - b.number)
    .flatMap(b => b.items.map(i => [b.number, i.model, i.category, i.quantity]));
  const models = new Map(sequence(first, last).map(r => [value('M' + r), new Set()]));
  for (const [, model, category, qty] of rows) {
    assert.ok(model && category && Number.isSafeInteger(qty) && qty > 0);
    if (!models.has(model)) models.set(model, new Set());
    models.get(model).add(category);
  }
  for (const [model, details] of models) if (!details.size) models.delete(model);
  return { zone, rows, models, total: sum(rows.map(row => row[3])) };
}
const upper = inventory('8층', 6, 13), lower = inventory('지하', 20, 75);
assert.deepEqual([data.quarter.current, data.boxes.length, upper.rows.length, lower.rows.length,
  upper.models.size, lower.models.size, upper.total, lower.total], ['2026-Q4', 160, 83, 347, 9, 57, 371, 1075]);

// The first matching SKU wins. Some template models have a literal SKU in L only.
const lookup = sequence(2, 85).map(r => [value('AL' + r), value('AM' + r)]);
const firstSku = new Map(lookup.map(([sku, model]) => [model, sku]).reverse());
const skuByModel = new Map(firstSku);
for (const r of [...sequence(6, 13), ...sequence(20, 75)]) {
  const model = value('M' + r), sku = value('L' + r);
  if (sku) skuByModel.set(model, sku);
}
const supplement = lookup.length + 2;
for (const [model, sku] of skuByModel) {
  if (sku && !firstSku.get(model)) lookup.push([sku, model]);
}
function skuFormula(model, r) {
  // Excel returns 0 for a matched empty AL cell. Skip those original blank keys
  // without modifying AL2:AM85 or letting a later grade override the default SKU.
  const last = lookup.length + 1;
  const ranges = firstSku.get(model) === ''
    ? `$AM$${supplement}:$AM$${last},$AL$${supplement}:$AL$${last}`
    : '$AM:$AM,$AL:$AL';
  return `=_xlfn.XLOOKUP(M${r},${ranges},"")`;
}

const pixel = ['불량화소\nSpecOut', 'B존 불량화소'];
const defects = ['이물', '녹', '얼룩', '무라', '빛샘', '노란얼룩', '기포', '불량 기타'];
const scraps = ['커넥터파손', '파손', '백라이트 불량', '출력불량', '라인디펙트', '화면미출력',
  '백화', '시트지 불량', '스크래치', '기구불량', '폐기 기타'];
const aliases = new Map([
  ['불량화소 A존', pixel[0]], ['불량화소 SpecOut', pixel[0]], ['불량화소 B존', pixel[1]],
  ['이물 A존', '이물'], ['이물 B존', '이물'], ['바코드 없음', '불량 기타'],
  ['커넥터 파손', '커넥터파손'], ['백화면', '백화'], ['홀 없음', '기구불량'],
  ['백라이트바 불량', '백라이트 불량'], ['백라이트 더러움', '백라이트 불량'],
]);
function bucket(model, category) {
  if (category === '기타') return model === 'LM238WF1-SLK1' ? '기구불량' : '폐기 기타';
  return aliases.get(category) ?? category;
}
function group(category, key) {
  if (category === '기타' || category === '양품' || pixel.includes(key)) return null;
  return defects.includes(key) ? '불량' : '폐기';
}

// Keep Excel's exact cell XF indices, including blank merged cells and edge borders.
const book = Workbook.create();
function grid(name, height, width) {
  const sheet = book.worksheets.add(name);
  const rows = sequence(2, height).map(() => Array(width - 1).fill(null));
  const styles = new Map(), merges = [];
  function put(r, c, style, content = null) {
    rows[r - 2][c - 2] = content;
    styles.set(col(c) + r, style);
  }
  return { sheet, rows, styles, merges, put, height, width };
}
const detailEnd = inv => 3 + sum([...inv.models.values()].map(set => set.size));
const main = grid('재고 목록', detailEnd(lower), 39);
function baseSheet(inv) {
  const base = grid(inv.zone + ' 기초자료', inv.rows.length + 3, 7);
  base.merges.push('B2:E2');
  base.put(2, 7, 6);
  ['박스 번호', '모델명', '상세분류', '수량'].forEach((label, i) => {
    base.put(2, i + 2, 8, i === 0 ? base.sheet.name : null);
    base.put(3, i + 2, 2, label);
    inv.rows.forEach((row, j) => base.put(j + 4, i + 2, [3, 4, 4, 5][i], row[i]));
  });
  return base;
}
const grids = [main, baseSheet(upper), baseSheet(lower)];
const { put, merges } = main;
for (let r = 2; r <= main.height; r++) for (let c = 2; c <= 10; c++) put(r, c, 9);
lookup.forEach(([sku, model], i) => {
  put(i + 2, 38, 29, sku || null);
  put(i + 2, 39, 29, model);
});

function detailBlock(inv, start) {
  const area = c => `'${inv.zone} 기초자료'!$${c}$4:$${c}$${inv.rows.length + 3}`;
  put(2, start, 9, inv.zone + ' 재고');
  ['모델명', '구분', '상세분류', '수량'].forEach((v, i) => put(3, start + i, 2, v));
  const links = new Map();
  let r = 4;
  for (const [model, categories] of inv.models) {
    const first = r, end = r + categories.size - 1, keyCol = col(start);
    if (end > first) merges.push(`${keyCol}${first}:${keyCol}${end}`);
    const refs = new Map();
    for (const category of categories) {
      const key = bucket(model, category);
      if (!refs.has(key)) refs.set(key, []);
      refs.get(key).push(`$${col(start + 3)}$${r}`);
      put(r, start, end > first ? 7 : 1, r === first ? model : null);
      put(r, start + 1, 1, group(category, key));
      put(r, start + 2, 1, category);
      put(r, start + 3, 10, `=SUMIFS(${area('E')},${area('C')},$${keyCol}$${first},${area('D')},${col(start + 2)}${r})`);
      r++;
    }
    links.set(model, refs);
  }
  return links;
}

function summary(inv, title, links) {
  const top = inv === upper;
  const active = new Set([...links.values()].flatMap(refs => [...refs.keys()]));
  const plain = top ? pixel : ['양품', ...pixel];
  const defect = defects.filter(k => !top || active.has(k));
  const scrap = scraps.filter(k => !top || active.has(k));
  const buckets = [...plain, ...defect, ...scrap];
  for (const key of active) assert.ok(buckets.includes(key), `Unmapped: ${inv.zone} ${key}`);
  const header = title + 1, totals = title + 3, end = totals + links.size;
  const firstDef = 15 + plain.length, firstScrap = firstDef + defect.length, last = 14 + buckets.length;
  for (let c = 13; c <= 36; c++) if (c !== 25) put(title, c, 12, c === 13 ? inv.zone + ' 재고' : null);
  if (top) for (let r = header; r <= end; r++) put(r, 36, 11);
  ['품목코드', '모델', '현재 수량', ...plain].forEach((label, i) => {
    const c = 12 + i, bottom = c === 12 ? totals : header + 1;
    merges.push(`${col(c)}${header}:${col(c)}${bottom}`);
    for (let r = header; r <= bottom; r++) {
      const wrap = r === header && label === pixel[0];
      put(r, c, c === 15 ? (wrap ? 24 : 25) : (wrap ? 18 : 17), r === header ? label : null);
    }
  });
  for (const [name, start, finish] of [['불량', firstDef, firstScrap - 1], ['폐기', firstScrap, last]]) {
    merges.push(`${col(start)}${header}:${col(finish)}${header}`);
    for (let c = start; c <= finish; c++) {
      const label = buckets[c - 15];
      put(header, c, 15, c === start ? `="${name} 총 수량 : "&SUM(${col(start)}${totals}:${col(finish)}${totals})` : null);
      put(header + 1, c, 16, top && label === '기구불량' ? '나사 홀 없음' : label.replace(/^(불량|폐기) 기타$/, '기타'));
    }
  }
  put(totals, 13, 19, '총 수량');
  for (let c = 14; c <= last; c++) {
    put(totals, c, c === 15 ? 26 : 20, `=SUM(${col(c)}${totals + 1}:${col(c)}${end})`);
  }
  let r = totals;
  for (const [model, refs] of links) {
    r++;
    put(r, 12, 29, skuFormula(model, r));
    put(r, 13, 21, model);
    put(r, 14, 22, `=SUM(O${r}:${col(last)}${r})`);
    buckets.forEach((key, i) => {
      const style = r === totals + 1 ? (i ? 23 : 27) : (i ? 14 : 28);
      put(r, 15 + i, style, refs.has(key) ? `=SUM(${refs.get(key).join(',')})` : '=0');
    });
  }
  return end;
}
const upperEnd = summary(upper, 2, detailBlock(upper, 2));
const lowerTitle = upperEnd + 3;
const lowerEnd = summary(lower, lowerTitle, detailBlock(lower, 7));
const noteRow = lowerTitle + 4 + [...lower.models.keys()].indexOf('G150XTN03.5');
assert.deepEqual([upperEnd, lowerEnd, main.height], [14, 77, 201]);

for (const grid of grids) {
  grid.sheet.getRange('B2').write(grid.rows);
  for (const ref of grid.merges) grid.sheet.mergeCells(ref);
}
book.recalculate();
const calculated = await JSZip.loadAsync((await SpreadsheetFile.exportXlsx(book)).data);

// Transfer the calculated cell contents into the original Excel package. A generic
// XLSX round-trip would rewrite the fonts, style indices, VML and printer settings.
const chain = [[], [], [], [], []]; // SUMIFS / buckets / row totals / column totals / group labels
// Reserve the lookup's original string IDs. Reuse the other slots for live strings
// only, keeping Excel's distinct phonetic runs intact.
const fragments = sst.match(/<si>[^]*?<\/si>/g);
const shared = [], slots = new Map();
for (const [ref, cell] of cells) {
  if (!/^A[LM]\d+$/.test(ref) || cell.attr.t !== 's') continue;
  const id = Number(cell.v.text);
  slots.set(id, id);
  shared[id] = fragments[id];
}
let stringCount = 0, nextSlot = 0;
function stringId(ref, text) {
  // The new Y4 header shares the basement's narrow '기타' column. Fit this run
  // only, without widening Y or changing any XF, font definition or other label.
  if (ref === 'Y4' && text === '시트지 불량') {
    stringCount++;
    return shared.push(`<si><r><rPr><rFont val="맑은 고딕"/><sz val="9"/></rPr><t>${text}</t></r></si>`) - 1;
  }
  const old = cells.get(ref);
  const id = old?.attr.t === 's' && value(ref) === text ? Number(old.v.text) : strings.indexOf(text);
  assert.ok(id >= 0, `Unknown template string at ${ref}: ${text}`);
  if (!slots.has(id)) {
    while (shared[nextSlot]) nextSlot++;
    slots.set(id, nextSlot);
    shared[nextSlot] = fragments[id];
  }
  stringCount++;
  return slots.get(id);
}
function cellXml(ref, style, cell) {
  const start = `<c r="${ref}" s="${style}"`;
  const formula = cell?.f?.text, cached = cell?.v?.text;
  if (formula != null) {
    const text = cell.attr.t === 'str';
    assert.ok(text || (cell.attr.t === 'n' && Number.isFinite(Number(cached))), `${ref}: ${cached}`);
    const level = formula.startsWith('SUMIFS') || formula.startsWith('_xlfn.') ? 0
      : formula.startsWith('"') ? 4 : formula === '0' || formula.startsWith('SUM($') ? 1
      : /^N\d+$/.test(ref) && !['N5', 'N20'].includes(ref) ? 2 : 3;
    chain[level].push(`<c r="${ref}" i="1"/>`);
    return start + (text ? ' t="str"' : '') + `><f>${escapeXml(formula)}</f><v>${escapeXml(cached ?? '')}</v></c>`;
  }
  if (cached == null) return start + '/>';
  if (cell.attr.t === 'n') return start + `><v>${cached}</v></c>`;
  return start + ` t="s"><v>${stringId(ref, cached)}</v></c>`;
}
async function serialize(grid, i) {
  const path = sheetPath(i + 1);
  const xml = await calculated.file(path).async('string');
  const rows = parse(xml.replace(/(<\/?)(?:x:)/g, '$1')).worksheet.sheetData.row;
  const computed = new Map(rows.flatMap(row => [row.c].flat().map(c => [c.attr.r, c])));
  if (i === 0) {
    assert.equal(Number(computed.get('N5').v.text), upper.total);
    assert.equal(Number(computed.get('N20').v.text), lower.total);
    for (const r of [...sequence(6, upperEnd), ...sequence(lowerTitle + 4, lowerEnd)]) {
      const model = computed.get('M' + r).v.text;
      assert.equal(computed.get('L' + r).v?.text ?? '', skuByModel.get(model) ?? '', model);
    }
  }
  const body = sequence(2, grid.height).map(r => {
    const short = !i && r <= lowerEnd;
    const height = short ? 'ht="16.5"' : 'ht="21.95" customHeight="1"';
    const right = i ? (r <= 16 ? 7 : 5) : (r <= Math.ceil((lookup.length + 1) / 16) * 16 ? 39 : 10);
    const row = sequence(2, grid.width).map(c => {
      const ref = col(c) + r;
      return grid.styles.has(ref) ? cellXml(ref, grid.styles.get(ref), computed.get(ref)) : '';
    }).join('');
    return `<row r="${r}" spans="2:${right}" ${height}>${row}</row>`;
  }).join('');
  const ranges = grid.merges.map(ref => `<mergeCell ref="${ref}"/>`).join('');
  let result = source[i]
    .replace(/<dimension [^>]+\/>/, `<dimension ref="B2:${col(grid.width)}${grid.height}"/>`)
    .replace(/<sheetData>[^]*?<\/sheetData>/, () => '<sheetData>' + body + '</sheetData>')
    .replace(/<mergeCells [^]*?<\/mergeCells>/, `<mergeCells count="${grid.merges.length}">${ranges}</mergeCells>`);
  if (i === 0) {
    // Extend the template's zero-quantity font rules through AA and the last B1 model.
    result = result.replace(/<autoFilter ref="[^"]+"/, `<autoFilter ref="G3:J${main.height}"`)
      .replace(/sqref="T3 [^"]+"/, 'sqref="T3 M1:X2 Z18 M4:X17 Z15:AJ17 Z1:AJ2 Z3:AI14 Z19:AJ1048576 M19:X1048576 L3:Q3 L18:R18"')
      .replace('sqref="Y18:Y75"', `sqref="Y4:Y${upperEnd} Y19:Y${lowerEnd}"`);
  }
  replacePart(path, result);
}
for (const [i, grid] of grids.entries()) await serialize(grid, i);
assert.ok(Array.from(shared).every(Boolean));
replacePart('xl/sharedStrings.xml', sst.replace(/count="\d+" uniqueCount="\d+"/, `count="${stringCount}" uniqueCount="${shared.length}"`)
  .replace(/<si>[^]*<\/si>/, () => shared.join('')));
replacePart('xl/calcChain.xml', (await part('xl/calcChain.xml')).replace(/<c [^]*<\/calcChain>/, chain.flat().join('') + '</calcChain>'));
replacePart('xl/workbook.xml', (await part('xl/workbook.xml')).replace(/\$G\$3:\$J\$\d+/, () => `$G$3:$J$${main.height}`));
replacePart('xl/comments1.xml', (await part('xl/comments1.xml')).replace('ref="Y43"', `ref="Y${noteRow}"`));
const shift = noteRow - 43;
replacePart('xl/drawings/vmlDrawing1.vml', (await part('xl/drawings/vmlDrawing1.vml'))
  .replace('<x:Row>42</x:Row>', `<x:Row>${noteRow - 1}</x:Row>`)
  .replace('16, 17, 41, 12, 17, 64, 45, 3', `16, 17, ${41 + shift}, 12, 17, 64, ${45 + shift}, 3`)
  .replace('margin-top:683.25pt', `margin-top:${683.25 + shift * 16.5}pt`));

const bytes = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
await JSZip.loadAsync(bytes, { checkCRC32: true });
const tmp = output + '.' + process.pid + '.tmp';
await writeFile(tmp, bytes, { flag: 'wx' });
try {
  await rename(tmp, output);
} catch (error) {
  await unlink(tmp);
  throw error;
}
console.log(`${output}\n8층 ${upper.total}, 지하 ${lower.total}, 합계 ${upper.total + lower.total} / 수식 ${chain.flat().length}개`);
