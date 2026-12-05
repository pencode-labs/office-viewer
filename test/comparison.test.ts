import assert from 'node:assert/strict';
import test from 'node:test';
import { strToU8, zipSync } from 'fflate';
import { decode, encode, EditorMessageCodec } from '@pencode/peb';
import { Archive } from '../src/archive.js';
import { WorkbookComparison } from '../src/comparison.js';
import { Workbook } from '../src/workbook.js';
import type { Cell } from '../src/grid.js';

function book(sheets: [name: string, rows: string, hidden?: boolean][], shared: string) {
  const files: Record<string, string> = {
    'xl/workbook.xml': '<workbook><sheets>' + sheets.map(([name,,hidden],i) =>
      `<sheet name="${name}" r:id="r${i}" ${hidden ? 'state="hidden"' : ''}/>`).join('') + '</sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<Relationships>' + sheets.map((_,i) =>
      `<Relationship Id="r${i}" Target="sheet${i}.xml"/>`).join('') + '</Relationships>',
    'xl/sharedStrings.xml': '<sst>' + shared + '</sst>',
  };
  sheets.forEach(([, rows], i) => { files['xl/sheet'+i+'.xml'] = '<worksheet><sheetData>'+rows+'</sheetData></worksheet>'; });
  return new Workbook(new Archive(zipSync(Object.fromEntries(Object.entries(files).map(([key, value]) => [key, strToU8(value)])))), true);
}

test('compares typed values, shared formulas and cached results across reordered, hidden and one-sided sheets', () => {
  const rows = (old: boolean) => `<row r="1">
    <c r="A1" t="s"><v>${old ? 0 : 1}</v></c>
    <c r="B1"><f>${old ? '2+2' : '2*2'}</f><v>4</v></c>
    <c r="C1" ${old ? '' : 't="str"'}><v>1</v></c>
    <c r="D1"><f t="shared" si="${old ? 0 : 92}">A1+$B$9+LEN("A1")</f><v>4</v></c>
    <c r="${old ? 'E1' : 'F1'}"><v>5</v></c>
    <c r="G1" s="${old ? 0 : 2}"/>
    <c r="H1"><f>NOW()</f><v>${old ? 10 : 12}</v></c>
    <c r="I1"><v>${old ? '1.0' : '1'}</v></c>
  </row><row r="2"><c r="D2">${old ? '<f t="shared" si="0"/>' : '<f>A2+$B$9+LEN("A1")</f>'}<v>4</v></c></row>`;
  const old = book([['Main', rows(true)], ['Gone', '', true]], '<si><t>same</t></si>');
  const next = book([['New', ''], ['Main', rows(false)]], '<si><t>other</t></si><si><t>same</t></si>');
  const view = new WorkbookComparison([old, next], {root: '', left: {label:'old'}, right: {label:'new'}});
  const event = (kind: string, ref = '', value = '') => {
    const msg = decode(EditorMessageCodec, encode(EditorMessageCodec, {editor:'excel-diff', event:{kind,ref,value}}));
    return view.handle(msg, '').view!.html!;
  };
  const html = event('compare');
  assert.match(html, /Gone · 删除 · 隐藏/);
  assert.match(html, /New · 新增/);
  assert.match(html, /B1 · 1 \/ 5/);
  const panes = [...html.matchAll(/data-pencode-grid="([^"]+)"/g)].map(m => JSON.parse(m[1]!.replaceAll('&quot;', '"')));
  const read = (side: number): Cell[] => {
    const html = event('grid', panes[side].source, JSON.stringify({all:true, metadata:true, request:1, offset:0, firstRow:0, endRow:4, firstColumn:0, endColumn:10}));
    const chunk = JSON.parse(html.match(/data-pencode-grid-chunk="([^"]+)"/)![1]!.replaceAll('&quot;', '"'));
    return JSON.parse(Buffer.from(chunk.data, 'base64').toString()).cells;
  };
  assert.deepEqual(read(0), [[1,1,'same',0],[1,2,'=2+2',1],[1,3,'1',1],[1,4,'4',0],[1,5,'5',1],[1,8,'10',1],[1,9,'1.0',0],[2,4,'4',0]]);
  assert.deepEqual(read(1), [[1,1,'same',0],[1,2,'=2*2',1],[1,3,'"1"',1],[1,4,'4',0],[1,6,'5',1],[1,8,'12',1],[1,9,'1',0],[2,4,'4',0]]);
  assert.match(event('click','next'), /C1 · 2 \/ 5/);
  assert.match(event('click','previous'), /B1 · 1 \/ 5/);
  assert.match(event('click','sheet-1'), /无单元格变化/);
});
