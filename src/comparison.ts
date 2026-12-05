import { execFile } from 'node:child_process';
import { lstatSync, realpathSync } from 'node:fs';
import { isAbsolute, relative, resolve, sep } from 'node:path';
import { promisify } from 'node:util';
import type { ComparisonInput, ComparisonSide, EditorMessage, EditorReply, Input } from '@pencode/peb';
import { Archive, OfficeFile, attr, child, text } from './archive.js';
import { GridSheet } from './grid.js';
import type { Cell, GridWindow } from './grid.js';
import { escape } from './render.js';
import { Workbook, columnName } from './workbook.js';

const git = promisify(execFile);

async function openBook(root: string, side: ComparisonSide, signal: AbortSignal): Promise<Workbook | undefined> {
  let bytes: Uint8Array;
  if (side.blob) {
    if (!/^(?:[a-f0-9]{40}|[a-f0-9]{64})$/.test(side.blob)) throw new Error('无效的 Git 对象');
    const result = await git('git', ['-C', root, 'cat-file', 'blob', side.blob],
      { encoding: 'buffer', maxBuffer: 32 << 20, windowsHide: true, signal });
    bytes = result.stdout;
  } else if (side.path) {
    const name = resolve(root, side.path);
    const local = relative(realpathSync(root), realpathSync(name));
    if (isAbsolute(local) || local === '..' || local.startsWith('..' + sep) || !lstatSync(name).isFile()) {
      throw new Error('工作区版本必须是仓库内的普通文件');
    }
    const file = new OfficeFile(name);
    try { bytes = file.read(0, file.size); } finally { file.close(); }
  } else {
    return undefined;
  }
  return new Workbook(new Archive(bytes), true);
}

// Zero-based packed coordinates sort in row-major order, including XFD1048576.
const columns = 16384;
const rowOf = (key: number) => Math.floor(key / columns) + 1;
const columnOf = (key: number) => key % columns + 1;
interface Value { key: number; type: string; raw: string; display: string; formula?: string }

function* values(book: Workbook | undefined, index: number | undefined): Generator<Value, undefined> {
  if (!book || index === undefined) return;
  const shared = new Map<string, { row: number; column: number; formula: string }>();
  yield* book.open(index, true).readCells<Value>((row, column, cell) => {
    const f = child(cell, 'f'), v = child(cell, 'v');
    let formula = f && text(f);
    if (f && attr(f, 't') === 'shared') {
      const id = attr(f, 'si');
      if (formula) shared.set(id, { row, column, formula });
      else {
        const master = shared.get(id);
        if (!master) throw new Error('缺少共享公式定义');
        formula = shiftFormula(master.formula, row - master.row, column - master.column);
      }
    }
    const stored = attr(cell, 't') || 'n';
    const type = ['s', 'inlineStr', 'str'].includes(stored) ? 'text' : stored;
    const display = book.value(cell);
    if (!f && !v && !display) return;
    let raw = type === 'text' || type === 'b' ? display : text(v);
    if (type === 'n' && raw && Number.isFinite(Number(raw))) raw = String(Number(raw));
    if (!raw && !f) return;
    return { key: (row - 1) * columns + column - 1, type, raw, display: display || (f ? '=' + formula : raw), formula };
  });
}

// Translate relative A1 references in shared formulas, leaving strings, quoted
// sheet names, structured references, and absolute components intact.
function shiftFormula(formula: string, rows: number, cols: number): string {
  return formula.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|\[(?:[^\[\]]|\[[^\]]*\])*\]|(?<![\w.])(\$?)([A-Z]{1,3})(\$?)([1-9]\d*)(?![\w.!(])/gi,
    (match, fixedCol?: string, letters?: string, fixedRow?: string, digits?: string) => {
      if (!letters || !digits) return match;
      let col = 0;
      for (const letter of letters.toUpperCase()) col = col*26 + letter.charCodeAt(0)-64;
      let row = Number(digits);
      if (col > columns || row > 1048576) return match;
      if (!fixedCol) col += cols;
      if (!fixedRow) row += rows;
      if (row < 1 || row > 1048576 || col < 1 || col > columns) return '#REF!';
      return fixedCol + columnName(col) + fixedRow + row;
    });
}

interface Pair { key: number; left: string; right: string; changed: boolean }
class SheetComparison {
  readonly cells: Pair[] = [];
  readonly changes: number[] = [];
  rows = 0;
  columns = 0;
  constructor(left: Generator<Value, undefined>, right: Generator<Value, undefined>) {
    let a = left.next().value, b = right.next().value;
    while (a || b) {
      const key = Math.min(a?.key ?? Infinity, b?.key ?? Infinity);
      const old = a?.key === key ? a : undefined, next = b?.key === key ? b : undefined;
      const formulaChanged = old?.formula !== next?.formula;
      const changed = !old || !next || formulaChanged || old.type !== next.type || old.raw !== next.raw;
      let before = old?.display ?? '', after = next?.display ?? '';
      if (formulaChanged) {
        if (old?.formula !== undefined) before = '=' + old.formula;
        if (next?.formula !== undefined) after = '=' + next.formula;
      } else if (changed && old && next && before === after) {
        before = old.raw; after = next.raw;
        if (old.type !== next.type) {
          if (old.type === 'text') before = JSON.stringify(before);
          if (next.type === 'text') after = JSON.stringify(after);
        }
      }
      if (changed) this.changes.push(key);
      this.cells.push({key, left: before, right: after, changed});
      this.columns = Math.max(this.columns, columnOf(key));
      this.rows = rowOf(key);
      if (old) a = left.next().value;
      if (next) b = right.next().value;
    }
  }
}

class ComparisonPane extends GridSheet {
  constructor(private readonly sheet: SheetComparison, private readonly side: 'left' | 'right') {
    super();
    this.rowCount = sheet.rows;
    this.columnCount = sheet.columns;
    this.defaultWidth = 128;
  }
  protected override metadata() {
    const color = this.side === 'left' ? 'removedTextBackground' : 'insertedTextBackground';
    return { styles: ['', 'background-color:var(--vscode-diffEditor-' + color + ');'] };
  }
  protected *cells(window: GridWindow): Generator<Cell> {
    const cells = this.sheet.cells;
    let i = 0, end = cells.length;
    if (!window.all) {
      const start = (Math.max(1,window.firstRow)-1)*columns;
      while (i < end) {
        const mid = Math.floor((i+end)/2);
        if (cells[mid]!.key < start) i = mid+1; else end = mid;
      }
    }
    for (; i < cells.length; i++) {
      const cell = cells[i]!, row = rowOf(cell.key), col = columnOf(cell.key);
      if (!window.all && row >= window.endRow) break;
      if (!window.all && (col < window.firstColumn || col >= window.endColumn)) continue;
      if (cell[this.side]) yield [row, col, cell[this.side], cell.changed ? 1 : 0];
    }
  }
}

interface SheetPair { name: string; left?: number; right?: number }
export class WorkbookComparison {
  private readonly sheets: SheetPair[];
  private index = 0;
  private change = 0;
  private sheet!: SheetComparison;
  private panes!: [ComparisonPane, ComparisonPane];

  constructor(private readonly books: [Workbook | undefined, Workbook | undefined], private readonly input: ComparisonInput) {
    const names = new Map<string, SheetPair>();
    for (const side of ['left', 'right'] as const) {
      const book = books[side === 'left' ? 0 : 1];
      book?.sheets.forEach(({ name }, index) => {
        let sheet = names.get(name);
        if (!sheet) { sheet = { name }; names.set(name, sheet); }
        sheet[side] = index;
      });
    }
    this.sheets = Array.from(names.values());
    this.select(0);
  }
  private select(index: number) {
    const pair = this.sheets[index];
    if (!pair) throw new Error('没有可比较的工作表');
    this.index = index; this.change = 0;
    this.sheet = new SheetComparison(values(this.books[0], pair.left), values(this.books[1], pair.right));
    this.panes = [new ComparisonPane(this.sheet, 'left'), new ComparisonPane(this.sheet, 'right')];
  }
  handle(message: EditorMessage, css: string): Input<EditorReply> {
    const { kind, ref, value } = message.event;
    if (kind === 'grid') {
      const pane = this.panes.find(pane => pane.source === ref);
      const html = pane?.chunk(JSON.parse(value) as GridWindow);
      return html ? { view: { html } } : {};
    }
    if (kind === 'click') {
      if (/^sheet-\d+$/.test(ref)) {
        const index = Number(ref.slice(6));
        if (index === this.index) return {};
        this.select(index);
      } else if (ref === 'previous' && this.change > 0) this.change--;
      else if (ref === 'next' && this.change + 1 < this.sheet.changes.length) this.change++;
      else return {};
    }
    const key = this.sheet.changes[this.change];
    const row = key === undefined ? 1 : rowOf(key);
    const column = key === undefined ? 1 : columnOf(key);
    const count = this.sheet.changes.length;
    const position = count ? `${columnName(column)}${row} · ${this.change + 1} / ${count}` : '无单元格变化';
    const events: { ref: string; kind: string }[] = [];
    const button = (ref: string, label: string, attrs: string) => {
      events.push({ ref, kind: 'click' });
      return `<button type="button" data-ref="${ref}" ${attrs}>${escape(label)}</button>`;
    };
    const tabs = this.sheets.map((sheet, i) => {
      const hidden = this.books[0]?.sheets[sheet.left!]?.hidden || this.books[1]?.sheets[sheet.right!]?.hidden;
      let label = sheet.name;
      if (sheet.left === undefined) label += ' · 新增';
      if (sheet.right === undefined) label += ' · 删除';
      if (hidden) label += ' · 隐藏';
      return button(`sheet-${i}`, label, `aria-pressed="${i === this.index}"`);
    }).join('');
    const previous = button('previous', '上一处', this.change ? '' : 'disabled');
    const next = button('next', '下一处', this.change + 1 < count ? '' : 'disabled');
    const panes = this.panes.map((pane, i) => {
      const side = i === 0 ? 'left' : 'right';
      const label = (i === 0 ? '旧版本 · ' : '新版本 · ') + this.input[side].label;
      const grid = pane.render(`grid-${side}`, [row, column]);
      return `<section class="comparison-pane"><header>${escape(label)}</header><div class="office-content workbook">${grid}</div></section>`;
    }).join('');
    const html = `<section class="office-viewer excel"><header class="office-toolbar"><nav class="sheet-tabs">${tabs}</nav>` +
      `<div class="comparison-navigation">${previous}<span>${position}</span>${next}</div></header><div class="comparison-panes">${panes}</div></section>`;
    return { view: { html, css, events } };
  }
}

export function comparisonViewer(signal: AbortSignal, css: string) {
  let comparison: WorkbookComparison | undefined;
  signal.addEventListener('abort', () => { comparison = undefined; }, { once: true });
  return async (message: EditorMessage) => {
    if (message.event.kind === 'compare') {
      const input = JSON.parse(message.event.value) as ComparisonInput;
      const books = await Promise.all([openBook(input.root, input.left, signal), openBook(input.root, input.right, signal)]);
      signal.throwIfAborted();
      comparison = new WorkbookComparison(books, input);
    }
    return comparison?.handle(message, css) ?? {};
  };
}
