import { OfficeFile } from './archive.js';
import { GridSheet } from './grid.js';
import type { Cell, GridWindow } from './grid.js';

export function readCsv(source: Uint8Array | string): string {
  const file = new OfficeFile(source);
  try {
    return new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(file.read(0, file.size));
  } finally { file.close(); }
}

// Return the delimiter position. Quoted line breaks belong to the field.
function fieldEnd(text: string, start: number): number {
  if (text[start] === '"') {
    let end = start + 1;
    for (;;) {
      end = text.indexOf('"', end);
      if (end < 0) throw new Error('CSV 字段缺少结束引号');
      ++end;
      if (text[end] !== '"') {
        if (end < text.length && text[end] !== ',' && text[end] !== '\r' && text[end] !== '\n') {
          throw new Error('CSV 字段结束引号后需要逗号或换行');
        }
        return end;
      }
      ++end;
    }
  }
  let end = start;
  while (end < text.length && text[end] !== ',' && text[end] !== '\r' && text[end] !== '\n') {
    if (text[end] === '"') throw new Error('CSV 字段内的引号需要用双引号转义');
    ++end;
  }
  return end;
}

function fieldValue(text: string, start: number, end: number): string {
  return text[start] === '"' ? text.slice(start + 1, end - 1).replaceAll('""', '"') : text.slice(start, end);
}

export class CsvSheet extends GridSheet {
  private readonly starts: number[] = [];

  constructor(private readonly text: string) {
    super();
    let budget = 64 << 10;
    if (text.length <= budget) this.inline = [];
    let start = text.charCodeAt(0) === 0xfeff ? 1 : 0;
    while (start < text.length) {
      if (++this.rowCount > 1048576) throw new Error('CSV 超过表格预览的 1048576 行限制');
      this.starts.push(start);
      let column = 0;
      for (;;) {
        if (++column > 16384) throw new Error('CSV 超过表格预览的 16384 列限制');
        const end = fieldEnd(text, start);
        if (this.inline && end > start) {
          const value = fieldValue(text, start, end);
          if (value) {
            budget -= value.length * 6 + 64;
            if (budget < 0) this.inline = undefined;
            else this.inline.push([this.rowCount, column, value, 0]);
          }
        }
        start = end + 1;
        if (text[end] === ',') continue;
        if (text[end] === '\r' && text[start] === '\n') ++start;
        break;
      }
      this.columnCount = Math.max(this.columnCount, column);
    }
  }

  protected *cells(window: GridWindow): Generator<Cell> {
    const firstRow = window.all ? 1 : Math.max(1, window.firstRow);
    const endRow = window.all ? this.rowCount + 1 : Math.min(window.endRow, this.rowCount + 1);
    for (let row = firstRow; row < endRow; row++) {
      let start = this.starts[row - 1]!;
      for (let column = 1; window.all || column < window.endColumn; column++) {
        const end = fieldEnd(this.text, start);
        if (end > start && (window.all || column >= window.firstColumn)) {
          const value = fieldValue(this.text, start, end);
          if (value) yield [row, column, value, 0];
        }
        if (this.text[end] !== ',') break;
        start = end + 1;
      }
    }
  }
}
