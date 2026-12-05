import { escape } from './render.js';

export interface GridWindow {
  request: number; offset: number; firstRow: number; endRow: number;
  firstColumn: number; endColumn: number; all: boolean; metadata: boolean;
}
export type Cell = [number, number, string, number];
let sourceID = 0;
export abstract class GridSheet {
  readonly source = `office-sheet-${++sourceID}`;
  protected rowCount = 0;
  protected columnCount = 0;
  protected defaultWidth = 64;
  protected defaultHeight = 21;
  protected inline?: Cell[];
  private transfer?: { request: number; offset: number; iterator: Generator<string>; pending: Buffer; used: number; done: boolean };

  protected abstract cells(window: GridWindow): Generator<Cell>;
  protected metadata(): { styles: string[]; rowSizes?: [number, number][]; columnSizes?: [number, number][] } {
    return { styles: [''] };
  }

  private *json(window: GridWindow): Generator<string> {
    yield '{';
    if (window.metadata) {
      const metadata = this.metadata();
      for (const [key, values] of Object.entries(metadata)) {
        yield `"${key}":[`;
        let separator = '';
        for (const value of values) { yield separator+JSON.stringify(value); separator = ','; }
        yield '],';
      }
    }
    yield '"cells":[';
    let separator = '';
    for (const cell of this.cells(window)) { yield separator+JSON.stringify(cell); separator = ','; }
    yield ']}';
  }
  chunk(window: GridWindow): string {
    for (const value of [window.request, window.offset, window.firstRow, window.endRow, window.firstColumn, window.endColumn]) {
      if (!Number.isSafeInteger(value) || value < 0) throw new Error('无效的表格窗口');
    }
    if (!window.offset) this.transfer = { request: window.request, offset: 0, iterator: this.json(window), pending: Buffer.alloc(0), used: 0, done: false };
    const transfer = this.transfer;
    if (!transfer || transfer.request !== window.request || transfer.offset !== window.offset) return '';
    const bytes = Buffer.allocUnsafe(64 << 10);
    let length = 0;
    while (length < bytes.length) {
      if (transfer.used === transfer.pending.length) {
        const next = transfer.iterator.next();
        if (next.done) { transfer.done = true; break; }
        transfer.pending = Buffer.from(next.value); transfer.used = 0;
      }
      const count = Math.min(bytes.length-length, transfer.pending.length-transfer.used);
      transfer.pending.copy(bytes, length, transfer.used, transfer.used+count);
      transfer.used += count; length += count;
    }
    const payload = { source: this.source, request: window.request, offset: window.offset, done: transfer.done, data: bytes.subarray(0, length).toString('base64') };
    transfer.offset += length;
    if (transfer.done) this.transfer = undefined;
    return `<div data-pencode-grid-chunk="${escape(JSON.stringify(payload))}"></div>`;
  }
  render(ref = 'office-grid', reveal?: readonly number[]): string {
    const grid = {
      rows: Math.max(100, this.rowCount), columns: Math.max(26, this.columnCount),
      rowHeight: Math.max(21, this.defaultHeight), columnWidth: this.defaultWidth, reveal,
      ...this.inline ? { ...this.metadata(), cells: this.inline } : { source: this.source, styles: [''], cells: [] },
    };
    return `<div class="sheet-grid" data-ref="${ref}" ${ref === 'office-grid' ? 'data-pencode-highlight-rows data-pencode-highlight-cells data-pencode-autofit-rows' : ''} data-pencode-grid="${escape(JSON.stringify(grid))}"></div>`;
  }
}
