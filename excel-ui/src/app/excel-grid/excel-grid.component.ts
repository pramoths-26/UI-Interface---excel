import { Component, signal, computed, AfterViewChecked, ElementRef, ViewChild, ViewChildren, QueryList, HostListener } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';

interface ColumnFilter {
  columnIndex: number;
  value: string;
}
import * as XLSX from 'xlsx-js-style';
import { saveAs } from 'file-saver';
import ExcelJS from 'exceljs';

interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  fontSize?: number;
  fontFamily?: string;
  color?: string;
  bgColor?: string;
  borderTop?: boolean;
  borderBottom?: boolean;
  borderLeft?: boolean;
  borderRight?: boolean;
}

interface ConditionalRule {
  type: 'greaterThan' | 'lessThan' | 'equals' | 'contains' | 'empty' | 'notEmpty';
  value: string;
  bgColor: string;
  textColor: string;
  columns: number[];
}

interface FindReplaceState {
  open: boolean;
  find: string;
  replace: string;
  matchCase: boolean;
  results: { row: number; col: number }[];
  currentIndex: number;
}

interface Snapshot {
  headers: string[];
  rows: string[][];
  merges: Record<string, MergeInfo>;
  aligns: Record<string, { h?: HAlign; v?: VAlign }>;
}

interface CellEdit {
  row: number;
  col: number;
}

interface MergeInfo {
  rowSpan: number;
  colSpan: number;
  hidden: boolean;
}

type HAlign = 'left' | 'center' | 'right';
type VAlign = 'top' | 'middle' | 'bottom';

@Component({
  selector: 'app-excel-grid',
  standalone: true,
  imports: [CommonModule, FormsModule],
  templateUrl: './excel-grid.component.html',
  styleUrl: './excel-grid.component.scss'
})
export class ExcelGridComponent implements AfterViewChecked {
  @ViewChildren('cellInput') cellInputs!: QueryList<ElementRef<HTMLInputElement>>;
  @ViewChild('sheetTabsContainer') sheetTabsContainer!: ElementRef<HTMLDivElement>;
  headers = signal<string[]>([]);
  rows = signal<string[][]>([]);
  sheetNames = signal<string[]>([]);
  activeSheet = signal<string>('');
  workbook: XLSX.WorkBook | null = null;
  editingCell = signal<CellEdit | null>(null);
  fileName = signal<string>('');
  merges = signal<Record<string, MergeInfo>>({});
  cellAligns = signal<Record<string, { h?: HAlign; v?: VAlign }>>({});
  selectedCells = signal<Set<string>>(new Set());
  selectionStart: { row: number; col: number } | null = null;
  selectionEnd: { row: number; col: number } | null = null;
  isDragging = false;
  undoStack: Snapshot[] = [];
  redoStack: Snapshot[] = [];
  showConfirm = signal<{ type: 'row' | 'column'; index: number } | null>(null);
  axisMenu = signal<{ type: 'row' | 'column'; index: number; x: number; y: number } | null>(null);
  clipboard: { data: string[][]; styles: Record<string, CellStyle>; aligns: Record<string, { h?: HAlign; v?: VAlign }>; merges: Record<string, MergeInfo>; startRow: number; startCol: number; isCut: boolean } | null = null;
  sheetData: Record<string, { headers: string[]; rows: string[][]; merges: Record<string, MergeInfo>; styles?: Record<string, CellStyle>; aligns?: Record<string, { h?: HAlign; v?: VAlign }> }> = {};

  // Column widths & row heights
  columnWidths = signal<Record<number, number>>({});
  rowHeights = signal<Record<number, number>>({});
  resizingCol: { index: number; startX: number; startWidth: number } | null = null;
  resizingRow: { index: number; startY: number; startHeight: number } | null = null;

  onColResizeStart(event: MouseEvent, colIndex: number) {
    event.preventDefault();
    event.stopPropagation();
    const startWidth = this.columnWidths()[colIndex] || 100;
    this.resizingCol = { index: colIndex, startX: event.clientX, startWidth };

    const onMove = (e: MouseEvent) => {
      if (!this.resizingCol) return;
      const diff = e.clientX - this.resizingCol.startX;
      const newWidth = Math.max(30, this.resizingCol.startWidth + diff);
      this.columnWidths.set({ ...this.columnWidths(), [this.resizingCol.index]: newWidth });
    };
    const onUp = () => {
      this.resizingCol = null;
      document.removeEventListener('mousemove', onMove);
      document.removeEventListener('mouseup', onUp);
    };
    document.addEventListener('mousemove', onMove);
    document.addEventListener('mouseup', onUp);
  }

  onRowResizeStart(event: MouseEvent, rowIndex: number) {
    event.preventDefault();
    event.stopPropagation();
    const startHeight = this.rowHeights()[rowIndex] || 32;
    this.resizingRow = { index: rowIndex, startY: event.clientY, startHeight };

    const onMove = (e: MouseEvent) => {
      if (!this.resizingRow) return;
      const diff = e.clientY - this.resizingRow.startY;
      const newHeight = Math.max(20, this.resizingRow.startHeight + diff);
      this.rowHeights.set({ ...this.rowHeights(), [this.resizingRow.index]: newHeight });
    };
    const onUp = () => {
      this.resizingRow = null;
      document.removeEventListener('mousemove', onMove);
      document.removeEventListener('mouseup', onUp);
    };
    document.addEventListener('mousemove', onMove);
    document.addEventListener('mouseup', onUp);
  }

  getColWidth(col: number): string {
    const w = this.columnWidths()[col];
    return w ? `${w}px` : '100px';
  }

  getRowHeight(row: number): string {
    const h = this.rowHeights()[row];
    return h ? `${h}px` : '32px';
  }

  // Cell styles
  cellStyles = signal<Record<string, CellStyle>>({});

  // Conditional formatting
  conditionalRules = signal<ConditionalRule[]>([]);
  showConditionalDialog = signal<boolean>(false);
  condRuleType = signal<ConditionalRule['type']>('greaterThan');
  condRuleValue = signal<string>('');
  condRuleBg = signal<string>('#ffcccc');
  condRuleText = signal<string>('#cc0000');

  // Find & Replace
  findReplace = signal<FindReplaceState>({ open: false, find: '', replace: '', matchCase: false, results: [], currentIndex: -1 });

  // Sort
  sortColumn = signal<number>(-1);
  sortDirection = signal<'asc' | 'desc'>('asc');
  preSortRows: string[][] | null = null;

  // Freeze panes
  frozenRows = signal<number>(0);
  frozenCols = signal<number>(0);

  // Number format
  numberFormats = signal<Record<string, string>>({});

  headerFilterCol = signal<number>(-1);
  headerFilterValue = signal<string>('');
  headerMenuCol = signal<number>(-1);

  searchQuery = signal<string>('');
  columnFilters = signal<ColumnFilter[]>([]);
  filterColumnIndex = signal<number>(-1);
  filterValue = signal<string>('');

  hasData = computed(() => this.headers().length > 0);

  filteredRows = computed(() => {
    let result = this.rows();
    const query = this.searchQuery().toLowerCase().trim();
    const filters = this.columnFilters();

    if (query) {
      result = result.filter(row =>
        row.some(cell => cell.toLowerCase().includes(query))
      );
    }

    for (const f of filters) {
      const val = f.value.toLowerCase().trim();
      if (val) {
        result = result.filter(row =>
          (row[f.columnIndex] ?? '').toLowerCase().includes(val)
        );
      }
    }

    return result;
  });

  filteredSheetNames = computed(() => {
    const query = this.searchQuery().toLowerCase().trim();
    if (!query) return this.sheetNames();
    return this.sheetNames().filter(name => name.toLowerCase().includes(query));
  });

  toggleColumnFilterPopup(colIndex: number) {
    if (this.headerFilterCol() === colIndex) {
      this.headerFilterCol.set(-1);
    } else {
      this.headerFilterCol.set(colIndex);
      const existing = this.columnFilters().find(f => f.columnIndex === colIndex);
      this.headerFilterValue.set(existing?.value || '');
    }
  }

  toggleHeaderMenu(colIndex: number, event: MouseEvent) {
    event.stopPropagation();
    event.preventDefault();
    if (this.headerMenuCol() === colIndex) {
      this.headerMenuCol.set(-1);
    } else {
      this.headerMenuCol.set(colIndex);
      const existing = this.columnFilters().find(f => f.columnIndex === colIndex);
      this.headerFilterValue.set(existing?.value || '');
    }
  }

  closeHeaderMenu() {
    this.headerMenuCol.set(-1);
  }

  sortDescByColumn(colIndex: number) {
    this.saveSnapshot();
    if (!this.preSortRows) {
      this.preSortRows = this.rows().map(r => [...r]);
    }
    this.sortColumn.set(colIndex);
    this.sortDirection.set('desc');
    const allRows = this.rows();
    allRows.sort((a, b) => {
      const aVal = a[colIndex] ?? '';
      const bVal = b[colIndex] ?? '';
      const aNum = parseFloat(aVal);
      const bNum = parseFloat(bVal);
      let cmp: number;
      if (!isNaN(aNum) && !isNaN(bNum)) {
        cmp = aNum - bNum;
      } else {
        cmp = aVal.localeCompare(bVal);
      }
      return -cmp;
    });
    this.rows.set([...allRows]);
  }

  isColumnFiltered(colIndex: number): boolean {
    return this.columnFilters().some(f => f.columnIndex === colIndex);
  }

  resetSort() {
    if (this.preSortRows) {
      this.rows.set(this.preSortRows.map(r => [...r]));
      this.preSortRows = null;
    }
    this.sortColumn.set(-1);
    this.sortDirection.set('asc');
  }

  resetAllFilters() {
    this.columnFilters.set([]);
  }

  applyHeaderFilter(colIndex: number) {
    const val = this.headerFilterValue().trim();
    if (val) {
      const existing = this.columnFilters().filter(f => f.columnIndex !== colIndex);
      this.columnFilters.set([...existing, { columnIndex: colIndex, value: val }]);
    }
    this.headerFilterCol.set(-1);
  }

  clearHeaderFilter(colIndex: number) {
    this.columnFilters.set(this.columnFilters().filter(f => f.columnIndex !== colIndex));
    this.headerFilterCol.set(-1);
  }

  addColumnFilter() {
    const idx = this.filterColumnIndex();
    const val = this.filterValue();
    if (idx < 0 || !val.trim()) return;
    const existing = this.columnFilters().filter(f => f.columnIndex !== idx);
    this.columnFilters.set([...existing, { columnIndex: idx, value: val }]);
    this.filterValue.set('');
    this.filterColumnIndex.set(-1);
  }

  removeColumnFilter(index: number) {
    this.columnFilters.set(this.columnFilters().filter((_, i) => i !== index));
  }

  clearSearch() {
    this.searchQuery.set('');
    this.columnFilters.set([]);
  }

  renamingSheet = signal<string | null>(null);
  renameValue = signal<string>('');

  startRenameSheet(name: string) {
    this.renamingSheet.set(name);
    this.renameValue.set(name);
  }

  confirmRenameSheet() {
    const oldName = this.renamingSheet();
    const newName = this.renameValue().trim();
    if (!oldName || !newName || newName === oldName) {
      this.renamingSheet.set(null);
      return;
    }
    if (this.sheetNames().includes(newName)) {
      this.renamingSheet.set(null);
      return;
    }

    const names = this.sheetNames().map(n => n === oldName ? newName : n);
    this.sheetNames.set(names);

    this.sheetData[newName] = this.sheetData[oldName];
    delete this.sheetData[oldName];

    if (this.workbook) {
      const idx = this.workbook.SheetNames.indexOf(oldName);
      if (idx >= 0) {
        this.workbook.SheetNames[idx] = newName;
        this.workbook.Sheets[newName] = this.workbook.Sheets[oldName];
        delete this.workbook.Sheets[oldName];
      }
    }

    if (this.activeSheet() === oldName) {
      this.activeSheet.set(newName);
    }
    this.renamingSheet.set(null);
  }

  duplicateSheet(name: string) {
    this.saveCurrentSheetData();
    const src = this.sheetData[name];
    if (!src) return;
    let newName = name + ' (Copy)';
    let n = 2;
    while (this.sheetNames().includes(newName)) {
      newName = name + ` (Copy ${n++})`;
    }
    this.sheetData[newName] = {
      headers: [...src.headers],
      rows: src.rows.map(r => [...r]),
      merges: { ...src.merges }
    };
    this.sheetNames.set([...this.sheetNames(), newName]);
    if (this.workbook) {
      const srcWs = this.workbook.Sheets[name];
      if (srcWs) {
        const cloned = JSON.parse(JSON.stringify(srcWs));
        XLSX.utils.book_append_sheet(this.workbook, cloned, newName);
      }
    }
    this.loadSheet(newName);
  }

  deleteSheet(name: string) {
    if (this.sheetNames().length <= 1) return;

    const names = this.sheetNames().filter(n => n !== name);
    this.sheetNames.set(names);
    delete this.sheetData[name];

    if (this.workbook) {
      const idx = this.workbook.SheetNames.indexOf(name);
      if (idx >= 0) {
        this.workbook.SheetNames.splice(idx, 1);
        delete this.workbook.Sheets[name];
      }
    }

    if (this.activeSheet() === name) {
      this.loadSheet(names[0]);
    }
  }

  sheetContextMenu = signal<{ name: string; x: number; y: number } | null>(null);

  openSheetMenu(event: MouseEvent, name: string) {
    event.preventDefault();
    event.stopPropagation();
    this.sheetContextMenu.set({ name, x: event.clientX, y: event.clientY });
  }

  closeSheetMenu() {
    this.sheetContextMenu.set(null);
  }

  scrollSheets(direction: 'left' | 'right') {
    if (!this.sheetTabsContainer) return;
    const el = this.sheetTabsContainer.nativeElement;
    const scrollAmount = 150;
    el.scrollBy({ left: direction === 'left' ? -scrollAmount : scrollAmount, behavior: 'smooth' });
  }

  addSheet() {
    const COLS = 50;
    const ROWS = 500;
    const sheetNum = this.sheetNames().length + 1;
    const name = `Sheet${sheetNum}`;
    this.saveCurrentSheetData();
    this.sheetNames.set([...this.sheetNames(), name]);
    const headers = Array.from({ length: COLS }, (_, i) => this.getColumnLabel(i));
    const emptyRow = Array.from({ length: COLS }, () => '');
    const rows = Array.from({ length: ROWS }, () => [...emptyRow]);
    this.sheetData[name] = { headers, rows, merges: {} };

    // Clear styles/aligns for fresh sheet
    this.cellStyles.set({});
    this.cellAligns.set({});
    this.headers.set(headers);
    this.rows.set(rows);
    this.merges.set({});
    this.activeSheet.set(name);

    if (!this.workbook) {
      this.workbook = XLSX.utils.book_new();
    }
    const aoa = Array.from({ length: ROWS + 1 }, () => Array.from({ length: COLS }, () => ''));
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    XLSX.utils.book_append_sheet(this.workbook, ws, name);
  }

  getColumnLabel(index: number): string {
    let label = '';
    let i = index;
    while (i >= 0) {
      label = String.fromCharCode(65 + (i % 26)) + label;
      i = Math.floor(i / 26) - 1;
    }
    return label;
  }

  @HostListener('window:keydown', ['$event'])
  onKeyDown(event: KeyboardEvent) {
    const target = event.target as HTMLElement;
    const inInput = target.tagName === 'INPUT' || target.tagName === 'SELECT' || target.tagName === 'TEXTAREA';
    if (inInput && !target.classList.contains('cell-input')) return;

    const ctrl = event.ctrlKey || event.metaKey;

    if (this.editingCell()) {
      if (event.key === 'Tab') {
        event.preventDefault();
        const cell = this.editingCell()!;
        this.commitEdit();
        const nextCol = Math.min(cell.col + 1, this.headers().length - 1);
        this.selectCell(cell.row + 1, nextCol, new MouseEvent('click'));
        this.startEdit(cell.row, nextCol);
        return;
      }
      if (event.key === 'Enter') {
        event.preventDefault();
        const cell = this.editingCell()!;
        this.commitEdit();
        const nextRow = Math.min(cell.row + 1, this.rows().length - 1);
        this.selectCell(nextRow + 1, cell.col, new MouseEvent('click'));
        this.startEdit(nextRow, cell.col);
        return;
      }
      if (event.key === 'Escape') {
        this.stopEdit();
        return;
      }
      return;
    }

    // Arrow key navigation + Shift+Arrow range select
    if (['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Tab'].includes(event.key)) {
      event.preventDefault();
      let r = this.activeRow;
      let c = this.activeCol;
      if (r < 0) return;
      if (event.key === 'ArrowUp') r = Math.max(1, r - 1);
      if (event.key === 'ArrowDown') r = Math.min(this.rows().length, r + 1);
      if (event.key === 'ArrowLeft') c = Math.max(0, c - 1);
      if (event.key === 'ArrowRight' || event.key === 'Tab') c = Math.min(this.headers().length - 1, c + 1);

      if (event.shiftKey && event.key !== 'Tab') {
        if (!this.selectionStart) this.selectionStart = { row: this.activeRow, col: this.activeCol };
        this.selectionEnd = { row: r, col: c };
        this.selectedCells.set(this.buildRange(this.selectionStart, this.selectionEnd));
      } else {
        this.selectionStart = { row: r, col: c };
        this.selectionEnd = null;
        this.selectedCells.set(new Set([`${r},${c}`]));
      }
      return;
    }

    // Enter = start editing current cell
    if (event.key === 'Enter') {
      event.preventDefault();
      const r = this.activeRow;
      const c = this.activeCol;
      if (r > 0) this.startEdit(r - 1, c);
      return;
    }

    // Typing starts edit immediately
    if (event.key.length === 1 && !ctrl && !event.altKey) {
      const r = this.activeRow;
      const c = this.activeCol;
      if (r > 0) {
        this.saveSnapshot();
        this.rows()[r - 1][c] = '';
        this.rows.set([...this.rows()]);
        this.startEdit(r - 1, c);
      }
      return;
    }

    if (ctrl && event.key === 'z' && !event.shiftKey) {
      event.preventDefault();
      this.undo();
    }
    if (ctrl && (event.key === 'y' || (event.key === 'z' && event.shiftKey))) {
      event.preventDefault();
      this.redo();
    }
    if (ctrl && event.key === 'a') {
      event.preventDefault();
      this.selectAll();
      return;
    }
    if (ctrl && event.key === 'c') {
      event.preventDefault();
      this.copy();
    }
    if (ctrl && event.key === 'x') {
      event.preventDefault();
      this.cut();
    }
    if (ctrl && event.key === 'v') {
      event.preventDefault();
      this.paste();
    }
    if (ctrl && event.key === 'b') {
      event.preventDefault();
      this.toggleBold();
    }
    if (ctrl && event.key === 'i') {
      event.preventDefault();
      this.toggleItalic();
    }
    if (ctrl && (event.key === 'f' || event.key === 'h')) {
      event.preventDefault();
      this.openFindReplace();
    }
    if (event.key === 'Delete' || event.key === 'Backspace') {
      event.preventDefault();
      this.clearSelected();
    }
  }

  private saveSnapshot() {
    this.undoStack.push({
      headers: [...this.headers()],
      rows: this.rows().map(r => [...r]),
      merges: { ...this.merges() },
      aligns: { ...this.cellAligns() }
    });
    if (this.undoStack.length > 50) this.undoStack.shift();
    this.redoStack = [];
  }

  undo() {
    const snap = this.undoStack.pop();
    if (!snap) return;
    this.redoStack.push({
      headers: [...this.headers()],
      rows: this.rows().map(r => [...r]),
      merges: { ...this.merges() },
      aligns: { ...this.cellAligns() }
    });
    this.headers.set(snap.headers);
    this.rows.set(snap.rows);
    this.merges.set(snap.merges);
    this.cellAligns.set(snap.aligns);
  }

  redo() {
    const snap = this.redoStack.pop();
    if (!snap) return;
    this.undoStack.push({
      headers: [...this.headers()],
      rows: this.rows().map(r => [...r]),
      merges: { ...this.merges() },
      aligns: { ...this.cellAligns() }
    });
    this.headers.set(snap.headers);
    this.rows.set(snap.rows);
    this.merges.set(snap.merges);
    this.cellAligns.set(snap.aligns);
  }

  ngAfterViewChecked() {
    if (this.editingCell() && this.cellInputs.length) {
      this.cellInputs.first.nativeElement.focus();
    }
  }

  async onFileUpload(event: Event) {
    const input = event.target as HTMLInputElement;
    if (!input.files?.length) return;

    const file = input.files[0];
    this.fileName.set(file.name);
    this.fileHandle = null;

    const buffer = await file.arrayBuffer();
    this.loadWorkbook(new Uint8Array(buffer));
    input.value = '';
  }

  private loadWorkbook(data: Uint8Array) {
    this.originalFileData = new Uint8Array(data);
    this.workbook = XLSX.read(data, { type: 'array', cellStyles: true, cellDates: true });
    this.sheetNames.set(this.workbook.SheetNames);
    this.sheetData = {};
    this.cacheAllSheets();
    this.loadSheet(this.workbook.SheetNames[0]);
  }

  private cacheAllSheets() {
    if (!this.workbook) return;
    for (const name of this.workbook.SheetNames) {
      const sheet = this.workbook.Sheets[name];
      const json: string[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false });
      if (json.length > 0) {
        const colCount = Math.max(...json.map(r => r.length));
        const headers = Array.from({ length: colCount }, (_, i) => this.getColumnLabel(i));
        const rows = json.map(row => {
          const r = row.map(String);
          while (r.length < colCount) r.push('');
          return r;
        });
        const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1');
        const mergeMap = this.buildMergeMap(sheet, range);
        this.sheetData[name] = { headers, rows, merges: mergeMap };
      } else {
        this.sheetData[name] = { headers: [], rows: [], merges: {} };
      }
    }
  }

  private saveCurrentSheetData() {
    const current = this.activeSheet();
    if (current) {
      this.sheetData[current] = {
        headers: [...this.headers()],
        rows: this.rows().map(r => [...r]),
        merges: { ...this.merges() },
        styles: { ...this.cellStyles() },
        aligns: { ...this.cellAligns() }
      };
    }
  }

  loadSheet(name: string) {
    if (!this.workbook) return;
    this.saveCurrentSheetData();
    this.activeSheet.set(name);

    if (this.sheetData[name]) {
      const cached = this.sheetData[name];
      this.headers.set(cached.headers);
      this.rows.set(cached.rows);
      this.merges.set(cached.merges);
      this.cellStyles.set(cached.styles || {});
      this.cellAligns.set(cached.aligns || {});
    } else {
      const sheet = this.workbook.Sheets[name];
      const json: string[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false });
      if (json.length > 0) {
        const colCount = Math.max(...json.map(r => r.length));
        this.headers.set(Array.from({ length: colCount }, (_, i) => this.getColumnLabel(i)));
        this.rows.set(json.map(row => {
          const r = row.map(String);
          while (r.length < colCount) r.push('');
          return r;
        }));
      }
      this.extractMerges(sheet);
      this.sheetData[name] = {
        headers: [...this.headers()],
        rows: this.rows().map(r => [...r]),
        merges: { ...this.merges() }
      };
    }
    const ws = this.workbook.Sheets[name];
    if (ws) {
      this.extractCellStyles(ws);
    } else {
      this.cellStyles.set({});
      this.cellAligns.set({});
    }
  }

  private buildMergeMap(sheet: XLSX.WorkSheet, range: XLSX.Range): Record<string, MergeInfo> {
    const mergeMap: Record<string, MergeInfo> = {};
    const offsetR = range.s.r;
    const offsetC = range.s.c;
    for (const merge of sheet['!merges'] || []) {
      const sr = merge.s.r - offsetR + 1;
      const sc = merge.s.c - offsetC;
      const er = merge.e.r - offsetR + 1;
      const ec = merge.e.c - offsetC;
      if (sr < 1 || sc < 0) continue;
      const rowSpan = er - sr + 1;
      const colSpan = ec - sc + 1;
      mergeMap[`${sr},${sc}`] = { rowSpan, colSpan, hidden: false };
      for (let r = sr; r <= er; r++) {
        for (let c = sc; c <= ec; c++) {
          if (r === sr && c === sc) continue;
          mergeMap[`${r},${c}`] = { rowSpan: 0, colSpan: 0, hidden: true };
        }
      }
    }
    return mergeMap;
  }

  private extractMerges(sheet: XLSX.WorkSheet) {
    const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1');
    this.merges.set(this.buildMergeMap(sheet, range));
  }

  private extractAlignments(sheet: XLSX.WorkSheet) {
    const aligns: Record<string, { h?: HAlign; v?: VAlign }> = {};
    const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1');

    for (let r = range.s.r; r <= range.e.r; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = sheet[addr];
        if (!cell?.s) continue;

        const s = cell.s as any;
        const entry: { h?: HAlign; v?: VAlign } = {};

        if (s.alignment?.horizontal) {
          const h = s.alignment.horizontal;
          if (h === 'left' || h === 'center' || h === 'right') entry.h = h;
        }
        if (s.alignment?.vertical) {
          const v = s.alignment.vertical;
          if (v === 'top' || v === 'center' || v === 'bottom') {
            entry.v = v === 'center' ? 'middle' : v;
          }
        }

        if (entry.h || entry.v) {
          aligns[`${r},${c}`] = entry;
        }
      }
    }
    this.cellAligns.set(aligns);
  }

  private extractCellStyles(sheet: XLSX.WorkSheet) {
    const styles: Record<string, CellStyle> = {};
    const aligns: Record<string, { h?: HAlign; v?: VAlign }> = {};
    const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1');
    const offsetR = range.s.r;
    const offsetC = range.s.c;

    const wbStyles = this.workbook && (this.workbook as any).Styles;
    const fonts: any[] = wbStyles?.Fonts || [];
    const fills: any[] = wbStyles?.Fills || [];
    const cellXfs: any[] = wbStyles?.CellXf || [];
    const borders: any[] = wbStyles?.Borders || [];

    // Build fillId lookup: fgColor.rgb → fillId
    const fillRgbToId: Record<string, number> = {};
    fills.forEach((f: any, idx: number) => {
      if (f.fgColor?.rgb) {
        fillRgbToId[f.fgColor.rgb.toUpperCase()] = idx;
      }
    });

    // Build fillId → CellXf entries lookup
    const fillIdToXfs: Record<number, any[]> = {};
    cellXfs.forEach((xf: any) => {
      const fid = Number(xf.fillId || 0);
      if (!fillIdToXfs[fid]) fillIdToXfs[fid] = [];
      fillIdToXfs[fid].push(xf);
    });

    for (let r = range.s.r; r <= range.e.r; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = sheet[addr];
        if (!cell?.s) continue;

        const s = cell.s as any;
        const style: CellStyle = {};
        let hasStyle = false;

        // Extract fill color from cell.s (this is what xlsx-js-style provides)
        let fillColor: string | null = null;
        if (s.patternType === 'solid' && s.fgColor?.rgb) {
          fillColor = '#' + s.fgColor.rgb;
          style.bgColor = fillColor;
          hasStyle = true;
        }

        // Look up font/alignment/border via wb.Styles
        if (s.fgColor?.rgb && wbStyles) {
          const fillId = fillRgbToId[s.fgColor.rgb.toUpperCase()];
          if (fillId !== undefined) {
            const xfEntries = fillIdToXfs[fillId] || [];
            // Use first matching XF entry (best guess without raw style index)
            const xf = xfEntries[0];
            if (xf) {
              const fontId = Number(xf.fontId || 0);
              const font = fonts[fontId];
              if (font) {
                if (font.bold) { style.bold = true; hasStyle = true; }
                if (font.italic) { style.italic = true; hasStyle = true; }
                if (font.sz && font.sz !== 11) { style.fontSize = font.sz; hasStyle = true; }
                if (font.name && font.name !== 'Calibri') { style.fontFamily = font.name; hasStyle = true; }
                if (font.color?.rgb) {
                  const fc = '#' + (font.color.rgb.length === 8 ? font.color.rgb.substring(2) : font.color.rgb);
                  if (fc.toLowerCase() !== '#000000') {
                    style.color = fc;
                    hasStyle = true;
                  }
                }
              }

              // Alignment
              if (xf.alignment) {
                const entry: { h?: HAlign; v?: VAlign } = {};
                const h = xf.alignment.horizontal;
                const v = xf.alignment.vertical;
                if (h === 'left' || h === 'center' || h === 'right') entry.h = h;
                if (v === 'top' || v === 'center' || v === 'bottom') {
                  entry.v = v === 'center' ? 'middle' : v as VAlign;
                }
                if (entry.h || entry.v) {
                  aligns[`${r - offsetR + 1},${c - offsetC}`] = entry;
                }
              }

              // Borders
              const borderId = Number(xf.borderId || 0);
              if (borderId > 0 && borders[borderId]) {
                const b = borders[borderId];
                if (b.top || b.left || b.right || b.bottom) {
                  style.borderTop = true;
                  style.borderBottom = true;
                  style.borderLeft = true;
                  style.borderRight = true;
                  hasStyle = true;
                }
              }
            }
          }
        }

        // Also handle cells with no fill but with style (fillId=0)
        if (!s.fgColor?.rgb && s.patternType === 'none' && wbStyles) {
          const xfEntries = fillIdToXfs[0] || [];
          // For no-fill cells, skip - default font applies
        }

        if (hasStyle) {
          styles[`${r - offsetR + 1},${c - offsetC}`] = style;
        }
      }
    }
    this.cellStyles.set(styles);
    this.cellAligns.set(aligns);
  }

  private extractColor(colorObj: any): string | null {
    if (!colorObj) return null;

    // Direct RGB value (most common in xlsx-js-style)
    if (colorObj.rgb) {
      const rgb = String(colorObj.rgb);
      // ARGB format (8 chars) - strip alpha
      if (rgb.length === 8) return '#' + rgb.substring(2);
      // RGB format (6 chars)
      if (rgb.length === 6) return '#' + rgb;
      return null;
    }

    // Theme-based colors
    if (colorObj.theme !== undefined) {
      const themeColors = [
        '#000000', '#FFFFFF', '#44546A', '#4472C4',
        '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5',
        '#70AD47', '#264478', '#698ED0', '#F1975A',
        '#B7B7B7', '#FFCD33', '#7BAFE2', '#8CC168'
      ];
      const idx = Number(colorObj.theme);
      let base = themeColors[idx] || null;
      if (base && colorObj.tint != null && colorObj.tint !== 0) {
        base = this.applyTint(base, colorObj.tint);
      }
      return base;
    }

    // Indexed colors (legacy xls format)
    if (colorObj.indexed !== undefined) {
      const indexedColors = [
        '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00',
        '#FF00FF', '#00FFFF', '#000000', '#FFFFFF', '#FF0000', '#00FF00',
        '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF', '#800000', '#008000',
        '#000080', '#808000', '#800080', '#008080', '#C0C0C0', '#808080',
        '#9999FF', '#993366', '#FFFFCC', '#CCFFFF', '#660066', '#FF8080',
        '#0066CC', '#CCCCFF', '#000080', '#FF00FF', '#FFFF00', '#00FFFF',
        '#800080', '#800000', '#008080', '#0000FF', '#00CCFF', '#CCFFFF',
        '#CCFFCC', '#FFFF99', '#99CCFF', '#FF99CC', '#CC99FF', '#FFCC99',
        '#3366FF', '#33CCCC', '#99CC00', '#FFCC00', '#FF9900', '#FF6600',
        '#666699', '#969696', '#003366', '#339966', '#003300', '#333300',
        '#993300', '#993366', '#333399', '#333333'
      ];
      const idx = Number(colorObj.indexed);
      return indexedColors[idx] || null;
    }

    return null;
  }

  private applyTint(hex: string, tint: number): string {
    const r = parseInt(hex.slice(1, 3), 16);
    const g = parseInt(hex.slice(3, 5), 16);
    const b = parseInt(hex.slice(5, 7), 16);
    const apply = (ch: number) => {
      if (tint < 0) return Math.round(ch * (1 + tint));
      return Math.round(ch + (255 - ch) * tint);
    };
    const clamp = (v: number) => Math.max(0, Math.min(255, v));
    const toHex = (v: number) => clamp(v).toString(16).padStart(2, '0');
    return '#' + toHex(apply(r)) + toHex(apply(g)) + toHex(apply(b));
  }

  // Selection
  selectCell(row: number, col: number, event: MouseEvent) {
    if (event.shiftKey && this.selectionStart) {
      this.selectionEnd = { row, col };
      this.selectedCells.set(this.buildRange(this.selectionStart, this.selectionEnd));
    } else {
      this.selectionStart = { row, col };
      this.selectionEnd = null;
      this.selectedCells.set(new Set([`${row},${col}`]));
    }
  }

  onCellMouseDown(row: number, col: number, event: MouseEvent) {
    if (event.button !== 0) return;
    this.isDragging = true;
    this.selectionStart = { row, col };
    this.selectionEnd = null;
    if (!event.shiftKey) {
      this.selectedCells.set(new Set([`${row},${col}`]));
    }
  }

  onCellMouseEnter(row: number, col: number) {
    if (!this.isDragging || !this.selectionStart) return;
    this.selectionEnd = { row, col };
    this.selectedCells.set(this.buildRange(this.selectionStart, this.selectionEnd));
  }

  @HostListener('window:mouseup')
  onMouseUp() {
    this.isDragging = false;
  }

  @HostListener('document:click')
  onDocClick() {
    if (this.headerMenuCol() >= 0) this.headerMenuCol.set(-1);
  }

  private buildRange(start: { row: number; col: number }, end: { row: number; col: number }): Set<string> {
    const minR = Math.min(start.row, end.row);
    const maxR = Math.max(start.row, end.row);
    const minC = Math.min(start.col, end.col);
    const maxC = Math.max(start.col, end.col);
    const cells = new Set<string>();
    for (let r = minR; r <= maxR; r++) {
      for (let c = minC; c <= maxC; c++) {
        cells.add(`${r},${c}`);
      }
    }
    return cells;
  }

  isCellSelected(row: number, col: number): boolean {
    return this.selectedCells().has(`${row},${col}`);
  }

  // Merge & Center
  getMerge(row: number, col: number): MergeInfo | null {
    return this.merges()[`${row},${col}`] || null;
  }

  mergeAndCenter() {
    const cells = Array.from(this.selectedCells()).map(k => k.split(',').map(Number));
    if (cells.length < 2) return;
    this.saveSnapshot();

    const rows = cells.map(c => c[0]);
    const cols = cells.map(c => c[1]);
    const minR = Math.min(...rows), maxR = Math.max(...rows);
    const minC = Math.min(...cols), maxC = Math.max(...cols);
    const key = `${minR},${minC}`;
    const currentMerges = { ...this.merges() };

    if (currentMerges[key] && !currentMerges[key].hidden) {
      const m = currentMerges[key];
      for (let r = minR; r < minR + m.rowSpan; r++) {
        for (let c = minC; c < minC + m.colSpan; c++) {
          delete currentMerges[`${r},${c}`];
        }
      }
    } else {
      currentMerges[key] = { rowSpan: maxR - minR + 1, colSpan: maxC - minC + 1, hidden: false };
      for (let r = minR; r <= maxR; r++) {
        for (let c = minC; c <= maxC; c++) {
          if (r === minR && c === minC) continue;
          currentMerges[`${r},${c}`] = { rowSpan: 0, colSpan: 0, hidden: true };
        }
      }
      this.setAlignment('center');
      this.setVAlignment('middle');
    }
    this.merges.set(currentMerges);
  }

  // Alignment
  getCellStyle(row: number, col: number): Record<string, string> {
    const a = this.cellAligns()[`${row},${col}`];
    if (!a) return {};
    const style: Record<string, string> = {};
    if (a.h) style['text-align'] = a.h;
    if (a.v) style['vertical-align'] = a.v;
    return style;
  }

  setAlignment(h: HAlign) {
    this.saveSnapshot();
    const aligns = { ...this.cellAligns() };
    for (const key of this.selectedCells()) {
      aligns[key] = { ...(aligns[key] || {}), h };
    }
    this.cellAligns.set(aligns);
  }

  setVAlignment(v: VAlign) {
    this.saveSnapshot();
    const aligns = { ...this.cellAligns() };
    for (const key of this.selectedCells()) {
      aligns[key] = { ...(aligns[key] || {}), v };
    }
    this.cellAligns.set(aligns);
  }

  selectAndEdit(row: number, col: number, event: MouseEvent) {
    this.selectCell(row + 1, col, event);
    this.startEdit(row, col);
  }

  startEdit(row: number, col: number) {
    this.editingCell.set({ row, col });
  }

  isEditing(row: number, col: number): boolean {
    const cell = this.editingCell();
    return cell?.row === row && cell?.col === col;
  }

  get activeRow(): number {
    const sel = Array.from(this.selectedCells());
    if (!sel.length) return -1;
    return Number(sel[sel.length - 1].split(',')[0]);
  }

  get activeCol(): number {
    const sel = Array.from(this.selectedCells());
    if (!sel.length) return -1;
    return Number(sel[sel.length - 1].split(',')[1]);
  }

  updateCell(row: number, col: number, value: string) {
    this.saveSnapshot();
    const current = this.rows();
    current[row][col] = value;
    this.rows.set([...current]);
  }

  commitEdit() {
    if (this.editingCell() && this.cellInputs.length) {
      const val = this.cellInputs.first.nativeElement.value;
      const cell = this.editingCell()!;
      this.updateCell(cell.row, cell.col, val);
    }
    this.editingCell.set(null);
  }

  stopEdit() {
    this.editingCell.set(null);
  }

  // Clipboard
  private getSelectionBounds() {
    const cells = Array.from(this.selectedCells()).map(k => k.split(',').map(Number));
    if (!cells.length) return null;
    const rows = cells.map(c => c[0]);
    const cols = cells.map(c => c[1]);
    return {
      minR: Math.min(...rows), maxR: Math.max(...rows),
      minC: Math.min(...cols), maxC: Math.max(...cols)
    };
  }

  copy() {
    const bounds = this.getSelectionBounds();
    if (!bounds) return;
    const data: string[][] = [];
    const styles: Record<string, CellStyle> = {};
    const aligns: Record<string, { h?: HAlign; v?: VAlign }> = {};
    const merges: Record<string, MergeInfo> = {};
    const allRows = this.rows();
    const srcStyles = this.cellStyles();
    const srcAligns = this.cellAligns();
    const srcMerges = this.merges();
    for (let r = bounds.minR; r <= bounds.maxR; r++) {
      const row: string[] = [];
      for (let c = bounds.minC; c <= bounds.maxC; c++) {
        row.push(allRows[r - 1]?.[c] ?? '');
        const localKey = `${r - bounds.minR},${c - bounds.minC}`;
        const srcKey = `${r},${c}`;
        if (srcStyles[srcKey]) styles[localKey] = { ...srcStyles[srcKey] };
        if (srcAligns[srcKey]) aligns[localKey] = { ...srcAligns[srcKey] };
        if (srcMerges[srcKey]) merges[localKey] = { ...srcMerges[srcKey] };
      }
      data.push(row);
    }
    this.clipboard = { data, styles, aligns, merges, startRow: bounds.minR, startCol: bounds.minC, isCut: false };
    const tsv = data.map(row => row.join('\t')).join('\n');
    navigator.clipboard.writeText(tsv).catch(() => {});
  }

  cut() {
    const bounds = this.getSelectionBounds();
    if (!bounds) return;
    this.saveSnapshot();
    const data: string[][] = [];
    const styles: Record<string, CellStyle> = {};
    const aligns: Record<string, { h?: HAlign; v?: VAlign }> = {};
    const merges: Record<string, MergeInfo> = {};
    const allRows = this.rows();
    const srcStyles = { ...this.cellStyles() };
    const srcAligns = { ...this.cellAligns() };
    const srcMerges = { ...this.merges() };
    for (let r = bounds.minR; r <= bounds.maxR; r++) {
      const row: string[] = [];
      for (let c = bounds.minC; c <= bounds.maxC; c++) {
        row.push(allRows[r - 1]?.[c] ?? '');
        if (allRows[r - 1]) allRows[r - 1][c] = '';
        const localKey = `${r - bounds.minR},${c - bounds.minC}`;
        const srcKey = `${r},${c}`;
        if (srcStyles[srcKey]) { styles[localKey] = { ...srcStyles[srcKey] }; delete srcStyles[srcKey]; }
        if (srcAligns[srcKey]) { aligns[localKey] = { ...srcAligns[srcKey] }; delete srcAligns[srcKey]; }
        if (srcMerges[srcKey]) { merges[localKey] = { ...srcMerges[srcKey] }; delete srcMerges[srcKey]; }
      }
      data.push(row);
    }
    this.rows.set([...allRows]);
    this.cellStyles.set(srcStyles);
    this.cellAligns.set(srcAligns);
    this.merges.set(srcMerges);
    this.clipboard = { data, styles, aligns, merges, startRow: bounds.minR, startCol: bounds.minC, isCut: true };
    const tsv = data.map(row => row.join('\t')).join('\n');
    navigator.clipboard.writeText(tsv).catch(() => {});
  }

  paste() {
    const bounds = this.getSelectionBounds();
    const targetR = bounds ? bounds.minR : 1;
    const targetC = bounds ? bounds.minC : 0;

    if (this.clipboard) {
      this.pasteInternal(targetR, targetC);
    } else {
      navigator.clipboard.readText().then(text => {
        if (text && text.trim()) {
          const data = text.split('\n').map(line => line.split('\t'));
          this.saveSnapshot();
          const allRows = this.rows();
          for (let r = 0; r < data.length; r++) {
            const rowIdx = targetR - 1 + r;
            if (rowIdx >= allRows.length) break;
            for (let c = 0; c < data[r].length; c++) {
              const colIdx = targetC + c;
              if (colIdx >= this.headers().length) break;
              allRows[rowIdx][colIdx] = data[r][c];
            }
          }
          this.rows.set([...allRows]);
        }
      }).catch(() => {});
    }
  }

  private pasteInternal(targetR: number, targetC: number) {
    if (!this.clipboard) return;
    this.saveSnapshot();
    const allRows = this.rows();
    const styles = { ...this.cellStyles() };
    const aligns = { ...this.cellAligns() };
    const currentMerges = { ...this.merges() };
    for (let r = 0; r < this.clipboard.data.length; r++) {
      const rowIdx = targetR - 1 + r;
      if (rowIdx >= allRows.length) break;
      for (let c = 0; c < this.clipboard.data[r].length; c++) {
        const colIdx = targetC + c;
        if (colIdx >= this.headers().length) break;
        allRows[rowIdx][colIdx] = this.clipboard.data[r][c];
        const localKey = `${r},${c}`;
        const destKey = `${rowIdx + 1},${colIdx}`;
        if (this.clipboard.styles[localKey]) {
          styles[destKey] = { ...this.clipboard.styles[localKey] };
        }
        if (this.clipboard.aligns[localKey]) {
          aligns[destKey] = { ...this.clipboard.aligns[localKey] };
        }
        if (this.clipboard.merges[localKey]) {
          currentMerges[destKey] = { ...this.clipboard.merges[localKey] };
        }
      }
    }
    this.rows.set([...allRows]);
    this.cellStyles.set(styles);
    this.cellAligns.set(aligns);
    this.merges.set(currentMerges);
    if (this.clipboard.isCut) this.clipboard = null;
  }

  clearSelected() {
    const bounds = this.getSelectionBounds();
    if (!bounds) return;
    this.saveSnapshot();
    const allRows = this.rows();
    for (let r = bounds.minR; r <= bounds.maxR; r++) {
      for (let c = bounds.minC; c <= bounds.maxC; c++) {
        if (allRows[r - 1]) allRows[r - 1][c] = '';
      }
    }
    this.rows.set([...allRows]);
  }

  // Axis context menu
  openAxisMenu(event: MouseEvent, type: 'row' | 'column', index: number) {
    event.preventDefault();
    event.stopPropagation();
    this.axisMenu.set({ type, index, x: event.clientX, y: event.clientY });
  }

  closeAxisMenu() {
    this.axisMenu.set(null);
  }

  insertRowAt(index: number) {
    this.saveSnapshot();
    const current = this.rows();
    const newRow = new Array(this.headers().length).fill('');
    current.splice(index, 0, newRow);
    this.rows.set([...current]);

    // Shift styles/aligns/merges down for rows > index
    const insertedRow = index + 1;
    this.cellStyles.set(this.shiftRowKeys(this.cellStyles(), insertedRow, 1));
    this.cellAligns.set(this.shiftRowKeys(this.cellAligns(), insertedRow, 1));
    this.merges.set(this.shiftRowKeys(this.merges(), insertedRow, 1));
    this.closeAxisMenu();
  }

  insertColumnAt(index: number) {
    this.saveSnapshot();
    const hdrs = this.headers();
    hdrs.splice(index, 0, `Column`);
    this.headers.set([...hdrs]);
    const current = this.rows();
    current.forEach(row => row.splice(index, 0, ''));
    this.rows.set([...current]);

    // Shift styles/aligns/merges right for cols >= index
    this.cellStyles.set(this.shiftColKeys(this.cellStyles(), index, 1));
    this.cellAligns.set(this.shiftColKeys(this.cellAligns(), index, 1));
    this.merges.set(this.shiftColKeys(this.merges(), index, 1));
    this.closeAxisMenu();
  }

  private shiftRowKeys<T>(map: Record<string, T>, fromRow: number, delta: number): Record<string, T> {
    const result: Record<string, T> = {};
    for (const key of Object.keys(map)) {
      const [r, c] = key.split(',').map(Number);
      if (r >= fromRow) {
        result[`${r + delta},${c}`] = map[key];
      } else {
        result[key] = map[key];
      }
    }
    return result;
  }

  private shiftColKeys<T>(map: Record<string, T>, fromCol: number, delta: number): Record<string, T> {
    const result: Record<string, T> = {};
    for (const key of Object.keys(map)) {
      const [r, c] = key.split(',').map(Number);
      if (c >= fromCol) {
        result[`${r},${c + delta}`] = map[key];
      } else {
        result[key] = map[key];
      }
    }
    return result;
  }

  private removeAndShiftRowKeys<T>(map: Record<string, T>, deletedRow: number): Record<string, T> {
    const result: Record<string, T> = {};
    for (const key of Object.keys(map)) {
      const [r, c] = key.split(',').map(Number);
      if (r === deletedRow) continue;
      if (r > deletedRow) {
        result[`${r - 1},${c}`] = map[key];
      } else {
        result[key] = map[key];
      }
    }
    return result;
  }

  private removeAndShiftColKeys<T>(map: Record<string, T>, deletedCol: number): Record<string, T> {
    const result: Record<string, T> = {};
    for (const key of Object.keys(map)) {
      const [r, c] = key.split(',').map(Number);
      if (c === deletedCol) continue;
      if (c > deletedCol) {
        result[`${r},${c - 1}`] = map[key];
      } else {
        result[key] = map[key];
      }
    }
    return result;
  }

  selectEntireRow(index: number) {
    const cells = new Set<string>();
    const row = index + 1;
    for (let c = 0; c < this.headers().length; c++) {
      cells.add(`${row},${c}`);
    }
    this.selectedCells.set(cells);
    this.closeAxisMenu();
  }

  selectEntireColumn(index: number) {
    const cells = new Set<string>();
    for (let r = 1; r <= this.rows().length; r++) {
      cells.add(`${r},${index}`);
    }
    this.selectedCells.set(cells);
    this.closeAxisMenu();
  }

  selectAll() {
    const cells = new Set<string>();
    for (let r = 1; r <= this.rows().length; r++) {
      for (let c = 0; c < this.headers().length; c++) {
        cells.add(`${r},${c}`);
      }
    }
    this.selectedCells.set(cells);
    this.closeAxisMenu();
  }

  addRow() {
    this.saveSnapshot();
    const current = this.rows();
    const newRow = new Array(this.headers().length).fill('');
    this.rows.set([...current, newRow]);
  }

  confirmDelete(type: 'row' | 'column', index: number) {
    this.showConfirm.set({ type, index });
  }

  cancelDelete() {
    this.showConfirm.set(null);
  }

  executeDelete() {
    const confirm = this.showConfirm();
    if (!confirm) return;
    this.saveSnapshot();
    if (confirm.type === 'row') {
      const deletedRow = confirm.index + 1;
      const current = this.rows();
      current.splice(confirm.index, 1);
      this.rows.set([...current]);
      this.cellStyles.set(this.removeAndShiftRowKeys(this.cellStyles(), deletedRow));
      this.cellAligns.set(this.removeAndShiftRowKeys(this.cellAligns(), deletedRow));
      this.merges.set(this.removeAndShiftRowKeys(this.merges(), deletedRow));
    } else {
      const hdrs = this.headers();
      hdrs.splice(confirm.index, 1);
      this.headers.set([...hdrs]);
      const current = this.rows();
      current.forEach(row => row.splice(confirm.index, 1));
      this.rows.set([...current]);
      this.cellStyles.set(this.removeAndShiftColKeys(this.cellStyles(), confirm.index));
      this.cellAligns.set(this.removeAndShiftColKeys(this.cellAligns(), confirm.index));
      this.merges.set(this.removeAndShiftColKeys(this.merges(), confirm.index));
    }
    this.showConfirm.set(null);
  }

  addColumn() {
    this.saveSnapshot();
    const colName = `Column ${this.headers().length + 1}`;
    this.headers.set([...this.headers(), colName]);
    const current = this.rows();
    current.forEach(row => row.push(''));
    this.rows.set([...current]);
  }

  updateHeader(index: number, value: string) {
    const hdrs = this.headers();
    hdrs[index] = value;
    this.headers.set([...hdrs]);
  }

  fileHandle: any = null;
  private originalFileData: Uint8Array | null = null;

  async save() {
    this.saveCurrentSheetData();
    const buf = await this.buildExcelBuffer();

    if (this.fileHandle) {
      const writable = await this.fileHandle.createWritable();
      await writable.write(new Blob([buf], { type: 'application/octet-stream' }));
      await writable.close();
    } else {
      try {
        const handle = await (window as any).showSaveFilePicker({
          suggestedName: this.fileName() || 'export.xlsx',
          types: [{ description: 'Excel', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] } }]
        });
        const writable = await handle.createWritable();
        await writable.write(new Blob([buf], { type: 'application/octet-stream' }));
        await writable.close();
        this.fileHandle = handle;
      } catch {
        // User cancelled picker
      }
    }
  }

  private buildWorkbook(): XLSX.WorkBook {
    if (!this.originalFileData) {
      const wb = XLSX.utils.book_new();
      const ws = XLSX.utils.aoa_to_sheet([['']]);
      XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
      return wb;
    }

    // Re-read fresh workbook from original file (preserves all styles intact)
    const wb = XLSX.read(this.originalFileData, { type: 'array', cellStyles: true });

    // Update cell values from edited data
    for (const sheetName of this.sheetNames()) {
      const sd = this.sheetData[sheetName];
      if (!sd) continue;

      const ws = wb.Sheets[sheetName];
      if (!ws) continue;

      const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');
      const offsetR = range.s.r;
      const offsetC = range.s.c;

      for (let r = 0; r < sd.rows.length; r++) {
        for (let c = 0; c < sd.rows[r].length; c++) {
          const addr = XLSX.utils.encode_cell({ r: r + offsetR, c: c + offsetC });
          const val = sd.rows[r][c];
          if (ws[addr]) {
            // Preserve style, update value only
            ws[addr].v = val;
            ws[addr].w = val;
            if (ws[addr].t === 'n' && !isNaN(Number(val))) {
              ws[addr].v = Number(val);
            } else {
              ws[addr].t = 's';
            }
          } else if (val) {
            ws[addr] = { v: val, t: 's', w: val };
          }
        }
      }

      // Expand range if needed
      const maxR = offsetR + sd.rows.length - 1;
      const maxC = offsetC + (sd.rows[0]?.length || 1) - 1;
      if (maxR > range.e.r || maxC > range.e.c) {
        ws['!ref'] = XLSX.utils.encode_range({
          s: { r: offsetR, c: offsetC },
          e: { r: Math.max(range.e.r, maxR), c: Math.max(range.e.c, maxC) }
        });
      }
    }

    return wb;
  }

  async download() {
    this.saveCurrentSheetData();
    const buf = await this.buildExcelBuffer();
    const blob = new Blob([buf], { type: 'application/octet-stream' });
    const name = this.fileName() || 'export.xlsx';
    saveAs(blob, name.replace(/\.[^.]+$/, '') + '_edited.xlsx');
  }

  private async buildExcelBuffer(): Promise<ArrayBuffer> {
    if (!this.originalFileData) {
      const ejWb = new ExcelJS.Workbook();
      const ws = ejWb.addWorksheet('Sheet1');
      ws.getCell('A1').value = '';
      return ejWb.xlsx.writeBuffer() as Promise<ArrayBuffer>;
    }

    const ejWb = new ExcelJS.Workbook();
    await ejWb.xlsx.load(this.originalFileData.buffer);

    for (const sheetName of this.sheetNames()) {
      const sd = this.sheetData[sheetName];
      if (!sd) continue;

      const ws = ejWb.getWorksheet(sheetName) ?? ejWb.addWorksheet(sheetName);

      // Get sheet's starting row/col offset from xlsx-js-style workbook
      const xlsxWs = this.workbook?.Sheets[sheetName];
      let offsetR = 0;
      let offsetC = 0;
      if (xlsxWs?.['!ref']) {
        const range = XLSX.utils.decode_range(xlsxWs['!ref']);
        offsetR = range.s.r;
        offsetC = range.s.c;
      }

      const sheetStyles = sd.styles || {};
      const sheetAligns = sd.aligns || {};
      const sheetMerges = sd.merges || {};

      // Apply merges
      for (const key of Object.keys(sheetMerges)) {
        const m = sheetMerges[key];
        if (m.hidden || m.rowSpan <= 1 && m.colSpan <= 1) continue;
        const [mr, mc] = key.split(',').map(Number);
        const startRow = mr + offsetR;
        const startCol = mc + offsetC;
        try {
          ws.mergeCells(startRow, startCol + 1, startRow + m.rowSpan - 1, startCol + m.colSpan);
        } catch {}
      }

      for (let r = 0; r < sd.rows.length; r++) {
        for (let c = 0; c < sd.rows[r].length; c++) {
          const excelRow = r + 1 + offsetR;
          const excelCol = c + 1 + offsetC;
          const cell = ws.getCell(excelRow, excelCol);
          if (cell.isMerged && (cell as any).master?.address !== cell.address) continue;
          const val = sd.rows[r][c];
          const origVal = cell.value != null ? String(cell.value) : '';
          if (val !== origVal) {
            cell.value = val || null;
          }

          // Apply styles from UI
          const styleKey = `${r + 1},${c}`;
          const s = sheetStyles[styleKey];
          const a = sheetAligns[styleKey];

          if (s) {
            const font: any = { ...(cell.font || {}) };
            if (s.bold) font.bold = true;
            if (s.italic) font.italic = true;
            if (s.fontSize) font.size = s.fontSize;
            if (s.fontFamily) font.name = s.fontFamily;
            if (s.color) font.color = { argb: 'FF' + s.color.replace('#', '') };
            cell.font = font;

            if (s.bgColor) {
              cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + s.bgColor.replace('#', '') } };
            }

            if (s.borderTop || s.borderBottom || s.borderLeft || s.borderRight) {
              const border: any = {};
              if (s.borderTop) border.top = { style: 'thin' };
              if (s.borderBottom) border.bottom = { style: 'thin' };
              if (s.borderLeft) border.left = { style: 'thin' };
              if (s.borderRight) border.right = { style: 'thin' };
              cell.border = border;
            }
          }

          if (a) {
            cell.alignment = {
              ...(cell.alignment || {}),
              horizontal: a.h || undefined,
              vertical: a.v || undefined
            };
          }
        }
      }
    }

    return ejWb.xlsx.writeBuffer() as Promise<ArrayBuffer>;
  }

  // ========== FORMULA ENGINE ==========

  evaluateFormula(formula: string, row: number, col: number): string {
    if (!formula.startsWith('=')) return formula;
    try {
      const expr = formula.substring(1).trim();
      return this.evalExpression(expr, row, col);
    } catch {
      return '#ERROR!';
    }
  }

  private evalExpression(expr: string, row: number, col: number): string {
    const upper = expr.toUpperCase();

    // SUM
    if (upper.startsWith('SUM(')) {
      const range = this.parseRange(expr.slice(4, -1));
      return String(range.reduce((s, v) => s + (parseFloat(v) || 0), 0));
    }
    // AVERAGE
    if (upper.startsWith('AVERAGE(') || upper.startsWith('AVG(')) {
      const start = upper.startsWith('AVG(') ? 4 : 8;
      const range = this.parseRange(expr.slice(start, -1));
      const nums = range.map(v => parseFloat(v)).filter(n => !isNaN(n));
      return nums.length ? String(nums.reduce((s, v) => s + v, 0) / nums.length) : '#DIV/0!';
    }
    // COUNT
    if (upper.startsWith('COUNT(')) {
      const range = this.parseRange(expr.slice(6, -1));
      return String(range.filter(v => v !== '' && !isNaN(parseFloat(v))).length);
    }
    // MIN
    if (upper.startsWith('MIN(')) {
      const range = this.parseRange(expr.slice(4, -1));
      const nums = range.map(v => parseFloat(v)).filter(n => !isNaN(n));
      return nums.length ? String(Math.min(...nums)) : '#N/A';
    }
    // MAX
    if (upper.startsWith('MAX(')) {
      const range = this.parseRange(expr.slice(4, -1));
      const nums = range.map(v => parseFloat(v)).filter(n => !isNaN(n));
      return nums.length ? String(Math.max(...nums)) : '#N/A';
    }
    // IF
    if (upper.startsWith('IF(')) {
      const args = this.splitArgs(expr.slice(3, -1));
      if (args.length < 3) return '#ERROR!';
      const cond = this.evalCondition(args[0], row, col);
      return cond ? this.evalArg(args[1], row, col) : this.evalArg(args[2], row, col);
    }
    // CONCATENATE
    if (upper.startsWith('CONCATENATE(') || upper.startsWith('CONCAT(')) {
      const start = upper.startsWith('CONCAT(') ? 7 : 12;
      const args = this.splitArgs(expr.slice(start, -1));
      return args.map(a => this.evalArg(a, row, col)).join('');
    }
    // VLOOKUP(value, range, col_index, [exact])
    if (upper.startsWith('VLOOKUP(')) {
      const args = this.splitArgs(expr.slice(8, -1));
      if (args.length < 3) return '#ERROR!';
      const lookupVal = this.evalArg(args[0], row, col);
      const rangeRef = args[1].trim();
      const colIdx = parseInt(this.evalArg(args[2], row, col)) - 1;
      const rangeData = this.parseRangeAsMatrix(rangeRef);
      for (const r of rangeData) {
        if (r[0] === lookupVal && colIdx < r.length) return r[colIdx];
      }
      return '#N/A';
    }
    // INDEX(range, row_num, col_num)
    if (upper.startsWith('INDEX(')) {
      const args = this.splitArgs(expr.slice(6, -1));
      if (args.length < 3) return '#ERROR!';
      const rangeData = this.parseRangeAsMatrix(args[0].trim());
      const rIdx = parseInt(this.evalArg(args[1], row, col)) - 1;
      const cIdx = parseInt(this.evalArg(args[2], row, col)) - 1;
      if (rIdx >= 0 && rIdx < rangeData.length && cIdx >= 0 && cIdx < rangeData[rIdx].length) {
        return rangeData[rIdx][cIdx];
      }
      return '#REF!';
    }
    // MATCH(value, range, [type])
    if (upper.startsWith('MATCH(')) {
      const args = this.splitArgs(expr.slice(6, -1));
      if (args.length < 2) return '#ERROR!';
      const lookupVal = this.evalArg(args[0], row, col);
      const range = this.parseRange(args[1].trim());
      const idx = range.indexOf(lookupVal);
      return idx >= 0 ? String(idx + 1) : '#N/A';
    }
    // LEN
    if (upper.startsWith('LEN(')) {
      const arg = this.evalArg(expr.slice(4, -1), row, col);
      return String(arg.length);
    }
    // UPPER / LOWER
    if (upper.startsWith('UPPER(')) {
      return this.evalArg(expr.slice(6, -1), row, col).toUpperCase();
    }
    if (upper.startsWith('LOWER(')) {
      return this.evalArg(expr.slice(6, -1), row, col).toLowerCase();
    }
    // TRIM
    if (upper.startsWith('TRIM(')) {
      return this.evalArg(expr.slice(5, -1), row, col).trim();
    }
    // Cell reference (e.g., A1)
    if (/^[A-Z]+\d+$/i.test(expr)) {
      return this.getCellValue(expr);
    }
    // Basic math expression
    try {
      const resolved = expr.replace(/[A-Z]+\d+/gi, (ref) => {
        const val = this.getCellValue(ref);
        const num = parseFloat(val);
        return isNaN(num) ? '0' : String(num);
      });
      return String(Function(`"use strict"; return (${resolved})`)());
    } catch {
      return '#ERROR!';
    }
  }

  private evalArg(arg: string, row: number, col: number): string {
    const trimmed = arg.trim();
    if (trimmed.startsWith('"') && trimmed.endsWith('"')) {
      return trimmed.slice(1, -1);
    }
    if (/^[A-Z]+\d+$/i.test(trimmed)) {
      return this.getCellValue(trimmed);
    }
    if (/^[A-Z]+\(/.test(trimmed.toUpperCase())) {
      return this.evalExpression(trimmed, row, col);
    }
    return trimmed;
  }

  private evalCondition(cond: string, row: number, col: number): boolean {
    const ops = ['>=', '<=', '<>', '!=', '>', '<', '='];
    for (const op of ops) {
      const idx = cond.indexOf(op);
      if (idx > 0) {
        const left = this.evalArg(cond.slice(0, idx), row, col);
        const right = this.evalArg(cond.slice(idx + op.length), row, col);
        const lNum = parseFloat(left), rNum = parseFloat(right);
        const useNum = !isNaN(lNum) && !isNaN(rNum);
        switch (op) {
          case '>=': return useNum ? lNum >= rNum : left >= right;
          case '<=': return useNum ? lNum <= rNum : left <= right;
          case '<>': case '!=': return left !== right;
          case '>': return useNum ? lNum > rNum : left > right;
          case '<': return useNum ? lNum < rNum : left < right;
          case '=': return left === right;
        }
      }
    }
    return this.evalArg(cond, row, col) !== '0' && this.evalArg(cond, row, col) !== '';
  }

  private splitArgs(s: string): string[] {
    const args: string[] = [];
    let depth = 0, current = '', inQuote = false;
    for (const ch of s) {
      if (ch === '"') { inQuote = !inQuote; current += ch; continue; }
      if (inQuote) { current += ch; continue; }
      if (ch === '(') depth++;
      if (ch === ')') depth--;
      if (ch === ',' && depth === 0) { args.push(current); current = ''; }
      else current += ch;
    }
    if (current) args.push(current);
    return args;
  }

  private getCellValue(ref: string): string {
    const match = ref.match(/^([A-Z]+)(\d+)$/i);
    if (!match) return '';
    let col = 0;
    for (const ch of match[1].toUpperCase()) {
      col = col * 26 + (ch.charCodeAt(0) - 64);
    }
    col -= 1;
    const row = parseInt(match[2]) - 2; // row 1 = headers, row 2 = rows[0]
    const allRows = this.rows();
    if (row < 0) {
      return this.headers()[col] ?? '';
    }
    return allRows[row]?.[col] ?? '';
  }

  private parseRange(rangeStr: string): string[] {
    const trimmed = rangeStr.trim();
    if (trimmed.includes(':')) {
      const [start, end] = trimmed.split(':');
      const startMatch = start.match(/^([A-Z]+)(\d+)$/i);
      const endMatch = end.match(/^([A-Z]+)(\d+)$/i);
      if (!startMatch || !endMatch) return [];
      const sc = this.colToIndex(startMatch[1]);
      const sr = parseInt(startMatch[2]) - 2;
      const ec = this.colToIndex(endMatch[1]);
      const er = parseInt(endMatch[2]) - 2;
      const values: string[] = [];
      const allRows = this.rows();
      for (let r = sr; r <= er; r++) {
        for (let c = sc; c <= ec; c++) {
          if (r < 0) values.push(this.headers()[c] ?? '');
          else values.push(allRows[r]?.[c] ?? '');
        }
      }
      return values;
    }
    return [this.getCellValue(trimmed)];
  }

  private parseRangeAsMatrix(rangeStr: string): string[][] {
    const trimmed = rangeStr.trim();
    if (!trimmed.includes(':')) return [[this.getCellValue(trimmed)]];
    const [start, end] = trimmed.split(':');
    const startMatch = start.match(/^([A-Z]+)(\d+)$/i);
    const endMatch = end.match(/^([A-Z]+)(\d+)$/i);
    if (!startMatch || !endMatch) return [];
    const sc = this.colToIndex(startMatch[1]);
    const sr = parseInt(startMatch[2]) - 2;
    const ec = this.colToIndex(endMatch[1]);
    const er = parseInt(endMatch[2]) - 2;
    const matrix: string[][] = [];
    const allRows = this.rows();
    for (let r = sr; r <= er; r++) {
      const row: string[] = [];
      for (let c = sc; c <= ec; c++) {
        if (r < 0) row.push(this.headers()[c] ?? '');
        else row.push(allRows[r]?.[c] ?? '');
      }
      matrix.push(row);
    }
    return matrix;
  }

  private colToIndex(col: string): number {
    let idx = 0;
    for (const ch of col.toUpperCase()) {
      idx = idx * 26 + (ch.charCodeAt(0) - 64);
    }
    return idx - 1;
  }

  getDisplayValue(row: number, col: number): string {
    const raw = this.rows()[row]?.[col] ?? '';
    if (raw.startsWith('=')) {
      return this.evaluateFormula(raw, row, col);
    }
    const fmt = this.numberFormats()[`${row},${col}`];
    if (fmt && raw !== '') {
      return this.applyNumberFormat(raw, fmt);
    }
    return raw;
  }

  // ========== CELL STYLES ==========

  toggleBold() {
    this.saveSnapshot();
    const styles = { ...this.cellStyles() };
    for (const key of this.selectedCells()) {
      const existing = styles[key] || {};
      styles[key] = { ...existing, bold: !existing.bold };
    }
    this.cellStyles.set(styles);
  }

  toggleItalic() {
    this.saveSnapshot();
    const styles = { ...this.cellStyles() };
    for (const key of this.selectedCells()) {
      const existing = styles[key] || {};
      styles[key] = { ...existing, italic: !existing.italic };
    }
    this.cellStyles.set(styles);
  }

  setFontSize(size: number) {
    this.saveSnapshot();
    const styles = { ...this.cellStyles() };
    for (const key of this.selectedCells()) {
      styles[key] = { ...(styles[key] || {}), fontSize: size };
    }
    this.cellStyles.set(styles);
  }

  setFontFamily(family: string) {
    if (!family) return;
    this.saveSnapshot();
    const styles = { ...this.cellStyles() };
    for (const key of this.selectedCells()) {
      styles[key] = { ...(styles[key] || {}), fontFamily: family };
    }
    this.cellStyles.set(styles);
  }

  setFontColor(color: string) {
    this.saveSnapshot();
    const styles = { ...this.cellStyles() };
    for (const key of this.selectedCells()) {
      styles[key] = { ...(styles[key] || {}), color };
    }
    this.cellStyles.set(styles);
  }

  setBgColor(color: string) {
    this.saveSnapshot();
    const styles = { ...this.cellStyles() };
    for (const key of this.selectedCells()) {
      styles[key] = { ...(styles[key] || {}), bgColor: color };
    }
    this.cellStyles.set(styles);
  }

  toggleBorder(side: 'all' | 'top' | 'bottom' | 'left' | 'right') {
    this.saveSnapshot();
    const styles = { ...this.cellStyles() };
    for (const key of this.selectedCells()) {
      const existing = styles[key] || {};
      if (side === 'all') {
        const allSet = existing.borderTop && existing.borderBottom && existing.borderLeft && existing.borderRight;
        styles[key] = { ...existing, borderTop: !allSet, borderBottom: !allSet, borderLeft: !allSet, borderRight: !allSet };
      } else {
        const prop = `border${side.charAt(0).toUpperCase() + side.slice(1)}` as keyof CellStyle;
        styles[key] = { ...existing, [prop]: !existing[prop] };
      }
    }
    this.cellStyles.set(styles);
  }

  getFullCellStyle(row: number, col: number): Record<string, string> {
    const baseStyle = this.getCellStyle(row, col);
    const style = this.cellStyles()[`${row},${col}`];
    const condStyle = this.getConditionalStyle(row, col);

    if (style) {
      if (style.bold) baseStyle['font-weight'] = 'bold';
      if (style.italic) baseStyle['font-style'] = 'italic';
      if (style.fontSize) baseStyle['font-size'] = `${style.fontSize}px`;
      if (style.fontFamily) baseStyle['font-family'] = style.fontFamily;
      if (style.color) baseStyle['color'] = style.color;
      if (style.bgColor) baseStyle['background-color'] = style.bgColor;
      if (style.borderTop) baseStyle['border-top'] = '2px solid #333';
      if (style.borderBottom) baseStyle['border-bottom'] = '2px solid #333';
      if (style.borderLeft) baseStyle['border-left'] = '2px solid #333';
      if (style.borderRight) baseStyle['border-right'] = '2px solid #333';
    }

    if (condStyle) {
      if (condStyle.bgColor) baseStyle['background-color'] = condStyle.bgColor;
      if (condStyle.textColor) baseStyle['color'] = condStyle.textColor;
    }

    return baseStyle;
  }

  // ========== CONDITIONAL FORMATTING ==========

  addConditionalRule() {
    const cols = Array.from(this.selectedCells()).map(k => parseInt(k.split(',')[1]));
    const uniqueCols = [...new Set(cols)];
    const rule: ConditionalRule = {
      type: this.condRuleType(),
      value: this.condRuleValue(),
      bgColor: this.condRuleBg(),
      textColor: this.condRuleText(),
      columns: uniqueCols
    };
    this.conditionalRules.set([...this.conditionalRules(), rule]);
    this.showConditionalDialog.set(false);
    this.condRuleValue.set('');
  }

  removeConditionalRule(index: number) {
    this.conditionalRules.set(this.conditionalRules().filter((_, i) => i !== index));
  }

  private getConditionalStyle(row: number, col: number): { bgColor: string; textColor: string } | null {
    const cellValue = this.rows()[row - 1]?.[col] ?? '';
    for (const rule of this.conditionalRules()) {
      if (!rule.columns.includes(col)) continue;
      if (this.matchesConditionalRule(cellValue, rule)) {
        return { bgColor: rule.bgColor, textColor: rule.textColor };
      }
    }
    return null;
  }

  private matchesConditionalRule(value: string, rule: ConditionalRule): boolean {
    const num = parseFloat(value);
    const ruleNum = parseFloat(rule.value);
    switch (rule.type) {
      case 'greaterThan': return !isNaN(num) && !isNaN(ruleNum) && num > ruleNum;
      case 'lessThan': return !isNaN(num) && !isNaN(ruleNum) && num < ruleNum;
      case 'equals': return value === rule.value || (!isNaN(num) && num === ruleNum);
      case 'contains': return value.toLowerCase().includes(rule.value.toLowerCase());
      case 'empty': return value.trim() === '';
      case 'notEmpty': return value.trim() !== '';
    }
  }

  // ========== FIND & REPLACE ==========

  openFindReplace() {
    this.findReplace.set({ open: true, find: '', replace: '', matchCase: false, results: [], currentIndex: -1 });
  }

  closeFindReplace() {
    this.findReplace.set({ open: false, find: '', replace: '', matchCase: false, results: [], currentIndex: -1 });
  }

  updateFindField(field: 'find' | 'replace', value: string) {
    const state = this.findReplace();
    this.findReplace.set({ ...state, [field]: value });
  }

  toggleMatchCase(checked: boolean) {
    const state = this.findReplace();
    this.findReplace.set({ ...state, matchCase: checked });
  }

  findNext() {
    const state = this.findReplace();
    if (!state.find) return;
    const results: { row: number; col: number }[] = [];
    const allRows = this.rows();
    const query = state.matchCase ? state.find : state.find.toLowerCase();
    for (let r = 0; r < allRows.length; r++) {
      for (let c = 0; c < allRows[r].length; c++) {
        const val = state.matchCase ? allRows[r][c] : allRows[r][c].toLowerCase();
        if (val.includes(query)) results.push({ row: r, col: c });
      }
    }
    if (!results.length) {
      this.findReplace.set({ ...state, results: [], currentIndex: -1 });
      return;
    }
    const nextIdx = (state.currentIndex + 1) % results.length;
    this.findReplace.set({ ...state, results, currentIndex: nextIdx });
    const match = results[nextIdx];
    this.selectedCells.set(new Set([`${match.row + 1},${match.col}`]));
    this.selectionStart = { row: match.row + 1, col: match.col };
  }

  findPrev() {
    const state = this.findReplace();
    if (!state.results.length) { this.findNext(); return; }
    const prevIdx = (state.currentIndex - 1 + state.results.length) % state.results.length;
    this.findReplace.set({ ...state, currentIndex: prevIdx });
    const match = state.results[prevIdx];
    this.selectedCells.set(new Set([`${match.row + 1},${match.col}`]));
    this.selectionStart = { row: match.row + 1, col: match.col };
  }

  replaceCurrent() {
    const state = this.findReplace();
    if (state.currentIndex < 0 || !state.results.length) return;
    this.saveSnapshot();
    const match = state.results[state.currentIndex];
    const allRows = this.rows();
    const cell = allRows[match.row][match.col];
    if (state.matchCase) {
      allRows[match.row][match.col] = cell.replace(state.find, state.replace);
    } else {
      allRows[match.row][match.col] = cell.replace(new RegExp(this.escapeRegex(state.find), 'i'), state.replace);
    }
    this.rows.set([...allRows]);
    this.findNext();
  }

  replaceAll() {
    const state = this.findReplace();
    if (!state.find) return;
    this.saveSnapshot();
    const allRows = this.rows();
    const flags = state.matchCase ? 'g' : 'gi';
    const regex = new RegExp(this.escapeRegex(state.find), flags);
    for (let r = 0; r < allRows.length; r++) {
      for (let c = 0; c < allRows[r].length; c++) {
        allRows[r][c] = allRows[r][c].replace(regex, state.replace);
      }
    }
    this.rows.set([...allRows]);
    this.findReplace.set({ ...state, results: [], currentIndex: -1 });
  }

  private escapeRegex(s: string): string {
    return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }

  // ========== SORT ==========

  sortByColumn(colIndex: number) {
    this.saveSnapshot();
    if (!this.preSortRows) {
      this.preSortRows = this.rows().map(r => [...r]);
    }
    const dir = this.sortColumn() === colIndex && this.sortDirection() === 'asc' ? 'desc' : 'asc';
    this.sortColumn.set(colIndex);
    this.sortDirection.set(dir);
    const allRows = this.rows();
    allRows.sort((a, b) => {
      const aVal = a[colIndex] ?? '';
      const bVal = b[colIndex] ?? '';
      const aNum = parseFloat(aVal);
      const bNum = parseFloat(bVal);
      let cmp: number;
      if (!isNaN(aNum) && !isNaN(bNum)) {
        cmp = aNum - bNum;
      } else {
        cmp = aVal.localeCompare(bVal);
      }
      return dir === 'asc' ? cmp : -cmp;
    });
    this.rows.set([...allRows]);
  }

  // ========== FREEZE PANES ==========

  freezeAtSelection() {
    const r = this.activeRow;
    const c = this.activeCol;
    if (r > 0) this.frozenRows.set(r);
    if (c >= 0) this.frozenCols.set(c);
  }

  unfreeze() {
    this.frozenRows.set(0);
    this.frozenCols.set(0);
  }

  // ========== AUTO-WIDTH ==========

  autoWidth = signal<boolean>(false);

  toggleAutoWidth() {
    this.autoWidth.set(!this.autoWidth());
  }

  // ========== NUMBER FORMAT ==========

  setNumberFormat(format: string) {
    const fmts = { ...this.numberFormats() };
    for (const key of this.selectedCells()) {
      fmts[key] = format;
    }
    this.numberFormats.set(fmts);
  }

  private applyNumberFormat(value: string, format: string): string {
    const num = parseFloat(value);

    // Date formats - Excel stores dates as serial numbers
    if (format.startsWith('date') || format === 'time') {
      let date: Date | null = null;
      if (!isNaN(num)) {
        // Excel serial number to JS date
        date = new Date((num - 25569) * 86400000);
      } else {
        const parsed = Date.parse(value);
        if (!isNaN(parsed)) date = new Date(parsed);
      }
      if (!date) return value;
      const pad = (n: number) => n.toString().padStart(2, '0');
      const y = date.getUTCFullYear();
      const m = pad(date.getUTCMonth() + 1);
      const d = pad(date.getUTCDate());
      const h = pad(date.getUTCHours());
      const min = pad(date.getUTCMinutes());
      const s = pad(date.getUTCSeconds());
      switch (format) {
        case 'date': return `${m}/${d}/${y}`;
        case 'dateISO': return `${y}-${m}-${d}`;
        case 'dateDMY': return `${d}/${m}/${y}`;
        case 'datetime': return `${m}/${d}/${y} ${h}:${min}`;
        case 'datetimeISO': return `${y}-${m}-${d} ${h}:${min}`;
        case 'time': return `${h}:${min}:${s}`;
      }
    }

    if (isNaN(num)) return value;
    switch (format) {
      case 'number': return num.toLocaleString();
      case 'currency': return '$' + num.toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
      case 'percent': return (num * 100).toFixed(1) + '%';
      case 'decimal2': return num.toFixed(2);
      case 'integer': return Math.round(num).toString();
      default: return value;
    }
  }

  // ========== AUTO-FILL ==========

  autoFillDown() {
    const bounds = this.getSelectionBounds();
    if (!bounds || bounds.minR === bounds.maxR) return;
    this.saveSnapshot();
    const allRows = this.rows();
    for (let c = bounds.minC; c <= bounds.maxC; c++) {
      const sourceVal = allRows[bounds.minR - 1]?.[c] ?? '';
      const sourceNum = parseFloat(sourceVal);
      for (let r = bounds.minR + 1; r <= bounds.maxR; r++) {
        if (!isNaN(sourceNum)) {
          allRows[r - 1][c] = String(sourceNum + (r - bounds.minR));
        } else {
          allRows[r - 1][c] = sourceVal;
        }
      }
    }
    this.rows.set([...allRows]);
  }

  // ========== KEYBOARD SHORTCUTS ==========

  handleFormatShortcuts(event: KeyboardEvent) {
    const ctrl = event.ctrlKey || event.metaKey;
    if (ctrl && event.key === 'b') { event.preventDefault(); this.toggleBold(); }
    if (ctrl && event.key === 'i') { event.preventDefault(); this.toggleItalic(); }
    if (ctrl && event.key === 'h') { event.preventDefault(); this.openFindReplace(); }
    if (ctrl && event.key === 'f') { event.preventDefault(); this.openFindReplace(); }
  }
}
