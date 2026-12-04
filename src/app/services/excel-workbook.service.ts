import { Injectable, computed, inject, signal } from '@angular/core';
import * as XLSX from 'xlsx';
import { ExcelTelemetryService } from './excel-telemetry.service';
import {
  CellValue,
  ColumnDescriptor,
  DisplayedRow,
  SheetMatrix,
  SortState,
  WorkbookStats,
} from '../models/workbook.model';

const ACCEPTED_EXTENSIONS = new Set(['xlsx', 'xls', 'csv']);

export function columnIndexToLetter(index: number): string {
  let current = index;
  let label = '';
  while (current >= 0) {
    label = String.fromCharCode((current % 26) + 65) + label;
    current = Math.floor(current / 26) - 1;
  }
  return label;
}

@Injectable({ providedIn: 'root' })
export class ExcelWorkbookService {
  private readonly telemetry = inject(ExcelTelemetryService);
  readonly fileName = signal<string | null>(null);
  readonly sheetNames = signal<string[]>([]);
  readonly activeSheet = signal<string>('');
  readonly sheetsData = signal<Record<string, SheetMatrix>>({});
  readonly dirtyEditCount = signal<number>(0);
  readonly searchQuery = signal<string>('');
  readonly useFirstRowAsHeaders = signal<boolean>(true);
  readonly sortState = signal<SortState | null>(null);
  readonly errorMessage = signal<string | null>(null);
  readonly isLoading = signal<boolean>(false);
  readonly lastExportedFile = signal<string | null>(null);

  readonly hasWorkbook = computed(() => this.sheetNames().length > 0);
  readonly isDirty = computed(() => this.dirtyEditCount() > 0);

  readonly activeSheetMatrix = computed<SheetMatrix>(() => {
    const active = this.activeSheet();
    if (!active) {
      return [];
    }
    return this.sheetsData()[active] ?? [];
  });

  readonly columnCount = computed<number>(() => {
    const matrix = this.activeSheetMatrix();
    return matrix.reduce((max, row) => Math.max(max, row.length), 0);
  });

  readonly columns = computed<ColumnDescriptor[]>(() => {
    const count = this.columnCount();
    const matrix = this.activeSheetMatrix();
    const useHeaders = this.useFirstRowAsHeaders();
    const headerRow = useHeaders && matrix.length > 0 ? matrix[0] : null;

    return Array.from({ length: count }, (_, colIndex) => {
      const letter = columnIndexToLetter(colIndex);
      const rawHeader = headerRow?.[colIndex];
      const text = rawHeader === undefined || rawHeader === null ? '' : String(rawHeader).trim();
      return {
        colIndex,
        letter,
        label: useHeaders ? text || `Column ${letter}` : letter,
      };
    });
  });

  readonly dataRows = computed<DisplayedRow[]>(() => {
    const matrix = this.activeSheetMatrix();
    const cols = this.columnCount();
    const startIndex = this.useFirstRowAsHeaders() && matrix.length > 0 ? 1 : 0;
    const query = this.searchQuery().trim().toLowerCase();
    const sort = this.sortState();

    const rows: DisplayedRow[] = [];
    for (let i = startIndex; i < matrix.length; i++) {
      const sourceRow = matrix[i];
      const paddedCells: CellValue[] = Array.from({ length: cols }, (_, c) => sourceRow[c] ?? '');

      if (query) {
        const matches = paddedCells.some((cell) => String(cell).toLowerCase().includes(query));
        if (!matches) {
          continue;
        }
      }

      rows.push({
        originalRowIndex: i,
        displayRowNumber: i + 1,
        cells: paddedCells,
      });
    }

    if (sort) {
      const { colIndex, direction } = sort;
      const factor = direction === 'asc' ? 1 : -1;
      rows.sort((a, b) => factor * this.compareCells(a.cells[colIndex], b.cells[colIndex]));
    }

    return rows;
  });

  readonly workbookStats = computed<WorkbookStats>(() => {
    const matrix = this.activeSheetMatrix();
    const startOffset = this.useFirstRowAsHeaders() && matrix.length > 0 ? 1 : 0;
    return {
      sheetCount: this.sheetNames().length,
      totalRows: Math.max(0, matrix.length - startOffset),
      totalColumns: this.columnCount(),
      visibleRows: this.dataRows().length,
    };
  });

  async loadFromFile(file: File): Promise<void> {
    const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
    if (!ACCEPTED_EXTENSIONS.has(ext)) {
      this.errorMessage.set(
        `Unsupported file "${file.name}". Please choose an .xlsx, .xls, or .csv file.`,
      );
      return;
    }

    this.isLoading.set(true);
    this.errorMessage.set(null);

    try {
      const buffer = await this.readFileAsArrayBuffer(file);
      const workbook = XLSX.read(buffer, { type: 'array' });
      if (this.hydrateFromWorkbook(workbook, file.name)) {
        const stats = this.workbookStats();
        this.telemetry.trackWorkbookLoaded(ext, stats.totalRows, stats.totalColumns, stats.sheetCount);
      }
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Unable to parse spreadsheet.';
      this.errorMessage.set(`Could not read "${file.name}": ${message}`);
    } finally {
      this.isLoading.set(false);
    }
  }

  loadSampleWorkbook(): void {
    this.errorMessage.set(null);
    const wb = XLSX.utils.book_new();

    const sprintTasks: CellValue[][] = [
      ['Task ID', 'Task Name', 'Owner', 'Status', 'Points', 'Due Date'],
      ['SK-101', 'Sketch wireframes on dot-grid pad', 'Maya', 'Done', 3, '2026-12-03'],
      ['SK-102', 'Build SheetJS file parser service', 'Arjun', 'Done', 5, '2026-12-04'],
      ['SK-103', 'Wire inline cell editing with Signals', 'Leo', 'In Progress', 5, '2026-12-06'],
      ['SK-104', 'Add tactile comic shadow buttons', 'Maya', 'In Progress', 2, '2026-12-07'],
      ['SK-105', 'Write Vitest unit specs & export check', 'Priya', 'Todo', 3, '2026-12-09'],
      ['SK-106', 'Deploy portfolio demo to Vercel', 'Arjun', 'Todo', 2, '2026-12-10'],
    ];

    const budgetTracker: CellValue[][] = [
      ['Line Item', 'Category', 'Planned ($)', 'Actual ($)', 'Status', 'Notes'],
      ['Marker & Pen Pack', 'Supplies', 48, 42, 'Paid', 'Extra chisel-tip highlighters'],
      ['Domain & Hosting', 'Infra', 24, 0, 'Free Tier', 'Static SPA on Vercel'],
      ['Espresso Fuel', 'Snacks', 65, 78.5, 'Over', 'Late-night CSS debugging'],
      ['Sticker Prints', 'Swag', 120, 115, 'Paid', 'Die-cut notebook badges'],
      ['Usability Snacks', 'Testing', 40, 35, 'Paid', 'Portfolio review session'],
    ];

    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sprintTasks), 'Sprint Tasks');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(budgetTracker), 'Budget Tracker');

    if (this.hydrateFromWorkbook(wb, 'sketchbook-demo.xlsx')) {
      this.useFirstRowAsHeaders.set(true);
      const stats = this.workbookStats();
      this.telemetry.trackWorkbookLoaded(
        'sample',
        stats.totalRows,
        stats.totalColumns,
        stats.sheetCount,
      );
    }
  }

  selectSheet(name: string): void {
    if (!this.sheetNames().includes(name)) {
      return;
    }
    this.activeSheet.set(name);
    this.sortState.set(null);
  }

  addSheet(requestedName?: string): string {
    const existing = this.sheetNames();
    const baseName = requestedName?.trim() || 'Sheet';
    let candidate = requestedName?.trim() ? baseName : `${baseName} ${existing.length + 1}`;
    let counter = existing.length + 1;
    while (existing.includes(candidate)) {
      counter += 1;
      candidate = `${baseName} ${counter}`;
    }

    const blankMatrix: SheetMatrix = Array.from({ length: 6 }, () => ['', '', '', '']);

    this.sheetNames.update((names) => [...names, candidate]);
    this.sheetsData.update((data) => ({
      ...data,
      [candidate]: blankMatrix,
    }));
    this.activeSheet.set(candidate);
    this.sortState.set(null);
    this.dirtyEditCount.update((count) => count + 1);
    return candidate;
  }

  deleteSheet(name: string): boolean {
    const current = this.sheetNames();
    if (current.length <= 1 || !current.includes(name)) {
      return false;
    }

    const nextNames = current.filter((item) => item !== name);
    this.sheetNames.set(nextNames);
    this.sheetsData.update((data) => {
      const copy = { ...data };
      delete copy[name];
      return copy;
    });

    if (this.activeSheet() === name) {
      this.activeSheet.set(nextNames[0]);
      this.sortState.set(null);
    }

    this.dirtyEditCount.update((count) => count + 1);
    return true;
  }

  updateCell(originalRowIndex: number, colIndex: number, rawValue: string): void {
    const sheet = this.activeSheet();
    if (!sheet) {
      return;
    }

    const nextValue = this.parseCellInput(rawValue);
    let changed = false;

    this.sheetsData.update((allSheets) => {
      const matrix = allSheets[sheet];
      if (!matrix || originalRowIndex < 0 || originalRowIndex >= matrix.length) {
        return allSheets;
      }

      const currentVal = matrix[originalRowIndex][colIndex] ?? '';
      if (currentVal === nextValue) {
        return allSheets;
      }

      changed = true;
      const updatedMatrix = matrix.map((row, rIdx) => {
        if (rIdx !== originalRowIndex) {
          return row;
        }
        const nextRow = [...row];
        while (nextRow.length <= colIndex) {
          nextRow.push('');
        }
        nextRow[colIndex] = nextValue;
        return nextRow;
      });

      return {
        ...allSheets,
        [sheet]: updatedMatrix,
      };
    });

    if (changed) {
      this.dirtyEditCount.update((count) => count + 1);
      this.lastExportedFile.set(null);
    }
  }

  addRow(): void {
    const sheet = this.activeSheet();
    if (!sheet) {
      return;
    }

    const cols = Math.max(1, this.columnCount());
    const emptyRow: CellValue[] = Array.from({ length: cols }, () => '');

    this.sheetsData.update((allSheets) => {
      const matrix = allSheets[sheet] ?? [];
      return {
        ...allSheets,
        [sheet]: [...matrix, emptyRow],
      };
    });
    this.dirtyEditCount.update((count) => count + 1);
    this.lastExportedFile.set(null);
  }

  deleteRow(originalRowIndex: number): void {
    const sheet = this.activeSheet();
    if (!sheet) {
      return;
    }

    const matrix = this.sheetsData()[sheet];
    if (!matrix || originalRowIndex < 0 || originalRowIndex >= matrix.length) {
      return;
    }

    this.sheetsData.update((allSheets) => {
      const current = allSheets[sheet] ?? [];
      return {
        ...allSheets,
        [sheet]: current.filter((_, idx) => idx !== originalRowIndex),
      };
    });
    this.dirtyEditCount.update((count) => count + 1);
    this.lastExportedFile.set(null);
  }

  addColumn(): void {
    const sheet = this.activeSheet();
    if (!sheet) {
      return;
    }

    const nextCols = this.columnCount() + 1;
    this.sheetsData.update((allSheets) => {
      const matrix = allSheets[sheet] ?? [];
      const updatedMatrix =
        matrix.length === 0
          ? [['']]
          : matrix.map((row) => {
              const copy = [...row];
              while (copy.length < nextCols) {
                copy.push('');
              }
              return copy;
            });

      return {
        ...allSheets,
        [sheet]: updatedMatrix,
      };
    });
    this.dirtyEditCount.update((count) => count + 1);
    this.lastExportedFile.set(null);
  }

  setSearchQuery(query: string): void {
    this.searchQuery.set(query);
  }

  toggleFirstRowHeaders(): void {
    this.useFirstRowAsHeaders.update((val) => !val);
  }

  toggleSort(colIndex: number): void {
    const current = this.sortState();
    if (!current || current.colIndex !== colIndex) {
      this.sortState.set({ colIndex, direction: 'asc' });
      return;
    }
    if (current.direction === 'asc') {
      this.sortState.set({ colIndex, direction: 'desc' });
      return;
    }
    this.sortState.set(null);
  }

  clearSort(): void {
    this.sortState.set(null);
  }

  exportWorkbook(): string | null {
    const names = this.sheetNames();
    if (names.length === 0) {
      return null;
    }

    const wb = XLSX.utils.book_new();
    const data = this.sheetsData();

    for (const name of names) {
      const matrix = data[name] ?? [];
      const ws = XLSX.utils.aoa_to_sheet(matrix);
      XLSX.utils.book_append_sheet(wb, ws, name);
    }

    const outputName = this.buildExportFileName(this.fileName());
    XLSX.writeFile(wb, outputName);
    this.dirtyEditCount.set(0);
    this.lastExportedFile.set(outputName);
    this.telemetry.trackFeatureAction('export_xlsx');
    return outputName;
  }

  resetWorkbook(): void {
    this.fileName.set(null);
    this.sheetNames.set([]);
    this.activeSheet.set('');
    this.sheetsData.set({});
    this.dirtyEditCount.set(0);
    this.searchQuery.set('');
    this.sortState.set(null);
    this.errorMessage.set(null);
    this.lastExportedFile.set(null);
  }

  private hydrateFromWorkbook(workbook: XLSX.WorkBook, sourceName: string): boolean {
    const names = workbook.SheetNames ?? [];
    if (names.length === 0) {
      this.errorMessage.set(`"${sourceName}" does not contain any worksheets.`);
      return false;
    }

    const parsedSheets: Record<string, SheetMatrix> = {};
    for (const name of names) {
      const worksheet = workbook.Sheets[name];
      const rawMatrix = XLSX.utils.sheet_to_json<unknown[]>(worksheet, {
        header: 1,
        defval: '',
      });
      parsedSheets[name] = this.normalizeMatrix(rawMatrix);
    }

    this.fileName.set(sourceName);
    this.sheetNames.set([...names]);
    this.sheetsData.set(parsedSheets);
    this.activeSheet.set(names[0]);
    this.dirtyEditCount.set(0);
    this.searchQuery.set('');
    this.sortState.set(null);
    this.lastExportedFile.set(null);
    return true;
  }

  private normalizeMatrix(raw: unknown[][]): SheetMatrix {
    if (raw.length === 0) {
      return [['', '', '']];
    }

    const maxCols = Math.max(
      1,
      raw.reduce((max, row) => Math.max(max, Array.isArray(row) ? row.length : 0), 0),
    );

    return raw.map((row) =>
      Array.from({ length: maxCols }, (_, colIdx) => {
        const cell = Array.isArray(row) ? row[colIdx] : '';
        if (cell === null || cell === undefined) {
          return '';
        }
        if (typeof cell === 'number' || typeof cell === 'boolean') {
          return cell;
        }
        return String(cell);
      }),
    );
  }

  private readFileAsArrayBuffer(file: File): Promise<ArrayBuffer> {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => {
        if (reader.result instanceof ArrayBuffer) {
          resolve(reader.result);
        } else {
          reject(new Error('FileReader did not produce an ArrayBuffer.'));
        }
      };
      reader.onerror = () => reject(reader.error ?? new Error('Failed to read file.'));
      reader.readAsArrayBuffer(file);
    });
  }

  private parseCellInput(raw: string): CellValue {
    const trimmed = raw.trim();
    if (trimmed === '') {
      return '';
    }
    if (/^-?(0|[1-9]\d*)(\.\d+)?$/.test(trimmed)) {
      const parsed = Number(trimmed);
      if (Number.isFinite(parsed)) {
        return parsed;
      }
    }
    return raw;
  }

  private compareCells(a: CellValue | undefined, b: CellValue | undefined): number {
    const strA = a === undefined || a === null ? '' : String(a).trim();
    const strB = b === undefined || b === null ? '' : String(b).trim();

    if (strA === '' && strB === '') return 0;
    if (strA === '') return 1;
    if (strB === '') return -1;

    const numA = typeof a === 'number' ? a : Number(strA);
    const numB = typeof b === 'number' ? b : Number(strB);
    if (!Number.isNaN(numA) && !Number.isNaN(numB)) {
      return numA - numB;
    }

    return strA.localeCompare(strB, undefined, { numeric: true, sensitivity: 'base' });
  }

  private buildExportFileName(original: string | null): string {
    if (!original) {
      return 'sketchbook-updated.xlsx';
    }
    const base = original.replace(/\.(xlsx|xls|csv)$/i, '');
    return base.endsWith('-updated') ? `${base}.xlsx` : `${base}-updated.xlsx`;
  }
}
