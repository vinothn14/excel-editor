import { TestBed } from '@angular/core/testing';
import * as XLSX from 'xlsx';
import { columnIndexToLetter, ExcelWorkbookService } from './excel-workbook.service';

describe('ExcelWorkbookService', () => {
  let service: ExcelWorkbookService;

  beforeEach(() => {
    TestBed.configureTestingModule({});
    service = TestBed.inject(ExcelWorkbookService);
  });

  it('converts column indices to spreadsheet letters', () => {
    expect(columnIndexToLetter(0)).toBe('A');
    expect(columnIndexToLetter(25)).toBe('Z');
    expect(columnIndexToLetter(26)).toBe('AA');
    expect(columnIndexToLetter(27)).toBe('AB');
  });

  it('loads the multi-sheet sample sketchbook workbook', () => {
    service.loadSampleWorkbook();

    expect(service.hasWorkbook()).toBe(true);
    expect(service.fileName()).toBe('sketchbook-demo.xlsx');
    expect(service.sheetNames()).toEqual(['Sprint Tasks', 'Budget Tracker']);
    expect(service.activeSheet()).toBe('Sprint Tasks');
    expect(service.isDirty()).toBe(false);
    expect(service.columns().map((c) => c.label)).toEqual([
      'Task ID',
      'Task Name',
      'Owner',
      'Status',
      'Points',
      'Due Date',
    ]);
    expect(service.dataRows().length).toBe(6);
  });

  it('filters and sorts rows while preserving originalRowIndex for edits', () => {
    service.loadSampleWorkbook();
    service.setSearchQuery('Maya');

    const filtered = service.dataRows();
    expect(filtered.length).toBe(2);

    // Sort by Task ID descending
    service.toggleSort(0);
    service.toggleSort(0);
    const sorted = service.dataRows();
    expect(sorted[0].cells[0]).toBe('SK-104');

    // Update the sorted row's Status column (col 3)
    service.updateCell(sorted[0].originalRowIndex, 3, 'Done');
    expect(service.isDirty()).toBe(true);
    expect(service.dirtyEditCount()).toBe(1);

    const matrix = service.activeSheetMatrix();
    expect(matrix[sorted[0].originalRowIndex][3]).toBe('Done');
  });

  it('supports adding/deleting rows, columns, and sheets', () => {
    service.loadSampleWorkbook();
    const initialRows = service.dataRows().length;
    const initialCols = service.columnCount();

    service.addRow();
    expect(service.dataRows().length).toBe(initialRows + 1);

    service.addColumn();
    expect(service.columnCount()).toBe(initialCols + 1);

    const addedSheet = service.addSheet();
    expect(service.sheetNames()).toContain(addedSheet);
    expect(service.activeSheet()).toBe(addedSheet);

    const firstDataRow = service.dataRows()[0];
    service.deleteRow(firstDataRow.originalRowIndex);
    expect(service.dataRows().length).toBe(4);
  });

  it('parses an uploaded .xlsx File via FileReader and SheetJS', async () => {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet([
      ['Item', 'Qty'],
      ['Markers', 12],
      ['Notebooks', 4],
    ]);
    XLSX.utils.book_append_sheet(wb, ws, 'Supplies');
    const binary = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
    const file = new File([binary], 'studio-inventory.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });

    await service.loadFromFile(file);

    expect(service.errorMessage()).toBeNull();
    expect(service.fileName()).toBe('studio-inventory.xlsx');
    expect(service.sheetNames()).toEqual(['Supplies']);
    expect(service.dataRows().length).toBe(2);
    expect(service.dataRows()[0].cells).toEqual(['Markers', 12]);
  });

  it('rejects unsupported file extensions cleanly', async () => {
    const badFile = new File(['hello'], 'notes.txt', { type: 'text/plain' });
    await service.loadFromFile(badFile);

    expect(service.hasWorkbook()).toBe(false);
    expect(service.errorMessage()).toContain('Unsupported file');
  });
});
