export type CellValue = string | number | boolean;

export type SheetMatrix = CellValue[][];

export type SortDirection = 'asc' | 'desc';

export interface SortState {
  colIndex: number;
  direction: SortDirection;
}

export interface ColumnDescriptor {
  colIndex: number;
  letter: string;
  label: string;
}

export interface DisplayedRow {
  originalRowIndex: number;
  displayRowNumber: number;
  cells: CellValue[];
}

export interface WorkbookStats {
  sheetCount: number;
  totalRows: number;
  totalColumns: number;
  visibleRows: number;
}
