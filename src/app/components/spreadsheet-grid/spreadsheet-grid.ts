import { Component, ElementRef, effect, inject, signal, viewChild } from '@angular/core';
import { CellValue } from '../../models/workbook.model';
import { ExcelWorkbookService } from '../../services/excel-workbook.service';

interface CellCoords {
  row: number;
  col: number;
}

@Component({
  selector: 'app-spreadsheet-grid',
  imports: [],
  templateUrl: './spreadsheet-grid.html',
  styleUrl: './spreadsheet-grid.scss',
})
export class SpreadsheetGrid {
  protected readonly workbook = inject(ExcelWorkbookService);
  protected readonly editingCell = signal<CellCoords | null>(null);
  protected readonly draftValue = signal<string>('');

  private readonly activeInput = viewChild<ElementRef<HTMLInputElement>>('activeCellInput');

  constructor() {
    effect(() => {
      const inputRef = this.activeInput();
      if (inputRef) {
        queueMicrotask(() => {
          inputRef.nativeElement.focus();
          inputRef.nativeElement.select();
        });
      }
    });
  }

  protected onSearchInput(event: Event): void {
    const value = (event.target as HTMLInputElement).value;
    this.workbook.setSearchQuery(value);
  }

  protected clearSearch(): void {
    this.workbook.setSearchQuery('');
  }

  protected isEditing(row: number, col: number): boolean {
    const active = this.editingCell();
    return active !== null && active.row === row && active.col === col;
  }

  protected startEditing(row: number, col: number, value: CellValue): void {
    this.editingCell.set({ row, col });
    this.draftValue.set(value === undefined || value === null ? '' : String(value));
  }

  protected startHeaderEditing(colIndex: number): void {
    if (!this.workbook.useFirstRowAsHeaders()) {
      return;
    }
    const matrix = this.workbook.activeSheetMatrix();
    const rawHeader = matrix[0]?.[colIndex] ?? '';
    this.startEditing(0, colIndex, rawHeader);
  }

  protected onDraftInput(event: Event): void {
    this.draftValue.set((event.target as HTMLInputElement).value);
  }

  protected commitEdit(row: number, col: number): void {
    if (!this.isEditing(row, col)) {
      return;
    }
    this.workbook.updateCell(row, col, this.draftValue());
    this.editingCell.set(null);
  }

  protected cancelEdit(): void {
    this.editingCell.set(null);
  }

  protected onInputKeydown(event: KeyboardEvent, row: number, col: number): void {
    if (event.key === 'Enter') {
      event.preventDefault();
      this.commitEdit(row, col);
    } else if (event.key === 'Escape') {
      event.preventDefault();
      this.cancelEdit();
    }
  }

  protected getSortIndicator(colIndex: number): string {
    const sort = this.workbook.sortState();
    if (!sort || sort.colIndex !== colIndex) {
      return '↕';
    }
    return sort.direction === 'asc' ? '↑ A-Z' : '↓ Z-A';
  }

  protected isSortedCol(colIndex: number): boolean {
    return this.workbook.sortState()?.colIndex === colIndex;
  }

  protected isNumeric(value: CellValue): boolean {
    return typeof value === 'number';
  }

  protected formatCell(value: CellValue): string {
    return value === undefined || value === null ? '' : String(value);
  }
}
