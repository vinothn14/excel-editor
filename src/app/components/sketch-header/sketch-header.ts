import { Component, ElementRef, inject, signal, viewChild } from '@angular/core';
import { ExcelWorkbookService } from '../../services/excel-workbook.service';

@Component({
  selector: 'app-sketch-header',
  imports: [],
  templateUrl: './sketch-header.html',
  styleUrl: './sketch-header.scss',
  host: {
    '(document:keydown.escape)': 'onEscapeKey()',
  },
})
export class SketchHeader {
  protected readonly workbook = inject(ExcelWorkbookService);
  protected readonly showExitConfirm = signal(false);
  private readonly fileInput = viewChild<ElementRef<HTMLInputElement>>('headerFileInput');

  protected openFilePicker(): void {
    this.fileInput()?.nativeElement.click();
  }

  protected async onFileSelected(event: Event): Promise<void> {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    if (file) {
      await this.workbook.loadFromFile(file);
    }
    input.value = '';
  }

  protected onLoadSample(): void {
    this.workbook.loadSampleWorkbook();
  }

  protected onExport(): void {
    this.workbook.exportWorkbook();
  }

  protected openExitConfirm(): void {
    this.showExitConfirm.set(true);
  }

  protected cancelExit(): void {
    this.showExitConfirm.set(false);
  }

  protected confirmExit(): void {
    this.showExitConfirm.set(false);
    this.workbook.resetWorkbook();
  }

  protected onBackdropClick(event: MouseEvent): void {
    if (event.target === event.currentTarget) {
      this.cancelExit();
    }
  }

  protected onEscapeKey(): void {
    if (this.showExitConfirm()) {
      this.cancelExit();
    }
  }
}
