import { Component, ElementRef, inject, viewChild } from '@angular/core';
import { ExcelWorkbookService } from '../../services/excel-workbook.service';

@Component({
  selector: 'app-sketch-header',
  imports: [],
  templateUrl: './sketch-header.html',
  styleUrl: './sketch-header.scss',
})
export class SketchHeader {
  protected readonly workbook = inject(ExcelWorkbookService);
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

  protected onCloseWorkbook(): void {
    this.workbook.resetWorkbook();
  }
}
