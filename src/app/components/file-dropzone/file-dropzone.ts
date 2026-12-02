import { Component, ElementRef, inject, signal, viewChild } from '@angular/core';
import { ExcelWorkbookService } from '../../services/excel-workbook.service';

@Component({
  selector: 'app-file-dropzone',
  imports: [],
  templateUrl: './file-dropzone.html',
  styleUrl: './file-dropzone.scss',
})
export class FileDropzone {
  protected readonly workbook = inject(ExcelWorkbookService);
  protected readonly isDragOver = signal(false);

  private readonly fileInput = viewChild<ElementRef<HTMLInputElement>>('fileInput');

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

  protected onDragOver(event: DragEvent): void {
    event.preventDefault();
    event.stopPropagation();
    this.isDragOver.set(true);
  }

  protected onDragLeave(event: DragEvent): void {
    event.preventDefault();
    event.stopPropagation();
    this.isDragOver.set(false);
  }

  protected async onDrop(event: DragEvent): Promise<void> {
    event.preventDefault();
    event.stopPropagation();
    this.isDragOver.set(false);

    const file = event.dataTransfer?.files?.[0];
    if (file) {
      await this.workbook.loadFromFile(file);
    }
  }

  protected onLoadSample(): void {
    this.workbook.loadSampleWorkbook();
  }
}
