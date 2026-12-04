import { Component, OnInit, inject } from '@angular/core';
import { FileDropzone } from './components/file-dropzone/file-dropzone';
import { SheetTabs } from './components/sheet-tabs/sheet-tabs';
import { SketchHeader } from './components/sketch-header/sketch-header';
import { SpreadsheetGrid } from './components/spreadsheet-grid/spreadsheet-grid';
import { ExcelTelemetryService } from './services/excel-telemetry.service';
import { ExcelWorkbookService } from './services/excel-workbook.service';

@Component({
  imports: [SketchHeader, FileDropzone, SheetTabs, SpreadsheetGrid],
  selector: 'app-root',
  styleUrl: './app.scss',
  templateUrl: './app.html',
})
export class App implements OnInit {
  protected readonly workbook = inject(ExcelWorkbookService);
  private readonly telemetry = inject(ExcelTelemetryService);

  ngOnInit(): void {
    this.telemetry.trackAppOpen();
  }
}
