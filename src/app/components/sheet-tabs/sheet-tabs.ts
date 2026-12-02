import { Component, inject } from '@angular/core';
import { ExcelWorkbookService } from '../../services/excel-workbook.service';

const TAB_TONES = ['yellow', 'mint', 'blue', 'coral'] as const;

@Component({
  selector: 'app-sheet-tabs',
  imports: [],
  templateUrl: './sheet-tabs.html',
  styleUrl: './sheet-tabs.scss',
})
export class SheetTabs {
  protected readonly workbook = inject(ExcelWorkbookService);

  protected getTabTone(index: number): string {
    return TAB_TONES[index % TAB_TONES.length];
  }

  protected onSelectSheet(name: string): void {
    this.workbook.selectSheet(name);
  }

  protected onAddSheet(): void {
    this.workbook.addSheet();
  }

  protected onDeleteSheet(event: Event, name: string): void {
    event.stopPropagation();
    this.workbook.deleteSheet(name);
  }
}
