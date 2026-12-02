import { TestBed } from '@angular/core/testing';
import { App } from './app';

describe('App', () => {
  beforeEach(async () => {
    await TestBed.configureTestingModule({
      imports: [App],
    }).compileComponents();
  });

  it('should create the app and render the dropzone initially', async () => {
    const fixture = TestBed.createComponent(App);
    await fixture.whenStable();
    const compiled = fixture.nativeElement as HTMLElement;

    expect(compiled.querySelector('h1')?.textContent).toContain('SketchSheet');
    expect(compiled.textContent).toContain('Drop your spreadsheet onto the sketchpad!');
  });

  it('should load the sample sketchbook, switch sheets, and track inline edits', async () => {
    const fixture = TestBed.createComponent(App);
    await fixture.whenStable();
    const compiled = fixture.nativeElement as HTMLElement;

    const sampleBtn = Array.from(compiled.querySelectorAll('button')).find((btn) =>
      btn.textContent?.includes('Load Sample Sketchbook (.xlsx)'),
    );
    expect(sampleBtn).toBeTruthy();
    sampleBtn!.click();
    await fixture.whenStable();

    // Multi-sheet tabs rendered
    const tabs = Array.from(compiled.querySelectorAll('[role="tab"]')).map((el) =>
      el.textContent?.trim(),
    );
    expect(tabs).toEqual(['Sprint Tasks', 'Budget Tracker']);

    // Click first cell to edit inline
    const firstCell = compiled.querySelector('td.data-cell') as HTMLElement;
    expect(firstCell).toBeTruthy();
    firstCell.click();
    await fixture.whenStable();

    const editor = compiled.querySelector('td.data-cell input.cell-editor') as HTMLInputElement;
    expect(editor).toBeTruthy();
    editor.value = 'SK-999';
    editor.dispatchEvent(new Event('input'));
    editor.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' }));
    await fixture.whenStable();

    expect(compiled.querySelector('[data-testid="dirty-badge"]')?.textContent).toContain(
      '1 unsaved edit',
    );
  });

  it('should hide sample loader when a workbook is active and confirm before exiting', async () => {
    const fixture = TestBed.createComponent(App);
    await fixture.whenStable();
    const compiled = fixture.nativeElement as HTMLElement;

    const findButton = (text: string) =>
      Array.from(compiled.querySelectorAll('button')).find((btn) =>
        btn.textContent?.includes(text),
      );

    // Load sample workbook
    findButton('Load Sample Sketchbook (.xlsx)')!.click();
    await fixture.whenStable();

    // Sample loader button is hidden while workbook is active
    expect(findButton('Load Sample Sketchbook (.xlsx)')).toBeUndefined();
    expect(findButton('Open File')).toBeTruthy();
    expect(findButton('Export Updated .xlsx')).toBeTruthy();

    // Clicking Exit opens confirmation modal without clearing workbook
    findButton('Exit')!.click();
    await fixture.whenStable();

    const dialog = compiled.querySelector('[role="dialog"]');
    expect(dialog?.textContent).toContain('Exit Sketchbook?');
    expect(compiled.querySelectorAll('[role="tab"]').length).toBe(2);

    // Cancel preserves workbook
    findButton('Cancel')!.click();
    await fixture.whenStable();
    expect(compiled.querySelector('[role="dialog"]')).toBeNull();
    expect(compiled.querySelectorAll('[role="tab"]').length).toBe(2);

    // Re-open and press Escape to close
    findButton('Exit')!.click();
    await fixture.whenStable();
    expect(compiled.querySelector('[role="dialog"]')).toBeTruthy();
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
    await fixture.whenStable();
    expect(compiled.querySelector('[role="dialog"]')).toBeNull();

    // Re-open and confirm exit
    findButton('Exit')!.click();
    await fixture.whenStable();
    findButton('Yes, Exit')!.click();
    await fixture.whenStable();

    expect(compiled.querySelector('[role="dialog"]')).toBeNull();
    expect(compiled.textContent).toContain('Drop your spreadsheet onto the sketchpad!');
    expect(findButton('Load Sample Sketchbook (.xlsx)')).toBeTruthy();
  });
});
