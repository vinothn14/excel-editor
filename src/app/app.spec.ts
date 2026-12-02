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
});
