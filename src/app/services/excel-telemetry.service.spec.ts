import { TestBed } from '@angular/core/testing';
import { vi } from 'vitest';
import { environment } from '../../environments/environment';
import { ExcelTelemetryService } from './excel-telemetry.service';

describe('ExcelTelemetryService', () => {
  let service: ExcelTelemetryService;
  const originalUrl = environment.telemetryApiUrl;

  beforeEach(() => {
    TestBed.configureTestingModule({});
    service = TestBed.inject(ExcelTelemetryService);
  });

  afterEach(() => {
    environment.telemetryApiUrl = originalUrl;
    vi.restoreAllMocks();
  });

  it('is a no-op when telemetryApiUrl is empty', () => {
    environment.telemetryApiUrl = '';
    const fetchSpy = vi.spyOn(globalThis, 'fetch');

    service.send('pageview', 'excel-editor', 'direct');
    expect(fetchSpy).not.toHaveBeenCalled();
  });

  it('posts the expected payload with keepalive when telemetryApiUrl is set', () => {
    environment.telemetryApiUrl = 'https://example.test/api/telemetry';
    const fetchSpy = vi
      .spyOn(globalThis, 'fetch')
      .mockResolvedValue(new Response(null, { status: 204 }));

    service.trackWorkbookLoaded('xlsx', 12, 5, 2);

    expect(fetchSpy).toHaveBeenCalledTimes(1);
    expect(fetchSpy).toHaveBeenCalledWith('https://example.test/api/telemetry', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        kind: 'event',
        event_type: 'excel_import',
        path: 'excel-editor:xlsx',
        referrer: 'rows:12|cols:5|sheets:2',
      }),
      keepalive: true,
    });
  });

  it('tracks app open and feature actions without throwing on fetch rejection', () => {
    environment.telemetryApiUrl = 'https://example.test/api/telemetry';
    const fetchSpy = vi
      .spyOn(globalThis, 'fetch')
      .mockRejectedValue(new Error('Network offline'));

    expect(() => service.trackAppOpen()).not.toThrow();
    expect(() => service.trackFeatureAction('export_xlsx')).not.toThrow();
    expect(fetchSpy).toHaveBeenCalledTimes(2);
  });
});
