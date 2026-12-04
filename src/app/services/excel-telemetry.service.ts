import { Injectable } from '@angular/core';
import { environment } from '../../environments/environment';

export interface TelemetryEventPayload {
  kind: 'event';
  event_type: string;
  path: string;
  referrer?: string;
}

/**
 * Lightweight, non-blocking client-side telemetry service that sends
 * anonymized usage beacons to the portfolio telemetry endpoint.
 */
@Injectable({ providedIn: 'root' })
export class ExcelTelemetryService {
  /** Sends a fire-and-forget telemetry event if `telemetryApiUrl` is configured. */
  send(eventType: string, path: string, referrer?: string): void {
    const endpoint = environment.telemetryApiUrl;
    if (!endpoint) {
      return;
    }

    const payload: TelemetryEventPayload = {
      kind: 'event',
      event_type: eventType,
      path,
      ...(referrer !== undefined ? { referrer } : {}),
    };

    try {
      void fetch(endpoint, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload),
        keepalive: true,
      }).catch(() => {
        // Swallow network errors so telemetry never impacts app behavior.
      });
    } catch {
      // Swallow synchronous errors (e.g. unavailable fetch in restricted environments).
    }
  }

  /** Tracks initial app load once when the root component initializes. */
  trackAppOpen(): void {
    let referrer = 'direct';
    if (typeof document !== 'undefined' && document.referrer) {
      try {
        referrer = new URL(document.referrer).hostname || 'direct';
      } catch {
        referrer = 'direct';
      }
    }
    this.send('pageview', 'excel-editor', referrer);
  }

  /** Tracks workbook parsing/loading with anonymized structural counts only. */
  trackWorkbookLoaded(
    fileExtension: string,
    rowCount: number,
    colCount: number,
    sheetCount: number,
  ): void {
    const ext = fileExtension.trim().toLowerCase() || 'unknown';
    this.send(
      'excel_import',
      `excel-editor:${ext}`,
      `rows:${rowCount}|cols:${colCount}|sheets:${sheetCount}`,
    );
  }

  /** Tracks feature actions such as chart generation or workbook exports. */
  trackFeatureAction(action: string): void {
    this.send('excel_action', `excel-editor:${action}`);
  }
}
