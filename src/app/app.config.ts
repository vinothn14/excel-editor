import {
  ApplicationConfig,
  ErrorHandler,
  Injectable,
  inject,
  provideBrowserGlobalErrorListeners,
} from '@angular/core';
import { ExcelTelemetryService } from './services/excel-telemetry.service';

@Injectable()
class TelemetryErrorHandler implements ErrorHandler {
  private readonly telemetry = inject(ExcelTelemetryService);

  handleError(error: unknown): void {
    console.error(error);
    const message = error instanceof Error ? error.message : String(error ?? 'Unknown error');
    this.telemetry.send('client_error', 'excel-editor', message.slice(0, 120));
  }
}

export const appConfig: ApplicationConfig = {
  providers: [
    provideBrowserGlobalErrorListeners(),
    { provide: ErrorHandler, useClass: TelemetryErrorHandler },
  ],
};
