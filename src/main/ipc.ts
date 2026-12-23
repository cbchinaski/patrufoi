import { registerAppIpc } from './ipc/app';
import { registerDocsIpc } from './ipc/docs';
import { registerPdfIpc } from './ipc/pdf';
import { registerSheetsIpc } from './ipc/sheets';
import { registerSlidesIpc } from './ipc/slides';

export function registerIpcHandlers(): void {
  registerAppIpc();
  registerDocsIpc();
  registerSlidesIpc();
  registerSheetsIpc();
  registerPdfIpc();
}
