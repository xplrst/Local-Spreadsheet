import type { IWorkbookData } from '@univerjs/core';

export type WorkbookSnapshot = Partial<IWorkbookData>;

export interface SpreadsheetMetadata {
  id: string;
  name: string;
  updated_at: string;
}

export interface SpreadsheetData extends SpreadsheetMetadata {
  workbook_snapshot: WorkbookSnapshot;
}
