export interface SpreadsheetMetadata {
  id: string;
  name: string;
  updated_at: string;
}

export interface SpreadsheetData extends SpreadsheetMetadata {
  workbook_snapshot: any;
}
