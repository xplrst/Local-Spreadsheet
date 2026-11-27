import Database from 'better-sqlite3';
import path from 'path';
import fs from 'fs';

const dataDir = path.join(process.cwd(), 'data');
if (!fs.existsSync(dataDir)) {
    fs.mkdirSync(dataDir);
}

const dbPath = path.join(dataDir, 'app.db');
export const db = new Database(dbPath);

// Enable WAL mode to prevent local IO blocking
db.pragma('journal_mode = WAL');

// Initialize Single-User Spreadsheet Schema
db.exec(`
  CREATE TABLE IF NOT EXISTS spreadsheets (
    id TEXT PRIMARY KEY,
    name TEXT NOT NULL,
    updated_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    workbook_snapshot TEXT NOT NULL
  )
`);

export interface SheetMetadata {
    id: string;
    name: string;
    updated_at: string;
}

export interface SheetPayload extends SheetMetadata {
    workbook_snapshot: string;
}
