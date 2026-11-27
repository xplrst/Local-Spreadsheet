import { Router, Request, Response } from 'express';
import multer from 'multer';
import { db, SheetPayload } from './database';
import {
    importBufferToWorkbookData,
    exportWorkbookData,
    ExportFormat,
    UniverWorkbookSnapshot,
} from './exchange';

export const router = Router();

const upload = multer({
    storage: multer.memoryStorage(),
    limits: { fileSize: 25 * 1024 * 1024 }, // 25 MB max upload
});

function getErrorMessage(error: unknown, fallback: string): string {
    return error instanceof Error ? error.message : fallback;
}

// GET all spreadsheets (metadata only)
router.get('/sheets', (_req: Request, res: Response) => {
    try {
        const stmt = db.prepare('SELECT id, name, updated_at FROM spreadsheets ORDER BY updated_at DESC');
        const sheets = stmt.all();
        res.json(sheets);
    } catch (error: unknown) {
        res.status(500).json({ error: getErrorMessage(error, 'Failed to fetch spreadsheets.') });
    }
});

// POST import spreadsheet (.xlsx, .csv, .tsv, .json)
router.post('/sheets/import', upload.single('file'), async (req: Request, res: Response) => {
    try {
        if (!req.file) {
            return res.status(400).json({ error: 'No file uploaded.' });
        }

        const customName = typeof req.body?.name === 'string' ? req.body.name : undefined;
        const snapshot = await importBufferToWorkbookData(
            req.file.buffer,
            req.file.originalname,
            customName
        );

        const stmt = db.prepare(`
            INSERT INTO spreadsheets (id, name, workbook_snapshot, updated_at)
            VALUES (?, ?, ?, CURRENT_TIMESTAMP)
        `);
        stmt.run(snapshot.id, snapshot.name, JSON.stringify(snapshot));

        res.json({
            id: snapshot.id,
            name: snapshot.name,
            sheetCount: snapshot.sheetOrder.length,
        });
    } catch (error: unknown) {
        res.status(400).json({ error: getErrorMessage(error, 'Failed to import file.') });
    }
});

// GET export spreadsheet (?format=xlsx|csv|tsv|json&sheetId=...)
router.get('/sheets/:id/export', async (req: Request, res: Response) => {
    try {
        const id = String(req.params.id);
        const formatParam = String(req.query.format || 'xlsx').toLowerCase();
        const allowedFormats: ExportFormat[] = ['xlsx', 'csv', 'tsv', 'json'];
        if (!allowedFormats.includes(formatParam as ExportFormat)) {
            return res.status(400).json({ error: `Invalid format "${formatParam}".` });
        }
        const format = formatParam as ExportFormat;
        const sheetId = typeof req.query.sheetId === 'string' ? req.query.sheetId : undefined;

        const stmt = db.prepare('SELECT * FROM spreadsheets WHERE id = ?');
        const row = stmt.get(id) as SheetPayload | undefined;
        if (!row) {
            return res.status(404).json({ error: 'Spreadsheet not found' });
        }

        const snapshot = JSON.parse(row.workbook_snapshot) as UniverWorkbookSnapshot;
        const result = await exportWorkbookData(snapshot, format, sheetId);

        const safeBaseName = String(row.name || 'spreadsheet')
            .replace(/[^a-zA-Z0-9._-\s]/g, '_')
            .trim() || 'spreadsheet';
        const filename = `${safeBaseName}.${result.extension}`;

        res.setHeader('Content-Type', result.mimeType);
        res.setHeader(
            'Content-Disposition',
            `attachment; filename="${encodeURIComponent(filename)}"; filename*=UTF-8''${encodeURIComponent(filename)}`
        );
        res.send(result.buffer);
    } catch (error: unknown) {
        res.status(500).json({ error: getErrorMessage(error, 'Failed to export spreadsheet.') });
    }
});

// GET single sheet structure
router.get('/sheets/:id', (req: Request, res: Response) => {
    try {
        const stmt = db.prepare('SELECT * FROM spreadsheets WHERE id = ?');
        const sheet = stmt.get(req.params.id) as SheetPayload | undefined;
        if (!sheet) {
            return res.status(404).json({ error: 'Spreadsheet not found' });
        }
        res.json({
            ...sheet,
            workbook_snapshot: JSON.parse(sheet.workbook_snapshot) as UniverWorkbookSnapshot
        });
    } catch (error: unknown) {
        res.status(500).json({ error: getErrorMessage(error, 'Failed to fetch spreadsheet.') });
    }
});

// POST / UPSERT active sheet document structure
router.post('/sheets/:id', (req: Request, res: Response) => {
    try {
        const { id } = req.params;
        const body = req.body as { name?: unknown; workbook_snapshot?: unknown };
        const name = typeof body?.name === 'string' ? body.name : '';
        const workbook_snapshot = body?.workbook_snapshot;

        if (!name || !workbook_snapshot || typeof workbook_snapshot !== 'object') {
            return res.status(400).json({ error: 'Missing payload requirements (name or workbook_snapshot).' });
        }

        const stmt = db.prepare(`
            INSERT INTO spreadsheets (id, name, workbook_snapshot, updated_at)
            VALUES (?, ?, ?, CURRENT_TIMESTAMP)
            ON CONFLICT(id) DO UPDATE SET
                name = excluded.name,
                workbook_snapshot = excluded.workbook_snapshot,
                updated_at = CURRENT_TIMESTAMP
        `);
        
        stmt.run(id, name, JSON.stringify(workbook_snapshot));
        res.json({ success: true, id });
    } catch (error: unknown) {
        res.status(500).json({ error: getErrorMessage(error, 'Failed to save spreadsheet.') });
    }
});

// DELETE single sheet
router.delete('/sheets/:id', (req: Request, res: Response) => {
    try {
        const { id } = req.params;
        const stmt = db.prepare('DELETE FROM spreadsheets WHERE id = ?');
        const info = stmt.run(id);
        if (info.changes === 0) {
            return res.status(404).json({ error: 'Spreadsheet not found' });
        }
        res.json({ success: true });
    } catch (error: unknown) {
        res.status(500).json({ error: getErrorMessage(error, 'Failed to delete spreadsheet.') });
    }
});
