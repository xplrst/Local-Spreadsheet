import { SpreadsheetMetadata, SpreadsheetData, WorkbookSnapshot } from './types';

const BASE_URL = '/api';

export async function getSheetsList(): Promise<SpreadsheetMetadata[]> {
  const res = await fetch(`${BASE_URL}/sheets`);
  if (!res.ok) throw new Error('Failed to fetch spreadsheet list');
  return (await res.json()) as SpreadsheetMetadata[];
}

export async function getSheet(id: string): Promise<SpreadsheetData | null> {
  const res = await fetch(`${BASE_URL}/sheets/${encodeURIComponent(id)}`);
  if (!res.ok) {
    if (res.status === 404) return null;
    throw new Error(`Failed to fetch spreadsheet ${id}`);
  }
  return (await res.json()) as SpreadsheetData;
}

export async function saveSheet(
  id: string,
  name: string,
  snapshot: WorkbookSnapshot
): Promise<{ success: boolean; id: string }> {
  const res = await fetch(`${BASE_URL}/sheets/${encodeURIComponent(id)}`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ name, workbook_snapshot: snapshot }),
  });
  if (!res.ok) throw new Error(`Failed to save spreadsheet ${id}`);
  return (await res.json()) as { success: boolean; id: string };
}

export async function deleteSheet(id: string): Promise<{ success: boolean }> {
  const res = await fetch(`${BASE_URL}/sheets/${encodeURIComponent(id)}`, {
    method: 'DELETE',
  });
  if (!res.ok) throw new Error(`Failed to delete spreadsheet ${id}`);
  return (await res.json()) as { success: boolean };
}

export type ExportFormat = 'xlsx' | 'csv' | 'tsv' | 'json';

export async function importSheetFile(
  file: File,
  name?: string
): Promise<{ id: string; name: string; sheetCount: number }> {
  const formData = new FormData();
  formData.append('file', file);
  if (name && name.trim()) {
    formData.append('name', name.trim());
  }

  const res = await fetch(`${BASE_URL}/sheets/import`, {
    method: 'POST',
    body: formData,
  });

  if (!res.ok) {
    const errBody = (await res.json().catch(() => ({}))) as { error?: string };
    throw new Error(errBody.error || 'Failed to import spreadsheet file');
  }
  return (await res.json()) as { id: string; name: string; sheetCount: number };
}

export async function exportSheetFile(
  id: string,
  format: ExportFormat,
  baseName: string,
  sheetId?: string
): Promise<void> {
  const params = new URLSearchParams({ format });
  if (sheetId) params.set('sheetId', sheetId);

  const res = await fetch(`${BASE_URL}/sheets/${encodeURIComponent(id)}/export?${params.toString()}`);
  if (!res.ok) {
    const errBody = (await res.json().catch(() => ({}))) as { error?: string };
    throw new Error(errBody.error || 'Failed to export spreadsheet');
  }

  const blob = await res.blob();
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const safeBase = baseName.replace(/[^a-zA-Z0-9._-\s]/g, '_').trim() || 'spreadsheet';
  a.href = url;
  a.download = `${safeBase}.${format}`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}
