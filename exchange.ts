import ExcelJS from 'exceljs';
import Papa from 'papaparse';
import crypto from 'crypto';

export type ExportFormat = 'xlsx' | 'csv' | 'tsv' | 'json';

export interface UniverWorkbookSnapshot {
  id: string;
  name: string;
  appVersion?: string;
  locale?: string;
  styles: Record<string, any>;
  sheetOrder: string[];
  sheets: Record<string, any>;
  resources?: Array<{ name: string; data: string }>;
}

const EXCEL_THEME_COLORS: Record<number, string> = {
  0: '#FFFFFF',
  1: '#000000',
  2: '#E7E6E6',
  3: '#44546A',
  4: '#4472C4',
  5: '#ED7D31',
  6: '#A5A5A5',
  7: '#FFC000',
  8: '#5B9BD5',
  9: '#70AD47',
};

function normalizeColor(color?: Partial<ExcelJS.Color>): string | undefined {
  if (!color) return undefined;
  if (color.argb) {
    const hex = color.argb.trim();
    if (hex.length === 8) {
      return `#${hex.slice(2).toUpperCase()}`;
    }
    if (hex.length === 6) {
      return `#${hex.toUpperCase()}`;
    }
  }
  if (typeof color.theme === 'number' && EXCEL_THEME_COLORS[color.theme]) {
    return EXCEL_THEME_COLORS[color.theme];
  }
  return undefined;
}

function toExcelArgb(rgb?: string | null): string | undefined {
  if (!rgb) return undefined;
  const cleaned = rgb.trim();
  if (cleaned.startsWith('#')) {
    const hex = cleaned.slice(1);
    if (hex.length === 6) return `FF${hex.toUpperCase()}`;
    if (hex.length === 8) return hex.toUpperCase();
    if (hex.length === 3) {
      const expanded = hex.split('').map((c) => c + c).join('');
      return `FF${expanded.toUpperCase()}`;
    }
  }
  const rgbMatch = cleaned.match(/^rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
  if (rgbMatch) {
    const r = Number(rgbMatch[1]).toString(16).padStart(2, '0');
    const g = Number(rgbMatch[2]).toString(16).padStart(2, '0');
    const b = Number(rgbMatch[3]).toString(16).padStart(2, '0');
    return `FF${r}${g}${b}`.toUpperCase();
  }
  return undefined;
}

// Convert JS Date (UTC components) to Excel 1900-epoch serial number
function dateToExcelSerial(date: Date): number {
  const utcMs = Date.UTC(
    date.getUTCFullYear(),
    date.getUTCMonth(),
    date.getUTCDate(),
    date.getUTCHours(),
    date.getUTCMinutes(),
    date.getUTCSeconds(),
    date.getUTCMilliseconds()
  );
  const excelEpoch = Date.UTC(1899, 11, 30);
  return (utcMs - excelEpoch) / 86400000;
}

function excelSerialToDate(serial: number): Date {
  const excelEpoch = Date.UTC(1899, 11, 30);
  return new Date(Math.round(excelEpoch + serial * 86400000));
}

function isDateNumFmt(pattern?: string): boolean {
  if (!pattern) return false;
  const stripped = pattern.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '').toLowerCase();
  return /[ymdhis]/.test(stripped) && !/#|0\.0/.test(stripped);
}

function colLettersToIndex(letters: string): number {
  let idx = 0;
  for (let i = 0; i < letters.length; i++) {
    idx = idx * 26 + (letters.charCodeAt(i) - 64);
  }
  return idx - 1;
}

function parseA1Range(a1Range: string): {
  startRow: number;
  startColumn: number;
  endRow: number;
  endColumn: number;
} | null {
  const match = a1Range.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
  if (!match) return null;
  const startColumn = colLettersToIndex(match[1].toUpperCase());
  const startRow = parseInt(match[2], 10) - 1;
  const endColumn = colLettersToIndex(match[3].toUpperCase());
  const endRow = parseInt(match[4], 10) - 1;
  return { startRow, startColumn, endRow, endColumn };
}

function mapExcelBorderStyleToUniver(style?: ExcelJS.BorderStyle): number | undefined {
  switch (style) {
    case 'thin':
      return 1;
    case 'hair':
      return 2;
    case 'dotted':
      return 3;
    case 'dashed':
      return 4;
    case 'dashDot':
      return 5;
    case 'dashDotDot':
      return 6;
    case 'double':
      return 7;
    case 'medium':
      return 8;
    case 'mediumDashed':
      return 9;
    case 'mediumDashDot':
      return 10;
    case 'mediumDashDotDot':
      return 11;
    case 'slantDashDot':
      return 12;
    case 'thick':
      return 13;
    default:
      return undefined;
  }
}

function mapUniverBorderStyleToExcel(style?: number): ExcelJS.BorderStyle | undefined {
  switch (style) {
    case 1:
      return 'thin';
    case 2:
      return 'hair';
    case 3:
      return 'dotted';
    case 4:
      return 'dashed';
    case 5:
      return 'dashDot';
    case 6:
      return 'dashDotDot';
    case 7:
      return 'double';
    case 8:
      return 'medium';
    case 9:
      return 'mediumDashed';
    case 10:
      return 'mediumDashDot';
    case 11:
      return 'mediumDashDotDot';
    case 12:
      return 'slantDashDot';
    case 13:
      return 'thick';
    default:
      return undefined;
  }
}

function mapExcelHAlign(align?: ExcelJS.Alignment['horizontal']): number | undefined {
  switch (align) {
    case 'left':
      return 1;
    case 'center':
      return 2;
    case 'right':
      return 3;
    case 'justify':
      return 4;
    case 'distributed':
      return 6;
    default:
      return undefined;
  }
}

function mapUniverHAlign(ht?: number): ExcelJS.Alignment['horizontal'] | undefined {
  switch (ht) {
    case 1:
      return 'left';
    case 2:
      return 'center';
    case 3:
      return 'right';
    case 4:
    case 5:
      return 'justify';
    case 6:
      return 'distributed';
    default:
      return undefined;
  }
}

function mapExcelVAlign(align?: ExcelJS.Alignment['vertical']): number | undefined {
  switch (align) {
    case 'top':
      return 1;
    case 'middle':
      return 2;
    case 'bottom':
      return 3;
    default:
      return undefined;
  }
}

function mapUniverVAlign(vt?: number): ExcelJS.Alignment['vertical'] | undefined {
  switch (vt) {
    case 1:
      return 'top';
    case 2:
      return 'middle';
    case 3:
      return 'bottom';
    default:
      return undefined;
  }
}

function extractExcelCellStyle(cell: ExcelJS.Cell, forceDateFmt?: boolean): Record<string, any> | null {
  const style: Record<string, any> = {};

  if (cell.font) {
    if (cell.font.name) style.ff = cell.font.name;
    if (typeof cell.font.size === 'number') style.fs = cell.font.size;
    if (cell.font.bold) style.bl = 1;
    if (cell.font.italic) style.it = 1;
    if (cell.font.underline) style.ul = { s: 1 };
    if (cell.font.strike) style.st = { s: 1 };
    const fg = normalizeColor(cell.font.color);
    if (fg) style.cl = { rgb: fg };
  }

  if (cell.fill && cell.fill.type === 'pattern' && cell.fill.pattern !== 'none') {
    const bg = normalizeColor(cell.fill.fgColor);
    if (bg) style.bg = { rgb: bg };
  }

  if (cell.border) {
    const bd: Record<string, any> = {};
    const sides: Array<['top' | 'right' | 'bottom' | 'left', 't' | 'r' | 'b' | 'l']> = [
      ['top', 't'],
      ['right', 'r'],
      ['bottom', 'b'],
      ['left', 'l'],
    ];
    for (const [excelSide, univerSide] of sides) {
      const borderEdge = cell.border[excelSide];
      const mapped = mapExcelBorderStyleToUniver(borderEdge?.style);
      if (mapped) {
        bd[univerSide] = {
          s: mapped,
          cl: { rgb: normalizeColor(borderEdge?.color) || '#000000' },
        };
      }
    }
    if (Object.keys(bd).length > 0) style.bd = bd;
  }

  if (cell.alignment) {
    const ht = mapExcelHAlign(cell.alignment.horizontal);
    const vt = mapExcelVAlign(cell.alignment.vertical);
    if (ht) style.ht = ht;
    if (vt) style.vt = vt;
    if (cell.alignment.wrapText) style.tb = 3; // WrapStrategy.WRAP
  }

  if (cell.numFmt && cell.numFmt !== 'General') {
    style.n = { pattern: cell.numFmt };
  } else if (forceDateFmt) {
    style.n = { pattern: 'yyyy-mm-dd' };
  }

  return Object.keys(style).length > 0 ? style : null;
}

class StyleDeduplicator {
  private hashToId = new Map<string, string>();
  public styles: Record<string, any> = {};
  private counter = 1;

  register(styleObj: Record<string, any> | null): string | undefined {
    if (!styleObj || Object.keys(styleObj).length === 0) return undefined;
    const key = JSON.stringify(styleObj);
    const existing = this.hashToId.get(key);
    if (existing) return existing;
    const id = `s_${this.counter++}`;
    this.hashToId.set(key, id);
    this.styles[id] = styleObj;
    return id;
  }
}

function getUniverCellPlainValue(cell: any): string | number | boolean | null {
  if (!cell) return null;
  if (cell.v !== undefined && cell.v !== null) return cell.v;
  if (cell.p?.body?.dataStream) {
    return String(cell.p.body.dataStream).replace(/\r\n$/, '').replace(/\r/g, '\n');
  }
  return null;
}

function resolveUniverStyle(
  styleRef: any,
  workbookStyles: Record<string, any>
): Record<string, any> | null {
  if (!styleRef) return null;
  if (typeof styleRef === 'string') {
    return workbookStyles[styleRef] || null;
  }
  if (typeof styleRef === 'object') {
    return styleRef;
  }
  return null;
}

export async function importBufferToWorkbookData(
  buffer: Buffer,
  originalFilename: string,
  customTitle?: string
): Promise<UniverWorkbookSnapshot> {
  const ext = originalFilename.split('.').pop()?.toLowerCase() || '';
  const baseName =
    customTitle?.trim() ||
    originalFilename.replace(/\.[^/.]+$/, '').trim() ||
    'Imported Spreadsheet';
  const id = `sheet_${Date.now()}_${crypto.randomBytes(2).toString('hex')}`;

  if (ext === 'xlsx' || ext === 'xlsm') {
    return importXlsxBuffer(buffer, id, baseName);
  }

  if (ext === 'csv' || ext === 'tsv' || ext === 'txt') {
    const text = buffer.toString('utf8').replace(/^\uFEFF/, '');
    return importDelimitedText(text, id, baseName, ext === 'tsv' ? '\t' : undefined);
  }

  if (ext === 'json') {
    const raw = JSON.parse(buffer.toString('utf8'));
    return importJsonData(raw, id, baseName);
  }

  throw new Error(
    `Unsupported file format ".${ext}". Supported formats: .xlsx, .csv, .tsv, .json`
  );
}

async function importXlsxBuffer(
  buffer: Buffer,
  workbookId: string,
  workbookName: string
): Promise<UniverWorkbookSnapshot> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer as any);

  const stylePool = new StyleDeduplicator();
  const sheetOrder: string[] = [];
  const sheets: Record<string, any> = {};

  workbook.worksheets.forEach((ws, wsIdx) => {
    const sheetId = `sheet-${String(wsIdx + 1).padStart(2, '0')}`;
    sheetOrder.push(sheetId);

    const cellData: Record<string, Record<string, any>> = {};
    const rowData: Record<string, any> = {};
    const columnData: Record<string, any> = {};
    let maxRow = 0;
    let maxCol = 0;

    // Column widths & hidden state
    ws.columns?.forEach((col, cIdx) => {
      const colObj: Record<string, any> = {};
      if (typeof col.width === 'number' && col.width > 0) {
        colObj.w = Math.max(24, Math.round(col.width * 7.5 + 5));
      }
      if (col.hidden) {
        colObj.hd = 1;
      }
      if (Object.keys(colObj).length > 0) {
        columnData[String(cIdx)] = colObj;
      }
    });

    ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      const rIdx = rowNumber - 1;
      if (rIdx > maxRow) maxRow = rIdx;

      const rowObj: Record<string, any> = {};
      if (typeof row.height === 'number' && row.height > 0) {
        rowObj.h = Math.max(16, Math.round((row.height * 4) / 3));
      }
      if (row.hidden) {
        rowObj.hd = 1;
      }
      if (Object.keys(rowObj).length > 0) {
        rowData[String(rIdx)] = rowObj;
      }

      row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
        const cIdx = colNumber - 1;
        if (cIdx > maxCol) maxCol = cIdx;

        // Skip slave cells in merged ranges that hold no separate value
        if (cell.isMerged && cell.master !== cell) {
          const slaveStyle = extractExcelCellStyle(cell);
          const slaveStyleId = stylePool.register(slaveStyle);
          if (slaveStyleId) {
            if (!cellData[String(rIdx)]) cellData[String(rIdx)] = {};
            cellData[String(rIdx)][String(cIdx)] = { s: slaveStyleId };
          }
          return;
        }

        const univerCell: Record<string, any> = {};
        let isDateValue = false;
        const val = cell.value;

        if (val instanceof Date) {
          univerCell.v = dateToExcelSerial(val);
          univerCell.t = 2;
          isDateValue = true;
        } else if (typeof val === 'number') {
          univerCell.v = val;
          univerCell.t = 2;
        } else if (typeof val === 'boolean') {
          univerCell.v = val;
          univerCell.t = 3;
        } else if (typeof val === 'string') {
          univerCell.v = val;
          univerCell.t = 1;
        } else if (val && typeof val === 'object') {
          if ('formula' in val || 'sharedFormula' in val) {
            const formulaStr = cell.formula || (val as ExcelJS.CellFormulaValue).formula;
            if (formulaStr) {
              univerCell.f = formulaStr.startsWith('=') ? formulaStr : `=${formulaStr}`;
            }
            const res = (val as ExcelJS.CellFormulaValue).result;
            if (res instanceof Date) {
              univerCell.v = dateToExcelSerial(res);
              univerCell.t = 2;
              isDateValue = true;
            } else if (typeof res === 'number') {
              univerCell.v = res;
              univerCell.t = 2;
            } else if (typeof res === 'boolean') {
              univerCell.v = res;
              univerCell.t = 3;
            } else if (typeof res === 'string') {
              univerCell.v = res;
              univerCell.t = 1;
            } else if (res && typeof res === 'object' && 'error' in res) {
              univerCell.v = String(res.error);
              univerCell.t = 1;
            }
          } else if ('richText' in val && Array.isArray(val.richText)) {
            univerCell.v = val.richText.map((rt) => rt.text).join('');
            univerCell.t = 1;
          } else if ('hyperlink' in val) {
            const hlVal = val as ExcelJS.CellHyperlinkValue;
            univerCell.v =
              typeof hlVal.text === 'object' && hlVal.text && 'richText' in (hlVal.text as any)
                ? (hlVal.text as any).richText.map((rt: any) => rt.text).join('')
                : String(hlVal.text ?? hlVal.hyperlink);
            univerCell.t = 1;
          } else if ('error' in val) {
            univerCell.v = String((val as ExcelJS.CellErrorValue).error);
            univerCell.t = 1;
          }
        }

        const style = extractExcelCellStyle(cell, isDateValue);
        const styleId = stylePool.register(style);
        if (styleId) {
          univerCell.s = styleId;
        }

        if (Object.keys(univerCell).length > 0) {
          if (!cellData[String(rIdx)]) cellData[String(rIdx)] = {};
          cellData[String(rIdx)][String(cIdx)] = univerCell;
        }
      });
    });

    // Merged ranges
    const mergeData: Array<{
      startRow: number;
      startColumn: number;
      endRow: number;
      endColumn: number;
    }> = [];
    const rawMerges: string[] = (ws as any).model?.merges || [];
    for (const rangeStr of rawMerges) {
      const parsed = parseA1Range(rangeStr);
      if (parsed) mergeData.push(parsed);
    }

    // Frozen panes
    let freeze = { xSplit: 0, ySplit: 0, startRow: 0, startColumn: 0 };
    const firstView = ws.views?.[0];
    if (firstView && firstView.state === 'frozen') {
      const xSplit = firstView.xSplit || 0;
      const ySplit = firstView.ySplit || 0;
      freeze = {
        xSplit,
        ySplit,
        startRow: ySplit,
        startColumn: xSplit,
      };
    }

    const rowCount = Math.max(60, maxRow + 20);
    const columnCount = Math.max(20, maxCol + 10);

    sheets[sheetId] = {
      id: sheetId,
      name: ws.name || `Sheet ${wsIdx + 1}`,
      tabColor: normalizeColor(ws.properties?.tabColor) || '',
      hidden: ws.state === 'hidden' || ws.state === 'veryHidden' ? 1 : 0,
      freeze,
      rowCount,
      columnCount,
      defaultColumnWidth: 88,
      defaultRowHeight: 24,
      mergeData,
      cellData,
      rowData,
      columnData,
      showGridlines: firstView?.showGridLines === false ? 0 : 1,
    };
  });

  if (sheetOrder.length === 0) {
    sheetOrder.push('sheet-01');
    sheets['sheet-01'] = {
      id: 'sheet-01',
      name: 'Sheet 1',
      rowCount: 60,
      columnCount: 20,
      cellData: {},
    };
  }

  return {
    id: workbookId,
    name: workbookName,
    sheetOrder,
    sheets,
    styles: stylePool.styles,
  };
}

function parseDelimitedValue(raw: string): { v: string | number | boolean; t: number } {
  const trimmed = raw.trim();
  if (trimmed === '') return { v: raw, t: 1 };

  const lower = trimmed.toLowerCase();
  if (lower === 'true') return { v: true, t: 3 };
  if (lower === 'false') return { v: false, t: 3 };

  // Preserve strings with leading zeros (e.g., ZIP codes "02139", IDs "0042")
  if (/^0\d+$/.test(trimmed)) {
    return { v: raw, t: 4 }; // FORCE_STRING
  }

  if (/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(trimmed)) {
    const num = Number(trimmed);
    if (Number.isFinite(num)) {
      return { v: num, t: 2 };
    }
  }

  return { v: raw, t: 1 };
}

function importDelimitedText(
  text: string,
  workbookId: string,
  workbookName: string,
  explicitDelimiter?: string
): UniverWorkbookSnapshot {
  const parsed = Papa.parse<string[]>(text, {
    delimiter: explicitDelimiter || '',
    skipEmptyLines: false,
  });

  const rows = parsed.data || [];
  // Trim trailing completely empty rows
  while (rows.length > 0 && rows[rows.length - 1].every((c) => c === '')) {
    rows.pop();
  }

  const cellData: Record<string, Record<string, any>> = {};
  let maxCol = 0;

  rows.forEach((row, rIdx) => {
    if (!Array.isArray(row)) return;
    if (row.length - 1 > maxCol) maxCol = row.length - 1;
    const rowCells: Record<string, any> = {};
    row.forEach((rawVal, cIdx) => {
      if (rawVal === undefined || rawVal === null || rawVal === '') return;
      const strVal = String(rawVal);
      if (strVal.startsWith('=')) {
        rowCells[String(cIdx)] = { f: strVal };
      } else {
        rowCells[String(cIdx)] = parseDelimitedValue(strVal);
      }
    });
    if (Object.keys(rowCells).length > 0) {
      cellData[String(rIdx)] = rowCells;
    }
  });

  return {
    id: workbookId,
    name: workbookName,
    styles: {},
    sheetOrder: ['sheet-01'],
    sheets: {
      'sheet-01': {
        id: 'sheet-01',
        name: workbookName.slice(0, 31) || 'Sheet 1',
        rowCount: Math.max(60, rows.length + 20),
        columnCount: Math.max(20, maxCol + 8),
        cellData,
      },
    },
  };
}

function importJsonData(
  raw: any,
  workbookId: string,
  workbookName: string
): UniverWorkbookSnapshot {
  // Case 1: Native Univer IWorkbookData snapshot
  if (raw && typeof raw === 'object' && !Array.isArray(raw) && raw.sheets && typeof raw.sheets === 'object') {
    const sheetIds = Object.keys(raw.sheets);
    return {
      ...raw,
      id: workbookId,
      name: workbookName || raw.name || 'Imported Workbook',
      styles: raw.styles || {},
      sheetOrder: Array.isArray(raw.sheetOrder) && raw.sheetOrder.length > 0 ? raw.sheetOrder : sheetIds,
    };
  }

  // Case 2: JSON Array of objects or 2D array
  if (Array.isArray(raw)) {
    const cellData: Record<string, Record<string, any>> = {};
    let maxCol = 0;

    if (raw.length > 0 && typeof raw[0] === 'object' && raw[0] !== null && !Array.isArray(raw[0])) {
      const headers = Array.from(
        raw.reduce<Set<string>>((set, item) => {
          if (item && typeof item === 'object') {
            Object.keys(item).forEach((k) => set.add(k));
          }
          return set;
        }, new Set<string>())
      );
      maxCol = Math.max(0, headers.length - 1);

      cellData['0'] = {};
      headers.forEach((h, cIdx) => {
        cellData['0'][String(cIdx)] = { v: h, t: 1 };
      });

      raw.forEach((item, rIdx) => {
        const rowCells: Record<string, any> = {};
        headers.forEach((h, cIdx) => {
          const val = item?.[h];
          if (val === undefined || val === null) return;
          if (typeof val === 'number') rowCells[String(cIdx)] = { v: val, t: 2 };
          else if (typeof val === 'boolean') rowCells[String(cIdx)] = { v: val, t: 3 };
          else if (typeof val === 'object') rowCells[String(cIdx)] = { v: JSON.stringify(val), t: 1 };
          else rowCells[String(cIdx)] = { v: String(val), t: 1 };
        });
        if (Object.keys(rowCells).length > 0) {
          cellData[String(rIdx + 1)] = rowCells;
        }
      });
    } else {
      raw.forEach((row, rIdx) => {
        if (!Array.isArray(row)) return;
        if (row.length - 1 > maxCol) maxCol = row.length - 1;
        const rowCells: Record<string, any> = {};
        row.forEach((val, cIdx) => {
          if (val === undefined || val === null) return;
          if (typeof val === 'number') rowCells[String(cIdx)] = { v: val, t: 2 };
          else if (typeof val === 'boolean') rowCells[String(cIdx)] = { v: val, t: 3 };
          else rowCells[String(cIdx)] = { v: String(val), t: 1 };
        });
        if (Object.keys(rowCells).length > 0) {
          cellData[String(rIdx)] = rowCells;
        }
      });
    }

    return {
      id: workbookId,
      name: workbookName,
      styles: {},
      sheetOrder: ['sheet-01'],
      sheets: {
        'sheet-01': {
          id: 'sheet-01',
          name: 'Imported Data',
          rowCount: Math.max(60, raw.length + 20),
          columnCount: Math.max(20, maxCol + 8),
          cellData,
        },
      },
    };
  }

  throw new Error('Invalid JSON structure. Expected a Univer workbook snapshot or JSON array.');
}

export async function exportWorkbookData(
  snapshot: UniverWorkbookSnapshot,
  format: ExportFormat,
  sheetId?: string
): Promise<{ buffer: Buffer; mimeType: string; extension: string }> {
  if (format === 'json') {
    const jsonBuffer = Buffer.from(JSON.stringify(snapshot, null, 2), 'utf8');
    return {
      buffer: jsonBuffer,
      mimeType: 'application/json; charset=utf-8',
      extension: 'json',
    };
  }

  if (format === 'csv' || format === 'tsv') {
    const order = snapshot.sheetOrder || Object.keys(snapshot.sheets || {});
    const targetSheetId = sheetId && snapshot.sheets?.[sheetId] ? sheetId : order[0];
    const sheet = snapshot.sheets?.[targetSheetId];

    const rowsMatrix: Array<Array<string | number | boolean>> = [];
    if (sheet && sheet.cellData) {
      const rowKeys = Object.keys(sheet.cellData)
        .map(Number)
        .filter((n) => !Number.isNaN(n));
      const maxRow = rowKeys.length > 0 ? Math.max(...rowKeys) : -1;

      let maxCol = -1;
      for (const rKey of rowKeys) {
        const cols = Object.keys(sheet.cellData[String(rKey)] || {})
          .map(Number)
          .filter((n) => !Number.isNaN(n));
        if (cols.length > 0) {
          maxCol = Math.max(maxCol, ...cols);
        }
      }

      for (let r = 0; r <= maxRow; r++) {
        const rowArr: Array<string | number | boolean> = [];
        const rowObj = sheet.cellData[String(r)] || {};
        for (let c = 0; c <= maxCol; c++) {
          const val = getUniverCellPlainValue(rowObj[String(c)]);
          rowArr.push(val === null ? '' : val);
        }
        rowsMatrix.push(rowArr);
      }
    }

    const delimited = Papa.unparse(rowsMatrix, {
      delimiter: format === 'tsv' ? '\t' : ',',
    });
    const content = format === 'csv' ? `\uFEFF${delimited}` : delimited;

    return {
      buffer: Buffer.from(content, 'utf8'),
      mimeType:
        format === 'tsv'
          ? 'text/tab-separated-values; charset=utf-8'
          : 'text/csv; charset=utf-8',
      extension: format,
    };
  }

  if (format === 'xlsx') {
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Univer SQLite Spreadsheet Studio';
    wb.created = new Date();

    const stylesMap = snapshot.styles || {};
    const order = snapshot.sheetOrder || Object.keys(snapshot.sheets || {});
    const usedSheetNames = new Set<string>();

    for (const sId of order) {
      const sData = snapshot.sheets?.[sId];
      if (!sData) continue;

      // Excel sheet names must be <= 31 chars and unique, without []:*?/\
      let safeName = String(sData.name || sId)
        .replace(/[\[\]:*?/\\]/g, '_')
        .slice(0, 31)
        .trim() || 'Sheet';
      let suffix = 1;
      const baseSafe = safeName;
      while (usedSheetNames.has(safeName.toLowerCase())) {
        const tag = ` (${suffix++})`;
        safeName = `${baseSafe.slice(0, 31 - tag.length)}${tag}`;
      }
      usedSheetNames.add(safeName.toLowerCase());

      const wsOpts: Partial<ExcelJS.AddWorksheetOptions> = {};
      if (sData.hidden === 1) wsOpts.state = 'hidden';
      if (sData.tabColor) {
        const tabArgb = toExcelArgb(sData.tabColor);
        if (tabArgb) wsOpts.properties = { tabColor: { argb: tabArgb } };
      }

      const freeze = sData.freeze;
      const viewObj: Partial<ExcelJS.WorksheetView> =
        freeze && (freeze.xSplit > 0 || freeze.ySplit > 0)
          ? ({
              showGridLines: sData.showGridlines !== 0,
              state: 'frozen',
              xSplit: freeze.xSplit || 0,
              ySplit: freeze.ySplit || 0,
            } as Partial<ExcelJS.WorksheetViewFrozen>)
          : {
              showGridLines: sData.showGridlines !== 0,
            };
      wsOpts.views = [viewObj as ExcelJS.WorksheetView];

      const ws = wb.addWorksheet(safeName, wsOpts);

      // Column widths
      if (sData.columnData) {
        for (const [colIdxStr, colInfo] of Object.entries<any>(sData.columnData)) {
          const colNum = Number(colIdxStr) + 1;
          if (Number.isNaN(colNum) || colNum < 1) continue;
          const col = ws.getColumn(colNum);
          if (typeof colInfo?.w === 'number') {
            col.width = Math.max(4, Number(((colInfo.w - 5) / 7.5).toFixed(2)));
          }
          if (colInfo?.hd === 1) col.hidden = true;
        }
      }

      // Row heights
      if (sData.rowData) {
        for (const [rowIdxStr, rowInfo] of Object.entries<any>(sData.rowData)) {
          const rowNum = Number(rowIdxStr) + 1;
          if (Number.isNaN(rowNum) || rowNum < 1) continue;
          const row = ws.getRow(rowNum);
          if (typeof rowInfo?.h === 'number') {
            row.height = Math.max(10, Number((rowInfo.h * 0.75).toFixed(2)));
          }
          if (rowInfo?.hd === 1) row.hidden = true;
        }
      }

      // Cell data
      if (sData.cellData) {
        for (const [rKey, colsObj] of Object.entries<any>(sData.cellData)) {
          const rNum = Number(rKey) + 1;
          if (Number.isNaN(rNum) || rNum < 1 || !colsObj) continue;

          for (const [cKey, uCell] of Object.entries<any>(colsObj)) {
            const cNum = Number(cKey) + 1;
            if (Number.isNaN(cNum) || cNum < 1 || !uCell) continue;

            const excelCell = ws.getCell(rNum, cNum);
            const resolvedStyle = resolveUniverStyle(uCell.s, stylesMap);

            // Set value / formula
            if (typeof uCell.f === 'string' && uCell.f.trim().length > 0) {
              const rawFormula = uCell.f.startsWith('=') ? uCell.f.slice(1) : uCell.f;
              const resultVal = getUniverCellPlainValue(uCell);
              excelCell.value = {
                formula: rawFormula,
                ...(resultVal !== null ? { result: resultVal } : {}),
              } as ExcelJS.CellFormulaValue;
            } else {
              const plain = getUniverCellPlainValue(uCell);
              if (plain !== null) {
                if (
                  typeof plain === 'number' &&
                  resolvedStyle?.n?.pattern &&
                  isDateNumFmt(resolvedStyle.n.pattern)
                ) {
                  excelCell.value = excelSerialToDate(plain);
                } else {
                  excelCell.value = plain;
                }
              }
            }

            // Apply styles
            if (resolvedStyle) {
              const font: Partial<ExcelJS.Font> = {};
              if (resolvedStyle.ff) font.name = resolvedStyle.ff;
              if (typeof resolvedStyle.fs === 'number') font.size = resolvedStyle.fs;
              if (resolvedStyle.bl === 1) font.bold = true;
              if (resolvedStyle.it === 1) font.italic = true;
              if (resolvedStyle.ul?.s === 1) font.underline = true;
              if (resolvedStyle.st?.s === 1) font.strike = true;
              const fgArgb = toExcelArgb(resolvedStyle.cl?.rgb);
              if (fgArgb) font.color = { argb: fgArgb };
              if (Object.keys(font).length > 0) excelCell.font = font;

              const bgArgb = toExcelArgb(resolvedStyle.bg?.rgb);
              if (bgArgb) {
                excelCell.fill = {
                  type: 'pattern',
                  pattern: 'solid',
                  fgColor: { argb: bgArgb },
                };
              }

              if (resolvedStyle.bd) {
                const borders: Partial<ExcelJS.Borders> = {};
                const sidePairs: Array<['t' | 'r' | 'b' | 'l', 'top' | 'right' | 'bottom' | 'left']> = [
                  ['t', 'top'],
                  ['r', 'right'],
                  ['b', 'bottom'],
                  ['l', 'left'],
                ];
                for (const [uSide, eSide] of sidePairs) {
                  const edge = resolvedStyle.bd[uSide];
                  const eStyle = mapUniverBorderStyleToExcel(edge?.s);
                  if (eStyle) {
                    const edgeArgb = toExcelArgb(edge?.cl?.rgb) || 'FF000000';
                    borders[eSide] = { style: eStyle, color: { argb: edgeArgb } };
                  }
                }
                if (Object.keys(borders).length > 0) excelCell.border = borders;
              }

              const alignment: Partial<ExcelJS.Alignment> = {};
              const hAlign = mapUniverHAlign(resolvedStyle.ht);
              const vAlign = mapUniverVAlign(resolvedStyle.vt);
              if (hAlign) alignment.horizontal = hAlign;
              if (vAlign) alignment.vertical = vAlign;
              if (resolvedStyle.tb === 3) alignment.wrapText = true;
              if (Object.keys(alignment).length > 0) excelCell.alignment = alignment;

              if (resolvedStyle.n?.pattern && resolvedStyle.n.pattern !== 'General') {
                excelCell.numFmt = resolvedStyle.n.pattern;
              }
            }
          }
        }
      }

      // Merged cells
      if (Array.isArray(sData.mergeData)) {
        for (const m of sData.mergeData) {
          if (
            typeof m?.startRow === 'number' &&
            typeof m?.startColumn === 'number' &&
            typeof m?.endRow === 'number' &&
            typeof m?.endColumn === 'number'
          ) {
            try {
              ws.mergeCells(m.startRow + 1, m.startColumn + 1, m.endRow + 1, m.endColumn + 1);
            } catch {
              // Ignore overlapping/invalid merges gracefully
            }
          }
        }
      }
    }

    const arrayBuf = await wb.xlsx.writeBuffer();
    return {
      buffer: Buffer.from(arrayBuf),
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      extension: 'xlsx',
    };
  }

  throw new Error(`Unsupported export format "${format}".`);
}
