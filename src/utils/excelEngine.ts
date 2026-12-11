import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import type {
  CellValue,
  MergeOptions,
  MergeRange,
  MergeResult,
  ParsedSheet,
  ParsedWorkbook,
  RichCell,
  RichColumn,
  RichRow,
  SplitGroup,
  SplitOptions,
} from '../types/excel';

function generateId(prefix: string): string {
  return `${prefix}_${Math.random().toString(36).slice(2, 10)}`;
}

function deepClone<T>(obj: T): T {
  if (obj === null || obj === undefined || typeof obj !== 'object') return obj;
  if (obj instanceof Date) return new Date(obj.getTime()) as unknown as T;
  if (Array.isArray(obj)) return obj.map((item) => deepClone(item)) as unknown as T;
  const copy: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(obj as Record<string, unknown>)) {
    if (v !== undefined) {
      copy[k] = deepClone(v);
    }
  }
  return copy as T;
}

function cloneStyle(style?: Partial<ExcelJS.Style>): Partial<ExcelJS.Style> {
  if (!style) return {};
  const cloned: Partial<ExcelJS.Style> = {};
  if (style.font) cloned.font = deepClone(style.font);
  if (style.fill) cloned.fill = deepClone(style.fill);
  if (style.border) cloned.border = deepClone(style.border);
  if (style.alignment) cloned.alignment = deepClone(style.alignment);
  if (style.numFmt) cloned.numFmt = style.numFmt;
  if (style.protection) cloned.protection = deepClone(style.protection);
  return cloned;
}

function normalizePrimitive(val: unknown): CellValue {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) return val.toISOString().split('T')[0];
  if (typeof val === 'number' || typeof val === 'boolean' || typeof val === 'string') return val;
  if (typeof val === 'object') {
    const obj = val as Record<string, unknown>;
    if (Array.isArray(obj.richText)) {
      return (obj.richText as { text?: string }[]).map((r) => r.text ?? '').join('');
    }
    if ('text' in obj && typeof obj.text === 'string') return obj.text;
    if ('result' in obj) return normalizePrimitive(obj.result);
    if ('error' in obj) return String(obj.error);
  }
  return String(val);
}

function formatDisplayFallback(val: CellValue, numFmt?: string): string {
  if (val === null || val === undefined || val === '') return '';
  if (typeof val === 'number') {
    if (numFmt && /%/.test(numFmt)) {
      return `${(val * 100).toLocaleString('id-ID', { maximumFractionDigits: 2 })}%`;
    }
    if (numFmt && /Rp|IDR|\$|€/.test(numFmt)) {
      const prefix = numFmt.includes('Rp') ? 'Rp ' : numFmt.includes('$') ? '$ ' : '';
      return `${prefix}${val.toLocaleString('id-ID')}`;
    }
    return val.toLocaleString('id-ID');
  }
  return String(val);
}

function colLettersToNumber(letters: string): number {
  let num = 0;
  for (let i = 0; i < letters.length; i++) {
    num = num * 26 + (letters.charCodeAt(i) - 64);
  }
  return num;
}

function numberToColLetters(num: number): string {
  let n = num;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters || 'A';
}

function parseRangeRef(ref: string): MergeRange | null {
  const match = ref.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
  if (!match) return null;
  const left = colLettersToNumber(match[1].toUpperCase());
  const top = parseInt(match[2], 10);
  const right = colLettersToNumber(match[3].toUpperCase());
  const bottom = parseInt(match[4], 10);
  return {
    top: Math.min(top, bottom),
    left: Math.min(left, right),
    bottom: Math.max(top, bottom),
    right: Math.max(left, right),
  };
}

function isRichRowEmpty(row: RichRow): boolean {
  return row.cells.every(
    (c) => c.rawValue === null || c.rawValue === undefined || String(c.rawValue).trim() === ''
  );
}

function createEmptyRichCell(style?: Partial<ExcelJS.Style>): RichCell {
  return {
    rawValue: '',
    displayText: '',
    excelValue: null,
    style: style ? cloneStyle(style) : {},
  };
}

function adjustFormula(
  formula: string,
  deltaRow: number,
  colIndexMap?: Map<number, number> // 0-based srcCol -> 0-based destCol
): string {
  if (!formula) return formula;
  // Preserve quoted string literals while rewriting cell references
  const parts = formula.split(/("(?:[^"]|"")*")/g);
  return parts
    .map((part, idx) => {
      if (idx % 2 === 1) return part; // inside string literal
      return part.replace(
        /(?<![A-Z0-9_'!])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Z0-9_(!])/g,
        (full, absCol: string, colStr: string, absRow: string, rowStr: string) => {
          let newColStr = colStr;
          if (!absCol && colIndexMap) {
            const srcColIdx = colLettersToNumber(colStr) - 1;
            const mappedIdx = colIndexMap.get(srcColIdx);
            if (mappedIdx === undefined || mappedIdx < 0) return full;
            newColStr = numberToColLetters(mappedIdx + 1);
          }

          let newRowNum = parseInt(rowStr, 10);
          if (!absRow && deltaRow !== 0) {
            newRowNum = Math.max(1, newRowNum + deltaRow);
          }
          return `${absCol}${newColStr}${absRow}${newRowNum}`;
        }
      );
    })
    .join('');
}

function cloneCellForDestination(
  cell: RichCell,
  opts: {
    preserveStyles: boolean;
    preserveFormulas: boolean;
    deltaRow?: number;
    colIndexMap?: Map<number, number>;
  }
): RichCell {
  let nextExcelValue = deepClone(cell.excelValue);

  if (cell.isFormula && nextExcelValue && typeof nextExcelValue === 'object' && 'formula' in nextExcelValue) {
    if (opts.preserveFormulas) {
      const fVal = nextExcelValue as ExcelJS.CellFormulaValue;
      const adjusted = adjustFormula(
        fVal.formula,
        opts.deltaRow ?? 0,
        opts.colIndexMap
      );
      nextExcelValue = {
        formula: adjusted,
        result: fVal.result,
      };
    } else {
      // Flatten to static calculated result
      const fVal = nextExcelValue as ExcelJS.CellFormulaValue;
      nextExcelValue = (fVal.result ?? cell.rawValue ?? '') as ExcelJS.CellValue;
    }
  }

  return {
    rawValue: cell.rawValue,
    displayText: cell.displayText,
    excelValue: nextExcelValue,
    style: opts.preserveStyles ? cloneStyle(cell.style) : {},
    isFormula: opts.preserveFormulas ? cell.isFormula : false,
  };
}

function extractHeadersFromRows(rows: CellValue[][], headerRowIdx = 0): string[] {
  if (rows.length === 0) return [];
  const safeIdx = Math.min(Math.max(0, headerRowIdx), rows.length - 1);
  const targetRow = rows[safeIdx] ?? [];
  const maxCols = rows.reduce((max, r) => Math.max(max, r.length), targetRow.length);
  const headers: string[] = [];
  for (let i = 0; i < maxCols; i++) {
    const raw = targetRow[i];
    const label =
      raw !== null && raw !== undefined && String(raw).trim() !== ''
        ? String(raw).trim()
        : `Kolom_${i + 1}`;
    headers.push(label);
  }
  return headers;
}

export function getHeadersAtRow(sheet: ParsedSheet, headerRowCount: number): string[] {
  if (sheet.rows.length === 0) return [];
  if (headerRowCount <= 0) {
    return Array.from({ length: sheet.colCount }, (_, i) => `Kolom_${i + 1}`);
  }
  return extractHeadersFromRows(sheet.rows, headerRowCount - 1);
}

export function sanitizeSheetName(raw: string, existingNames: Set<string>): string {
  let cleaned = raw.replace(/[\\/?*[\]:]/g, '_').trim();
  if (!cleaned) cleaned = 'Sheet';
  if (cleaned.length > 31) cleaned = cleaned.slice(0, 31);

  let candidate = cleaned;
  let counter = 2;
  while (existingNames.has(candidate.toLowerCase())) {
    const suffix = `_${counter}`;
    const baseMax = 31 - suffix.length;
    candidate = `${cleaned.slice(0, baseMax)}${suffix}`;
    counter++;
  }
  existingNames.add(candidate.toLowerCase());
  return candidate;
}

export function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function extractRichSheetFromExcelJS(
  ws: ExcelJS.Worksheet,
  workbookId: string,
  fileName: string
): ParsedSheet {
  let rowCountRaw = ws.rowCount || ws.actualRowCount || 0;
  let maxCol = ws.columnCount || ws.actualColumnCount || 0;

  // Scan actual populated rows and cells so sparse columns or missing <dimension> tags never hide data
  ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    if (rowNumber > rowCountRaw) rowCountRaw = rowNumber;
    row.eachCell({ includeEmpty: false }, (_cell, colNumber) => {
      if (colNumber > maxCol) maxCol = colNumber;
    });
  });

  // Parse merges safely
  const merges: MergeRange[] = [];
  let rawMerges: string[] = [];
  try {
    rawMerges = ws.model?.merges ?? [];
  } catch {
    rawMerges = [];
  }
  for (const ref of rawMerges) {
    const parsed = parseRangeRef(ref);
    if (parsed) {
      merges.push(parsed);
      if (parsed.right > maxCol) maxCol = parsed.right;
      if (parsed.bottom > rowCountRaw) rowCountRaw = parsed.bottom;
    }
  }

  // Columns metadata
  const richColumns: RichColumn[] = [];
  for (let c = 1; c <= maxCol; c++) {
    const col = ws.getColumn(c);
    richColumns.push({
      width: typeof col.width === 'number' ? col.width : undefined,
      hidden: Boolean(col.hidden),
      style: col.style ? cloneStyle(col.style) : undefined,
    });
  }

  // Rows & Cells
  const richRows: RichRow[] = [];
  for (let r = 1; r <= rowCountRaw; r++) {
    const row = ws.getRow(r);
    const cells: RichCell[] = [];

    for (let c = 1; c <= maxCol; c++) {
      const cell = row.getCell(c);
      const isSlaveMergedCell = Boolean(cell.isMerged && cell.master !== cell);
      let style: Partial<ExcelJS.Style> = {};
      try {
        style = cloneStyle(cell.style);
      } catch {
        style = {};
      }

      if (isSlaveMergedCell) {
        cells.push({
          rawValue: '',
          displayText: '',
          excelValue: null,
          style,
        });
        continue;
      }

      let excelValue: ExcelJS.CellValue = null;
      let rawValue: CellValue = '';
      let displayText = '';
      let isFormula = false;

      if (cell.type === ExcelJS.ValueType.Formula) {
        isFormula = true;
        const valObj = cell.value as { formula?: string; sharedFormula?: string; result?: unknown };
        let resolvedFormula = '';
        try {
          resolvedFormula = cell.formula || valObj?.formula || '';
        } catch {
          resolvedFormula = valObj?.formula || '';
        }
        const resultVal = valObj?.result as ExcelJS.CellFormulaValue['result'];
        excelValue = resolvedFormula
          ? { formula: resolvedFormula, result: resultVal }
          : (resultVal ?? null);
        rawValue = normalizePrimitive(resultVal);
        try {
          displayText = cell.text || formatDisplayFallback(rawValue, style.numFmt);
        } catch {
          displayText = formatDisplayFallback(rawValue, style.numFmt);
        }
      } else if (cell.value !== null && cell.value !== undefined) {
        excelValue = deepClone(cell.value);
        rawValue = normalizePrimitive(cell.value);
        try {
          displayText = cell.text || formatDisplayFallback(rawValue, style.numFmt);
        } catch {
          displayText = formatDisplayFallback(rawValue, style.numFmt);
        }
      }

      cells.push({
        rawValue,
        displayText,
        excelValue,
        style,
        isFormula,
      });
    }

    richRows.push({
      height: typeof row.height === 'number' ? row.height : undefined,
      hidden: Boolean(row.hidden),
      outlineLevel: row.outlineLevel,
      cells,
    });
  }

  // Trim trailing completely empty rows (that have no merge intersecting them)
  while (richRows.length > 0) {
    const lastIdx = richRows.length; // 1-based
    const hasMerge = merges.some((m) => m.top <= lastIdx && m.bottom >= lastIdx);
    if (hasMerge || !isRichRowEmpty(richRows[richRows.length - 1])) break;
    richRows.pop();
  }

  const rows = richRows.map((r) => r.cells.map((c) => c.rawValue));
  const displayRows = richRows.map((r) => r.cells.map((c) => c.displayText));

  let views: Partial<ExcelJS.WorksheetView>[] = [];
  let pageSetup: Partial<ExcelJS.PageSetup> | undefined;
  let properties: Partial<ExcelJS.WorksheetProperties> | undefined;
  let tabColor: Partial<ExcelJS.Color> | undefined;
  try {
    views = ws.views ? deepClone(ws.views) : [];
    pageSetup = ws.pageSetup ? deepClone(ws.pageSetup) : undefined;
    properties = ws.properties ? deepClone(ws.properties) : undefined;
    tabColor = ws.properties?.tabColor ? deepClone(ws.properties.tabColor) : undefined;
  } catch {
    // Keep defaults if worksheet metadata has malformed fields
  }

  return {
    id: generateId('sh'),
    workbookId,
    fileName,
    sheetName: ws.name,
    rows,
    displayRows,
    rowCount: richRows.length,
    colCount: maxCol,
    headers: extractHeadersFromRows(rows, 0),
    richRows,
    richColumns,
    merges,
    views,
    pageSetup,
    properties,
    tabColor,
  };
}

function parseFallbackWithSheetJS(
  buffer: ArrayBuffer,
  workbookId: string,
  fileName: string
): ParsedWorkbook {
  const wb = XLSX.read(buffer, { type: 'array', cellDates: true, cellNF: true, cellStyles: true });
  const sheets: ParsedSheet[] = wb.SheetNames.map((sheetName) => {
    const ws = wb.Sheets[sheetName];
    const ref = ws['!ref'];
    const decodedRange = ref ? XLSX.utils.decode_range(ref) : null;

    const rawRows = XLSX.utils.sheet_to_json<unknown[]>(ws, {
      header: 1,
      defval: '',
      blankrows: true,
    });

    const maxCol = Math.max(
      decodedRange ? decodedRange.e.c + 1 : 0,
      rawRows.reduce((max, r) => Math.max(max, Array.isArray(r) ? r.length : 0), 0)
    );

    const sheetMerges: MergeRange[] = (ws['!merges'] ?? []).map((m) => ({
      top: m.s.r + 1,
      left: m.s.c + 1,
      bottom: m.e.r + 1,
      right: m.e.c + 1,
    }));

    const sheetCols: RichColumn[] = Array.from({ length: maxCol }, (_, cIdx) => {
      const colInfo = ws['!cols']?.[cIdx];
      return {
        width: colInfo?.wch ? Math.max(8, colInfo.wch + 2) : 16,
        hidden: Boolean(colInfo?.hidden),
      };
    });

    const richRows: RichRow[] = rawRows.map((r, rIdx) => {
      const arr = Array.isArray(r) ? r : [];
      const rowInfo = ws['!rows']?.[rIdx];
      const cells: RichCell[] = Array.from({ length: maxCol }, (_, cIdx) => {
        const cellAddr = XLSX.utils.encode_cell({ r: rIdx, c: cIdx });
        const cellObj = ws[cellAddr] as XLSX.CellObject | undefined;
        const val = arr[cIdx];
        const raw = normalizePrimitive(val);
        const numFmt = typeof cellObj?.z === 'string' ? cellObj.z : undefined;

        const excelVal: ExcelJS.CellValue = cellObj?.f
          ? {
              formula: cellObj.f,
              result: (val instanceof Date
                ? val
                : typeof val === 'number' || typeof val === 'boolean' || typeof val === 'string'
                  ? val
                  : raw ?? '') as ExcelJS.CellFormulaValue['result'],
            }
          : val instanceof Date
            ? val
            : typeof val === 'number' || typeof val === 'boolean' || typeof val === 'string'
              ? val
              : raw ?? '';

        return {
          rawValue: raw,
          displayText: cellObj?.w || formatDisplayFallback(raw, numFmt),
          excelValue: excelVal,
          style: numFmt ? { numFmt } : {},
          isFormula: Boolean(cellObj?.f),
        };
      });
      return {
        height: rowInfo?.hpt,
        hidden: Boolean(rowInfo?.hidden),
        cells,
      };
    });

    while (richRows.length > 0 && isRichRowEmpty(richRows[richRows.length - 1])) {
      richRows.pop();
    }

    const rows = richRows.map((r) => r.cells.map((c) => c.rawValue));
    const displayRows = richRows.map((r) => r.cells.map((c) => c.displayText));

    return {
      id: generateId('sh'),
      workbookId,
      fileName,
      sheetName,
      rows,
      displayRows,
      rowCount: richRows.length,
      colCount: maxCol,
      headers: extractHeadersFromRows(rows, 0),
      richRows,
      richColumns: sheetCols,
      merges: sheetMerges,
      views: [],
    };
  });

  return {
    id: workbookId,
    fileName,
    fileSize: buffer.byteLength,
    sheets,
  };
}

export async function parseExcelFiles(files: File[]): Promise<ParsedWorkbook[]> {
  const workbooks: ParsedWorkbook[] = [];

  for (const file of files) {
    const buffer = await file.arrayBuffer();
    const workbookId = generateId('wb');
    const isXlsx = /\.xlsx$/i.test(file.name);

    if (isXlsx) {
      try {
        const wb = new ExcelJS.Workbook();
        await wb.xlsx.load(buffer);
        const sheets = wb.worksheets.map((ws) =>
          extractRichSheetFromExcelJS(ws, workbookId, file.name)
        );
        const hasAnyData = sheets.some((s) => s.rowCount > 0 && s.colCount > 0);
        if (sheets.length > 0 && hasAnyData) {
          workbooks.push({
            id: workbookId,
            fileName: file.name,
            fileSize: file.size,
            sheets,
          });
          continue;
        }
      } catch {
        // Fall through to SheetJS fallback if ExcelJS cannot read non-standard/complex .xlsx
      }
    }

    // Legacy .xls, .csv, .xlsm, .ods, or fallback for non-standard .xlsx
    workbooks.push(parseFallbackWithSheetJS(buffer, workbookId, file.name));
  }

  return workbooks;
}

export function mergeSheets(sheets: ParsedSheet[], options: MergeOptions): MergeResult {
  if (sheets.length === 0) {
    return {
      headers: [],
      rows: [],
      displayRows: [],
      previewStyles: [],
      richRows: [],
      richColumns: [],
      merges: [],
      views: [],
      sourceSheetCount: 0,
      skippedEmptyRows: 0,
    };
  }

  let skippedEmptyRows = 0;
  const headerRowsCount = Math.max(1, options.headerRowCount || 1);
  const prefixCount =
    (options.includeSourceFile ? 1 : 0) + (options.includeSourceSheet ? 1 : 0);

  const prefixLabels: string[] = [];
  if (options.includeSourceFile) prefixLabels.push('Sumber_File');
  if (options.includeSourceSheet) prefixLabels.push('Sumber_Sheet');

  const firstSheet = sheets[0];
  const baseHeaderStyle =
    firstSheet.richRows[Math.min(headerRowsCount - 1, Math.max(0, firstSheet.richRows.length - 1))]
      ?.cells[0]?.style ?? {};

  const makePrefixHeaderCell = (label: string): RichCell => ({
    rawValue: label,
    displayText: label,
    excelValue: label,
    style: options.preserveStyles ? cloneStyle(baseHeaderStyle) : {},
  });

  const makePrefixDataCell = (label: string, referenceStyle?: Partial<ExcelJS.Style>): RichCell => ({
    rawValue: label,
    displayText: label,
    excelValue: label,
    style:
      options.preserveStyles && referenceStyle
        ? {
            font: referenceStyle.font ? deepClone(referenceStyle.font) : undefined,
            fill: referenceStyle.fill ? deepClone(referenceStyle.fill) : undefined,
            border: referenceStyle.border ? deepClone(referenceStyle.border) : undefined,
            alignment: referenceStyle.alignment
              ? { ...deepClone(referenceStyle.alignment), horizontal: 'left' }
              : { vertical: 'middle', horizontal: 'left' },
          }
        : {},
  });

  const prefixColumns: RichColumn[] = prefixLabels.map((lbl) => ({
    width: Math.max(18, lbl.length + 6),
  }));

  // MODE 1: RAW (stack everything intact, preserving merged cells and row heights per sheet)
  if (options.headerMode === 'raw') {
    const maxDataCols = sheets.reduce((max, s) => Math.max(max, s.colCount), 0);
    const dataHeaders = Array.from({ length: maxDataCols }, (_, i) => `Kolom_${i + 1}`);
    const outRichColumns: RichColumn[] = [
      ...prefixColumns,
      ...Array.from({ length: maxDataCols }, (_, cIdx) => {
        let maxW: number | undefined;
        for (const s of sheets) {
          const w = s.richColumns[cIdx]?.width;
          if (typeof w === 'number' && (maxW === undefined || w > maxW)) maxW = w;
        }
        return {
          width: maxW,
          style: options.preserveStyles ? cloneStyle(firstSheet.richColumns[cIdx]?.style) : undefined,
        };
      }),
    ];

    const outRichRows: RichRow[] = [];
    const outMerges: MergeRange[] = [];

    for (const sheet of sheets) {
      const sheetStartRow = outRichRows.length + 1; // 1-based
      const rowRemap = new Map<number, number>(); // 1-based srcRow -> 1-based destRow

      sheet.richRows.forEach((srcRow, rIdx) => {
        if (options.skipEmptyRows && isRichRowEmpty(srcRow)) {
          skippedEmptyRows++;
          return;
        }
        const destRowNum = outRichRows.length + 1;
        rowRemap.set(rIdx + 1, destRowNum);

        const firstCellStyle = srcRow.cells[0]?.style;
        const prefixCells: RichCell[] = [];
        if (options.includeSourceFile) prefixCells.push(makePrefixDataCell(sheet.fileName, firstCellStyle));
        if (options.includeSourceSheet) prefixCells.push(makePrefixDataCell(sheet.sheetName, firstCellStyle));

        const dataCells: RichCell[] = Array.from({ length: maxDataCols }, (_, cIdx) => {
          const cell = srcRow.cells[cIdx];
          if (!cell) return createEmptyRichCell();
          return cloneCellForDestination(cell, {
            preserveStyles: options.preserveStyles,
            preserveFormulas: options.preserveFormulas,
            deltaRow: destRowNum - (rIdx + 1),
          });
        });

        outRichRows.push({
          height: options.preserveStyles ? srcRow.height : undefined,
          hidden: srcRow.hidden,
          cells: [...prefixCells, ...dataCells],
        });
      });

      // Preserve merges from each stacked sheet
      for (const m of sheet.merges) {
        const mappedTop = rowRemap.get(m.top);
        const mappedBottom = rowRemap.get(m.bottom);
        if (mappedTop !== undefined && mappedBottom !== undefined && mappedBottom - mappedTop === m.bottom - m.top) {
          outMerges.push({
            top: mappedTop,
            bottom: mappedBottom,
            left: m.left + prefixCount,
            right: m.right + prefixCount,
          });
        } else if (!options.skipEmptyRows) {
          outMerges.push({
            top: sheetStartRow + m.top - 1,
            bottom: sheetStartRow + m.bottom - 1,
            left: m.left + prefixCount,
            right: m.right + prefixCount,
          });
        }
      }
    }

    return {
      headers: [...prefixLabels, ...dataHeaders],
      rows: outRichRows.map((r) => r.cells.map((c) => c.rawValue)),
      displayRows: outRichRows.map((r) => r.cells.map((c) => c.displayText)),
      previewStyles: outRichRows.map((r) => r.cells.map((c) => c.style)),
      richRows: outRichRows,
      richColumns: outRichColumns,
      merges: outMerges,
      views: deepClone(firstSheet.views),
      pageSetup: deepClone(firstSheet.pageSetup),
      properties: deepClone(firstSheet.properties),
      sourceSheetCount: sheets.length,
      skippedEmptyRows,
    };
  }

  // MODE 2: FIRST-SHEET (Use Sheet 1 header row(s) + exact styles/merges, stack data rows from all sheets)
  if (options.headerMode === 'first-sheet') {
    const colCount = firstSheet.colCount;
    const headerSliceCount = Math.min(headerRowsCount, firstSheet.richRows.length);
    const dataHeaders = getHeadersAtRow(firstSheet, headerSliceCount);

    const outRichColumns: RichColumn[] = [
      ...prefixColumns,
      ...firstSheet.richColumns.map((col) => ({
        width: col.width,
        hidden: col.hidden,
        style: options.preserveStyles ? cloneStyle(col.style) : undefined,
      })),
    ];

    const outRichRows: RichRow[] = [];
    const outMerges: MergeRange[] = [];

    // Copy header row(s) from firstSheet intact
    for (let hr = 0; hr < headerSliceCount; hr++) {
      const srcHeaderRow = firstSheet.richRows[hr];
      const isMainHeaderRow = hr === headerSliceCount - 1;
      const prefixCells: RichCell[] = [];
      if (options.includeSourceFile) {
        prefixCells.push(
          isMainHeaderRow ? makePrefixHeaderCell('Sumber_File') : createEmptyRichCell(srcHeaderRow.cells[0]?.style)
        );
      }
      if (options.includeSourceSheet) {
        prefixCells.push(
          isMainHeaderRow ? makePrefixHeaderCell('Sumber_Sheet') : createEmptyRichCell(srcHeaderRow.cells[0]?.style)
        );
      }

      const dataCells = Array.from({ length: colCount }, (_, cIdx) => {
        const cell = srcHeaderRow.cells[cIdx];
        if (!cell) return createEmptyRichCell();
        return cloneCellForDestination(cell, {
          preserveStyles: options.preserveStyles,
          preserveFormulas: options.preserveFormulas,
        });
      });

      outRichRows.push({
        height: options.preserveStyles ? srcHeaderRow.height : undefined,
        cells: [...prefixCells, ...dataCells],
      });
    }

    // Preserve any merged cells inside header rows of firstSheet
    for (const m of firstSheet.merges) {
      if (m.bottom <= headerSliceCount) {
        outMerges.push({
          top: m.top,
          bottom: m.bottom,
          left: m.left + prefixCount,
          right: Math.min(colCount, m.right) + prefixCount,
        });
      }
    }

    // Copy data rows from all selected sheets
    for (const sheet of sheets) {
      const skipCount = Math.min(headerRowsCount, sheet.richRows.length);
      const rowRemap = new Map<number, number>();

      for (let rIdx = skipCount; rIdx < sheet.richRows.length; rIdx++) {
        const srcRow = sheet.richRows[rIdx];
        if (options.skipEmptyRows && isRichRowEmpty(srcRow)) {
          skippedEmptyRows++;
          continue;
        }
        const destRowNum = outRichRows.length + 1;
        rowRemap.set(rIdx + 1, destRowNum);

        const refStyle = srcRow.cells[0]?.style;
        const prefixCells: RichCell[] = [];
        if (options.includeSourceFile) prefixCells.push(makePrefixDataCell(sheet.fileName, refStyle));
        if (options.includeSourceSheet) prefixCells.push(makePrefixDataCell(sheet.sheetName, refStyle));

        const dataCells = Array.from({ length: colCount }, (_, cIdx) => {
          const cell = srcRow.cells[cIdx];
          if (!cell) return createEmptyRichCell();
          return cloneCellForDestination(cell, {
            preserveStyles: options.preserveStyles,
            preserveFormulas: options.preserveFormulas,
            deltaRow: destRowNum - (rIdx + 1),
          });
        });

        outRichRows.push({
          height: options.preserveStyles ? srcRow.height : undefined,
          hidden: srcRow.hidden,
          cells: [...prefixCells, ...dataCells],
        });
      }

      // Preserve data-row merges that lie within colCount
      for (const m of sheet.merges) {
        if (m.top > skipCount && m.right <= colCount) {
          const mappedTop = rowRemap.get(m.top);
          const mappedBottom = rowRemap.get(m.bottom);
          if (mappedTop !== undefined && mappedBottom !== undefined && mappedBottom - mappedTop === m.bottom - m.top) {
            outMerges.push({
              top: mappedTop,
              bottom: mappedBottom,
              left: m.left + prefixCount,
              right: m.right + prefixCount,
            });
          }
        }
      }
    }

    // Build preview rows (skip the header row(s) for DataTablePreview since preview renders headers separately)
    const previewRichRows = outRichRows.slice(headerSliceCount);

    return {
      headers: [...prefixLabels, ...dataHeaders],
      rows: previewRichRows.map((r) => r.cells.map((c) => c.rawValue)),
      displayRows: previewRichRows.map((r) => r.cells.map((c) => c.displayText)),
      previewStyles: previewRichRows.map((r) => r.cells.map((c) => c.style)),
      richRows: outRichRows,
      richColumns: outRichColumns,
      merges: outMerges,
      views: deepClone(firstSheet.views),
      pageSetup: deepClone(firstSheet.pageSetup),
      properties: deepClone(firstSheet.properties),
      sourceSheetCount: sheets.length,
      skippedEmptyRows,
    };
  }

  // MODE 3: SMART-UNION (Match columns by header name across all sheets while keeping exact cell styles, widths, and formats)
  const unionHeaders: string[] = [];
  const unionHeaderCells: RichCell[] = [];
  const unionColumns: RichColumn[] = [];
  const headerIndexMap = new Map<string, number>();

  for (const sheet of sheets) {
    if (sheet.richRows.length === 0) continue;
    const hIdx = Math.min(headerRowsCount - 1, sheet.richRows.length - 1);
    const sheetHeaders = extractHeadersFromRows(sheet.rows, hIdx);
    const sheetHeaderRow = sheet.richRows[hIdx];

    sheetHeaders.forEach((h, cIdx) => {
      const key = h.trim().toLowerCase();
      const srcWidth = sheet.richColumns[cIdx]?.width;

      if (!headerIndexMap.has(key)) {
        const targetIdx = unionHeaders.length;
        headerIndexMap.set(key, targetIdx);
        unionHeaders.push(h.trim());

        const srcHeaderCell = sheetHeaderRow?.cells[cIdx];
        unionHeaderCells.push(
          srcHeaderCell
            ? cloneCellForDestination(srcHeaderCell, {
                preserveStyles: options.preserveStyles,
                preserveFormulas: false,
              })
            : {
                rawValue: h.trim(),
                displayText: h.trim(),
                excelValue: h.trim(),
                style: options.preserveStyles ? cloneStyle(baseHeaderStyle) : {},
              }
        );

        unionColumns.push({
          width: srcWidth,
          style: options.preserveStyles ? cloneStyle(sheet.richColumns[cIdx]?.style) : undefined,
        });
      } else {
        // Take widest column width across matching columns
        const existingIdx = headerIndexMap.get(key)!;
        const existingW = unionColumns[existingIdx].width;
        if (typeof srcWidth === 'number' && (existingW === undefined || srcWidth > existingW)) {
          unionColumns[existingIdx].width = srcWidth;
        }
      }
    });
  }

  const totalDataCols = unionHeaders.length;
  const outRichColumns: RichColumn[] = [...prefixColumns, ...unionColumns];
  const outRichRows: RichRow[] = [];
  const outMerges: MergeRange[] = [];

  // Preserve any banner rows above headerRowCount from firstSheet
  const bannerCount = Math.min(Math.max(0, headerRowsCount - 1), firstSheet.richRows.length);
  for (let br = 0; br < bannerCount; br++) {
    const srcRow = firstSheet.richRows[br];
    const prefixCells = Array.from({ length: prefixCount }, () =>
      createEmptyRichCell(srcRow.cells[0]?.style)
    );
    const dataCells = Array.from({ length: totalDataCols }, (_, cIdx) => {
      const cell = srcRow.cells[cIdx];
      return cell
        ? cloneCellForDestination(cell, {
            preserveStyles: options.preserveStyles,
            preserveFormulas: options.preserveFormulas,
          })
        : createEmptyRichCell();
    });
    outRichRows.push({
      height: options.preserveStyles ? srcRow.height : undefined,
      cells: [...prefixCells, ...dataCells],
    });
  }

  // Banner merges from firstSheet
  for (const m of firstSheet.merges) {
    if (m.bottom <= bannerCount) {
      outMerges.push({
        top: m.top,
        bottom: m.bottom,
        left: m.left + prefixCount,
        right: Math.min(totalDataCols, m.right) + prefixCount,
      });
    }
  }

  // Union Header Row
  const headerHeight =
    firstSheet.richRows[Math.min(headerRowsCount - 1, Math.max(0, firstSheet.richRows.length - 1))]
      ?.height;
  const headerPrefixCells: RichCell[] = [];
  if (options.includeSourceFile) headerPrefixCells.push(makePrefixHeaderCell('Sumber_File'));
  if (options.includeSourceSheet) headerPrefixCells.push(makePrefixHeaderCell('Sumber_Sheet'));

  outRichRows.push({
    height: options.preserveStyles ? headerHeight : undefined,
    cells: [...headerPrefixCells, ...unionHeaderCells],
  });

  const totalHeaderRowsInOut = bannerCount + 1;

  // Map data rows from every sheet
  for (const sheet of sheets) {
    if (sheet.richRows.length === 0) continue;
    const hIdx = Math.min(headerRowsCount - 1, sheet.richRows.length - 1);
    const sheetHeaders = extractHeadersFromRows(sheet.rows, hIdx);
    const colIndexMap = new Map<number, number>();
    sheetHeaders.forEach((h, cIdx) => {
      const targetIdx = headerIndexMap.get(h.trim().toLowerCase());
      if (targetIdx !== undefined) {
        colIndexMap.set(cIdx, targetIdx + prefixCount);
      }
    });

    const skipCount = Math.min(headerRowsCount, sheet.richRows.length);
    for (let rIdx = skipCount; rIdx < sheet.richRows.length; rIdx++) {
      const srcRow = sheet.richRows[rIdx];
      if (options.skipEmptyRows && isRichRowEmpty(srcRow)) {
        skippedEmptyRows++;
        continue;
      }

      const destRowNum = outRichRows.length + 1;
      const refStyle = srcRow.cells[0]?.style;
      const prefixCells: RichCell[] = [];
      if (options.includeSourceFile) prefixCells.push(makePrefixDataCell(sheet.fileName, refStyle));
      if (options.includeSourceSheet) prefixCells.push(makePrefixDataCell(sheet.sheetName, refStyle));

      const mappedDataCells: RichCell[] = Array.from({ length: totalDataCols }, () =>
        createEmptyRichCell(options.preserveStyles ? refStyle : undefined)
      );

      for (let cIdx = 0; cIdx < srcRow.cells.length; cIdx++) {
        const mappedWithPrefix = colIndexMap.get(cIdx);
        if (mappedWithPrefix === undefined) continue;
        const targetDataIdx = mappedWithPrefix - prefixCount;
        if (targetDataIdx < 0 || targetDataIdx >= totalDataCols) continue;

        mappedDataCells[targetDataIdx] = cloneCellForDestination(srcRow.cells[cIdx], {
          preserveStyles: options.preserveStyles,
          preserveFormulas: options.preserveFormulas,
          deltaRow: destRowNum - (rIdx + 1),
          colIndexMap,
        });
      }

      outRichRows.push({
        height: options.preserveStyles ? srcRow.height : undefined,
        hidden: srcRow.hidden,
        cells: [...prefixCells, ...mappedDataCells],
      });
    }
  }

  const previewRichRows = outRichRows.slice(totalHeaderRowsInOut);

  return {
    headers: [...prefixLabels, ...unionHeaders],
    rows: previewRichRows.map((r) => r.cells.map((c) => c.rawValue)),
    displayRows: previewRichRows.map((r) => r.cells.map((c) => c.displayText)),
    previewStyles: previewRichRows.map((r) => r.cells.map((c) => c.style)),
    richRows: outRichRows,
    richColumns: outRichColumns,
    merges: outMerges,
    views: deepClone(firstSheet.views),
    pageSetup: deepClone(firstSheet.pageSetup),
    properties: deepClone(firstSheet.properties),
    sourceSheetCount: sheets.length,
    skippedEmptyRows,
  };
}

export function computeSplitGroups(sheet: ParsedSheet | null, options: SplitOptions): SplitGroup[] {
  if (!sheet || sheet.richRows.length === 0) return [];

  const headerCount = Math.min(Math.max(0, options.headerRowCount), sheet.richRows.length);
  const headers = getHeadersAtRow(sheet, headerCount);

  // Pair each data row with its original 1-based source row index
  const dataEntries: { srcRowNum: number; row: RichRow }[] = [];
  for (let rIdx = headerCount; rIdx < sheet.richRows.length; rIdx++) {
    dataEntries.push({ srcRowNum: rIdx + 1, row: sheet.richRows[rIdx] });
  }

  if (dataEntries.length === 0) return [];

  const existingNames = new Set<string>();
  const headerRichRows = sheet.richRows.slice(0, headerCount);
  const headerMerges = sheet.merges.filter((m) => m.bottom <= headerCount);

  const buildSplitGroup = (
    rawName: string,
    tabNameBase: string,
    entries: { srcRowNum: number; row: RichRow }[]
  ): SplitGroup => {
    const outRichRows: RichRow[] = [];
    const outMerges: MergeRange[] = headerMerges.map((m) => ({ ...m }));

    // Copy header rows verbatim
    for (const hRow of headerRichRows) {
      outRichRows.push({
        height: options.preserveStyles ? hRow.height : undefined,
        hidden: hRow.hidden,
        cells: hRow.cells.map((c) =>
          cloneCellForDestination(c, {
            preserveStyles: options.preserveStyles,
            preserveFormulas: options.preserveFormulas,
          })
        ),
      });
    }

    const rowRemap = new Map<number, number>();
    for (const entry of entries) {
      const destRowNum = outRichRows.length + 1;
      rowRemap.set(entry.srcRowNum, destRowNum);

      outRichRows.push({
        height: options.preserveStyles ? entry.row.height : undefined,
        hidden: entry.row.hidden,
        cells: entry.row.cells.map((c) =>
          cloneCellForDestination(c, {
            preserveStyles: options.preserveStyles,
            preserveFormulas: options.preserveFormulas,
            deltaRow: destRowNum - entry.srcRowNum,
          })
        ),
      });
    }

    // Remap any merges that fall cleanly inside this split group's contiguous data rows
    for (const m of sheet.merges) {
      if (m.top > headerCount) {
        const mappedTop = rowRemap.get(m.top);
        const mappedBottom = rowRemap.get(m.bottom);
        if (
          mappedTop !== undefined &&
          mappedBottom !== undefined &&
          mappedBottom - mappedTop === m.bottom - m.top
        ) {
          outMerges.push({
            top: mappedTop,
            bottom: mappedBottom,
            left: m.left,
            right: m.right,
          });
        }
      }
    }

    const previewEntries = outRichRows.slice(headerCount);

    return {
      id: generateId('grp'),
      name: rawName,
      sheetName: sanitizeSheetName(tabNameBase, existingNames),
      rowCount: entries.length,
      headers,
      rows: previewEntries.map((r) => r.cells.map((c) => c.rawValue)),
      displayRows: previewEntries.map((r) => r.cells.map((c) => c.displayText)),
      previewStyles: previewEntries.map((r) => r.cells.map((c) => c.style)),
      richRows: outRichRows,
      richColumns: sheet.richColumns.map((col) => ({
        width: col.width,
        hidden: col.hidden,
        style: options.preserveStyles ? cloneStyle(col.style) : undefined,
      })),
      merges: outMerges,
      views: deepClone(sheet.views),
      pageSetup: deepClone(sheet.pageSetup),
      properties: deepClone(sheet.properties),
      tabColor: sheet.tabColor ? deepClone(sheet.tabColor) : undefined,
      selected: true,
    };
  };

  if (options.method === 'by-column') {
    const colIdx = Math.min(Math.max(0, options.columnIndex), Math.max(0, sheet.colCount - 1));
    const grouped = new Map<string, { srcRowNum: number; row: RichRow }[]>();

    for (const entry of dataEntries) {
      const cell = entry.row.cells[colIdx];
      const rawText = cell?.displayText?.trim() || String(cell?.rawValue ?? '').trim();
      const key = rawText !== '' ? rawText : options.emptyValueLabel || 'Tanpa_Kategori';
      const bucket = grouped.get(key);
      if (bucket) bucket.push(entry);
      else grouped.set(key, [entry]);
    }

    const groups: SplitGroup[] = [];
    for (const [key, entries] of grouped.entries()) {
      groups.push(buildSplitGroup(key, key, entries));
    }
    return groups;
  }

  if (options.method === 'by-rows') {
    const chunkSize = Math.max(1, Math.floor(options.rowsPerPart) || 1);
    const groups: SplitGroup[] = [];
    for (let i = 0; i < dataEntries.length; i += chunkSize) {
      const partIdx = groups.length + 1;
      const slice = dataEntries.slice(i, i + chunkSize);
      const startRow = i + 1;
      const endRow = i + slice.length;
      groups.push(buildSplitGroup(`Bagian_${partIdx} (${startRow}-${endRow})`, `Bagian_${partIdx}`, slice));
    }
    return groups;
  }

  // 'by-parts'
  const parts = Math.max(1, Math.min(dataEntries.length, Math.floor(options.numberOfParts) || 1));
  const baseSize = Math.floor(dataEntries.length / parts);
  const remainder = dataEntries.length % parts;
  const groups: SplitGroup[] = [];
  let cursor = 0;

  for (let p = 0; p < parts; p++) {
    const size = baseSize + (p < remainder ? 1 : 0);
    const slice = dataEntries.slice(cursor, cursor + size);
    cursor += size;
    const label = `Bagian_${p + 1}`;
    groups.push(buildSplitGroup(label, label, slice));
  }

  return groups;
}

function writeRichWorksheet(
  wb: ExcelJS.Workbook,
  sheetName: string,
  payload: {
    richRows: RichRow[];
    richColumns: RichColumn[];
    merges: MergeRange[];
    views?: Partial<ExcelJS.WorksheetView>[];
    pageSetup?: Partial<ExcelJS.PageSetup>;
    properties?: Partial<ExcelJS.WorksheetProperties>;
    tabColor?: Partial<ExcelJS.Color>;
  },
  preserveStyles: boolean
) {
  const ws = wb.addWorksheet(sheetName, {
    views: payload.views && payload.views.length > 0 ? deepClone(payload.views) : undefined,
    pageSetup: payload.pageSetup ? deepClone(payload.pageSetup) : undefined,
    properties: payload.properties ? deepClone(payload.properties) : undefined,
  });

  if (preserveStyles && payload.tabColor) {
    ws.properties.tabColor = deepClone(payload.tabColor);
  }

  // Columns
  payload.richColumns.forEach((col, cIdx) => {
    const excelCol = ws.getColumn(cIdx + 1);
    if (preserveStyles && typeof col.width === 'number') {
      excelCol.width = col.width;
    } else {
      excelCol.width = col.width ?? 15;
    }
    if (col.hidden) excelCol.hidden = true;
    if (preserveStyles && col.style) {
      excelCol.style = cloneStyle(col.style);
    }
  });

  // Rows & Cells
  payload.richRows.forEach((richRow, rIdx) => {
    const excelRow = ws.getRow(rIdx + 1);
    if (preserveStyles && typeof richRow.height === 'number') {
      excelRow.height = richRow.height;
    }
    if (richRow.hidden) excelRow.hidden = true;
    if (typeof richRow.outlineLevel === 'number') excelRow.outlineLevel = richRow.outlineLevel;

    richRow.cells.forEach((richCell, cIdx) => {
      const excelCell = excelRow.getCell(cIdx + 1);
      if (richCell.excelValue !== null && richCell.excelValue !== undefined) {
        excelCell.value = deepClone(richCell.excelValue);
      }
      if (preserveStyles && richCell.style) {
        excelCell.style = cloneStyle(richCell.style);
      }
    });
  });

  // Merged Cells
  for (const m of payload.merges) {
    try {
      ws.mergeCells(m.top, m.left, m.bottom, m.right);
    } catch {
      // Ignore overlapping/invalid merges safely
    }
  }
}

function triggerBlobDownload(blob: Blob, fileName: string) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export async function exportMergedWorkbook(
  result: MergeResult,
  options: MergeOptions
): Promise<void> {
  const safeBase = (options.outputFileName || 'Hasil_Gabungan').replace(/\.[^/.]+$/, '');

  if (options.outputFormat === 'csv') {
    const sheetData: CellValue[][] = [result.headers, ...result.rows];
    const ws = XLSX.utils.aoa_to_sheet(sheetData);
    const csv = XLSX.utils.sheet_to_csv(ws);
    const blob = new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8;' });
    triggerBlobDownload(blob, `${safeBase}.csv`);
    return;
  }

  const wb = new ExcelJS.Workbook();
  wb.creator = 'SheetCraft';
  wb.created = new Date();

  const sheetNames = new Set<string>();
  const validSheetName = sanitizeSheetName(options.outputSheetName || 'Gabungan_Data', sheetNames);

  writeRichWorksheet(
    wb,
    validSheetName,
    {
      richRows: result.richRows,
      richColumns: result.richColumns,
      merges: result.merges,
      views: result.views,
      pageSetup: result.pageSetup,
      properties: result.properties,
    },
    options.preserveStyles
  );

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  triggerBlobDownload(blob, `${safeBase}.xlsx`);
}

export async function exportSplitGroups(
  groups: SplitGroup[],
  options: SplitOptions
): Promise<void> {
  const activeGroups = groups.filter((g) => g.selected);
  if (activeGroups.length === 0) return;

  const safeBase = (options.outputFileName || 'Hasil_Pisah').replace(/\.[^/.]+$/, '');

  if (options.outputFormat === 'single-xlsx') {
    const wb = new ExcelJS.Workbook();
    wb.creator = 'SheetCraft';
    wb.created = new Date();

    for (const grp of activeGroups) {
      writeRichWorksheet(
        wb,
        grp.sheetName,
        {
          richRows: grp.richRows,
          richColumns: grp.richColumns,
          merges: grp.merges,
          views: grp.views,
          pageSetup: grp.pageSetup,
          properties: grp.properties,
          tabColor: grp.tabColor,
        },
        options.preserveStyles
      );
    }

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    triggerBlobDownload(blob, `${safeBase}.xlsx`);
    return;
  }

  const zip = new JSZip();
  const usedFileNames = new Set<string>();

  for (const grp of activeGroups) {
    const wb = new ExcelJS.Workbook();
    wb.creator = 'SheetCraft';
    wb.created = new Date();

    writeRichWorksheet(
      wb,
      grp.sheetName,
      {
        richRows: grp.richRows,
        richColumns: grp.richColumns,
        merges: grp.merges,
        views: grp.views,
        pageSetup: grp.pageSetup,
        properties: grp.properties,
        tabColor: grp.tabColor,
      },
      options.preserveStyles
    );

    const buffer = await wb.xlsx.writeBuffer();
    const rawFileBase = grp.name.replace(/[\\/?*[\]:<>|"]/g, '_').trim() || 'Sheet';
    let candidate = `${rawFileBase}.xlsx`;
    let idx = 2;
    while (usedFileNames.has(candidate.toLowerCase())) {
      candidate = `${rawFileBase}_${idx}.xlsx`;
      idx++;
    }
    usedFileNames.add(candidate.toLowerCase());
    zip.file(candidate, buffer);
  }

  const zipBlob = await zip.generateAsync({ type: 'blob' });
  triggerBlobDownload(zipBlob, `${safeBase}.zip`);
}

function applySampleTableFormatting(
  ws: ExcelJS.Worksheet,
  headerBgArgb: string,
  colWidths: number[],
  currencyCols: number[],
  dateCols: number[]
) {
  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFD1D5DB' } },
    left: { style: 'thin', color: { argb: 'FFD1D5DB' } },
    bottom: { style: 'thin', color: { argb: 'FFD1D5DB' } },
    right: { style: 'thin', color: { argb: 'FFD1D5DB' } },
  };

  colWidths.forEach((w, idx) => {
    ws.getColumn(idx + 1).width = w;
  });

  ws.views = [{ state: 'frozen', ySplit: 1 }];

  ws.eachRow((row, rowNumber) => {
    row.height = rowNumber === 1 ? 26 : 21;
    row.eachCell((cell, colNumber) => {
      cell.border = thinBorder;
      if (rowNumber === 1) {
        cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: headerBgArgb } };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      } else {
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
        if (rowNumber % 2 === 1) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
        }
        if (currencyCols.includes(colNumber)) {
          cell.numFmt = '"Rp "#,##0';
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
        } else if (dateCols.includes(colNumber)) {
          cell.numFmt = 'dd/mm/yyyy';
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
        } else if (typeof cell.value === 'number') {
          cell.numFmt = '#,##0';
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
        } else {
          cell.alignment = { vertical: 'middle', horizontal: 'left' };
        }
      }
    });
  });
}

export function createSampleWorkbooks(): ParsedWorkbook[] {
  const wb1 = new ExcelJS.Workbook();
  const wb1Id = generateId('wb');

  // Sheet 1: Cabang Jakarta
  const sJkt = wb1.addWorksheet('Cabang_Jakarta');
  sJkt.addRows([
    ['Tanggal', 'Kode_Transaksi', 'Produk', 'Kategori', 'Cabang', 'Qty', 'Total_Harga'],
    [new Date('2026-01-05'), 'TRX-1001', 'Laptop Pro 14', 'Elektronik', 'Jakarta', 3, 45000000],
    [new Date('2026-01-07'), 'TRX-1002', 'Monitor 27 UHD', 'Elektronik', 'Jakarta', 5, 22500000],
    [new Date('2026-01-11'), 'TRX-1003', 'Kursi Ergonomis', 'Furnitur', 'Jakarta', 4, 12800000],
    [new Date('2026-01-14'), 'TRX-1004', 'Meja Kerja Oak', 'Furnitur', 'Jakarta', 2, 7400000],
    [new Date('2026-01-19'), 'TRX-1005', 'Keyboard Mekanikal', 'Aksesoris', 'Jakarta', 8, 9600000],
  ]);
  applySampleTableFormatting(sJkt, 'FF15803D', [14, 16, 22, 14, 13, 8, 18], [7], [1]);

  // Sheet 2: Cabang Bandung (has extra Sales_PIC column)
  const sBdg = wb1.addWorksheet('Cabang_Bandung');
  sBdg.addRows([
    ['Tanggal', 'Kode_Transaksi', 'Produk', 'Kategori', 'Cabang', 'Qty', 'Total_Harga', 'Sales_PIC'],
    [new Date('2026-01-06'), 'TRX-2001', 'Laptop Pro 14', 'Elektronik', 'Bandung', 2, 30000000, 'Rina S.'],
    [new Date('2026-01-09'), 'TRX-2002', 'Mouse Wireless', 'Aksesoris', 'Bandung', 12, 4800000, 'Dimas P.'],
    [new Date('2026-01-15'), 'TRX-2003', 'Kursi Ergonomis', 'Furnitur', 'Bandung', 3, 9600000, 'Rina S.'],
    [new Date('2026-01-21'), 'TRX-2004', 'Webcam 4K', 'Aksesoris', 'Bandung', 6, 8400000, 'Budi W.'],
  ]);
  applySampleTableFormatting(sBdg, 'FF0F766E', [14, 16, 22, 14, 13, 8, 18, 15], [7], [1]);

  // Sheet 3: Cabang Surabaya (reordered Cabang column)
  const sSby = wb1.addWorksheet('Cabang_Surabaya');
  sSby.addRows([
    ['Tanggal', 'Kode_Transaksi', 'Cabang', 'Produk', 'Kategori', 'Qty', 'Total_Harga'],
    [new Date('2026-01-08'), 'TRX-3001', 'Surabaya', 'Monitor 27 UHD', 'Elektronik', 4, 18000000],
    [new Date('2026-01-12'), 'TRX-3002', 'Surabaya', 'Meja Kerja Oak', 'Furnitur', 5, 18500000],
    [new Date('2026-01-18'), 'TRX-3003', 'Surabaya', 'Docking USB-C', 'Aksesoris', 7, 10500000],
    [new Date('2026-01-25'), 'TRX-3004', 'Surabaya', 'Laptop Pro 14', 'Elektronik', 1, 15000000],
  ]);
  applySampleTableFormatting(sSby, 'FF1E40AF', [14, 16, 13, 22, 14, 8, 18], [7], [1]);

  // Workbook 2: Rekap Kontrak (styled for Split testing)
  const wb2 = new ExcelJS.Workbook();
  const wb2Id = generateId('wb');
  const sKon = wb2.addWorksheet('Semua_Kontrak');
  sKon.addRows([
    ['Kode', 'Wilayah', 'Divisi', 'Status', 'Bulan', 'Nilai_Kontrak'],
    ['CTR-01', 'Jawa Barat', 'Retail', 'Lunas', 'Januari', 24500000],
    ['CTR-02', 'DKI Jakarta', 'Korporat', 'Lunas', 'Januari', 82000000],
    ['CTR-03', 'Jawa Timur', 'Retail', 'Proses', 'Januari', 19200000],
    ['CTR-04', 'DKI Jakarta', 'Retail', 'Lunas', 'Februari', 31000000],
    ['CTR-05', 'Jawa Barat', 'Korporat', 'Proses', 'Februari', 54000000],
    ['CTR-06', 'Bali', 'Retail', 'Lunas', 'Februari', 16800000],
    ['CTR-07', 'Jawa Timur', 'Korporat', 'Lunas', 'Maret', 67500000],
    ['CTR-08', 'Bali', 'Korporat', 'Menunggu', 'Maret', 41000000],
    ['CTR-09', 'DKI Jakarta', 'Pemerintah', 'Lunas', 'Maret', 95000000],
  ]);
  applySampleTableFormatting(sKon, 'FF1E293B', [12, 18, 15, 13, 13, 20], [6], []);

  // Color-code Status column in sample Rekap Kontrak to show cell-level fill preservation
  sKon.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;
    const statusCell = row.getCell(4);
    if (statusCell.value === 'Lunas') {
      statusCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
      statusCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF166534' } };
    } else if (statusCell.value === 'Proses') {
      statusCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
      statusCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF92400E' } };
    } else {
      statusCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
      statusCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF991B1B' } };
    }
  });

  return [
    {
      id: wb1Id,
      fileName: 'Penjualan_Cabang_Jan2026.xlsx',
      fileSize: 28410,
      sheets: wb1.worksheets.map((ws) =>
        extractRichSheetFromExcelJS(ws, wb1Id, 'Penjualan_Cabang_Jan2026.xlsx')
      ),
    },
    {
      id: wb2Id,
      fileName: 'Rekap_Kontrak_Q1.xlsx',
      fileSize: 16240,
      sheets: wb2.worksheets.map((ws) =>
        extractRichSheetFromExcelJS(ws, wb2Id, 'Rekap_Kontrak_Q1.xlsx')
      ),
    },
  ];
}
