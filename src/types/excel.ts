import type ExcelJS from 'exceljs';

export type CellValue = string | number | boolean | null | undefined;

export interface MergeRange {
  top: number; // 1-based
  left: number; // 1-based
  bottom: number; // 1-based
  right: number; // 1-based
}

export interface RichCell {
  rawValue: CellValue;
  displayText: string;
  excelValue: ExcelJS.CellValue;
  style: Partial<ExcelJS.Style>;
  isFormula?: boolean;
}

export interface RichRow {
  height?: number;
  hidden?: boolean;
  outlineLevel?: number;
  cells: RichCell[];
}

export interface RichColumn {
  width?: number;
  hidden?: boolean;
  style?: Partial<ExcelJS.Style>;
}

export interface ParsedSheet {
  id: string;
  workbookId: string;
  fileName: string;
  sheetName: string;
  // Flat values for quick table preview / search / grouping
  rows: CellValue[][];
  displayRows: string[][];
  rowCount: number;
  colCount: number;
  headers: string[];
  // Full fidelity Excel structure for lossless formatting export
  richRows: RichRow[];
  richColumns: RichColumn[];
  merges: MergeRange[];
  views: Partial<ExcelJS.WorksheetView>[];
  pageSetup?: Partial<ExcelJS.PageSetup>;
  properties?: Partial<ExcelJS.WorksheetProperties>;
  tabColor?: Partial<ExcelJS.Color>;
}

export interface ParsedWorkbook {
  id: string;
  fileName: string;
  fileSize: number;
  sheets: ParsedSheet[];
}

export type AppMode = 'merge' | 'split';

export type MergeHeaderMode = 'smart-union' | 'first-sheet' | 'raw';

export interface MergeOptions {
  headerMode: MergeHeaderMode;
  headerRowCount: number;
  includeSourceFile: boolean;
  includeSourceSheet: boolean;
  skipEmptyRows: boolean;
  preserveStyles: boolean;
  preserveFormulas: boolean;
  outputSheetName: string;
  outputFileName: string;
  outputFormat: 'xlsx' | 'csv';
}

export interface MergeResult {
  headers: string[];
  rows: CellValue[][];
  displayRows: string[][];
  previewStyles: Partial<ExcelJS.Style>[][];
  richRows: RichRow[];
  richColumns: RichColumn[];
  merges: MergeRange[];
  views: Partial<ExcelJS.WorksheetView>[];
  pageSetup?: Partial<ExcelJS.PageSetup>;
  properties?: Partial<ExcelJS.WorksheetProperties>;
  sourceSheetCount: number;
  skippedEmptyRows: number;
}

export type SplitMethod = 'by-column' | 'by-rows' | 'by-parts';
export type SplitOutputFormat = 'single-xlsx' | 'zip-xlsx';

export interface SplitOptions {
  method: SplitMethod;
  columnIndex: number;
  rowsPerPart: number;
  numberOfParts: number;
  headerRowCount: number;
  emptyValueLabel: string;
  preserveStyles: boolean;
  preserveFormulas: boolean;
  outputFormat: SplitOutputFormat;
  outputFileName: string;
}

export interface SplitGroup {
  id: string;
  name: string;
  sheetName: string;
  rowCount: number;
  headers: string[];
  rows: CellValue[][];
  displayRows: string[][];
  previewStyles: Partial<ExcelJS.Style>[][];
  richRows: RichRow[];
  richColumns: RichColumn[];
  merges: MergeRange[];
  views: Partial<ExcelJS.WorksheetView>[];
  pageSetup?: Partial<ExcelJS.PageSetup>;
  properties?: Partial<ExcelJS.WorksheetProperties>;
  tabColor?: Partial<ExcelJS.Color>;
  selected: boolean;
}
