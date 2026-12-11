import { useEffect, useMemo, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  CheckSquare,
  Download,
  Eye,
  FileSpreadsheet,
  Square,
} from 'lucide-react';
import type { MergeHeaderMode, MergeOptions, ParsedSheet } from '../types/excel';
import { exportMergedWorkbook, mergeSheets } from '../utils/excelEngine';
import { DataTablePreview } from './DataTablePreview';

interface MergeWorkspaceProps {
  allSheets: ParsedSheet[];
  orderedSheetIds: string[];
  selectedSheetIds: Set<string>;
  inspectedSheetId: string | null;
  previewIntentToken: number;
  onSelectInspectSheet: (sheetId: string) => void;
  onToggleSheet: (sheetId: string) => void;
  onSelectAll: () => void;
  onClearSelection: () => void;
  onMoveSheet: (sheetId: string, direction: 'up' | 'down') => void;
  onNotify: (message: string) => void;
}

const HEADER_MODE_OPTIONS: { value: MergeHeaderMode; label: string; hint: string }[] = [
  {
    value: 'smart-union',
    label: 'Cocokkan Nama Kolom',
    hint: 'Menyelaraskan kolom berdasarkan nama header sambil mempertahankan format tiap sel, warna, border, dan lebar kolom.',
  },
  {
    value: 'first-sheet',
    label: 'Ikuti Sheet Pertama',
    hint: 'Menggunakan header serta format kop/banner sheet #1 dan menggabungkan baris data dari sheet berikutnya.',
  },
  {
    value: 'raw',
    label: 'Gabung Mentah',
    hint: 'Menumpuk seluruh baris, judul, dan sel tergabung (merged cells) dari tiap sheet secara utuh.',
  },
];

export function MergeWorkspace({
  allSheets,
  orderedSheetIds,
  selectedSheetIds,
  inspectedSheetId,
  previewIntentToken,
  onSelectInspectSheet,
  onToggleSheet,
  onSelectAll,
  onClearSelection,
  onMoveSheet,
  onNotify,
}: MergeWorkspaceProps) {
  const [options, setOptions] = useState<MergeOptions>({
    headerMode: 'smart-union',
    headerRowCount: 1,
    includeSourceFile: false,
    includeSourceSheet: true,
    skipEmptyRows: true,
    preserveStyles: true,
    preserveFormulas: true,
    outputSheetName: 'Gabungan_Data',
    outputFileName: 'Hasil_Gabungan',
    outputFormat: 'xlsx',
  });
  const [previewTab, setPreviewTab] = useState<'merged' | 'source'>('merged');
  const [isExporting, setIsExporting] = useState(false);

  const orderedSheets = useMemo(() => {
    const map = new Map(allSheets.map((s) => [s.id, s]));
    return orderedSheetIds
      .map((id) => map.get(id))
      .filter((s): s is ParsedSheet => Boolean(s));
  }, [allSheets, orderedSheetIds]);

  const activeSheets = useMemo(
    () => orderedSheets.filter((s) => selectedSheetIds.has(s.id)),
    [orderedSheets, selectedSheetIds]
  );

  const mergeResult = useMemo(
    () => mergeSheets(activeSheets, options),
    [activeSheets, options]
  );

  const inspectedSheet = useMemo(() => {
    return (
      allSheets.find((s) => s.id === inspectedSheetId) ??
      activeSheets[0] ??
      allSheets[0] ??
      null
    );
  }, [allSheets, activeSheets, inspectedSheetId]);

  // Switch to source sheet preview only when user explicitly clicks a sheet in the sidebar
  useEffect(() => {
    if (previewIntentToken > 0 && inspectedSheetId) {
      setPreviewTab('source');
    }
  }, [previewIntentToken, inspectedSheetId]);

  // If merge result becomes empty while uploaded sheets have 1 row only, automatically switch to raw or show clear fallback
  const hasOnlySingleRowSheets =
    activeSheets.length > 0 &&
    mergeResult.rows.length === 0 &&
    options.headerMode !== 'raw' &&
    activeSheets.some((s) => s.rowCount > 0);

  const activeModeHint =
    HEADER_MODE_OPTIONS.find((m) => m.value === options.headerMode)?.hint ?? '';

  const handleDownload = async () => {
    if (activeSheets.length === 0 || mergeResult.rows.length === 0) return;
    setIsExporting(true);
    try {
      await exportMergedWorkbook(mergeResult, options);
      const ext = options.outputFormat === 'csv' ? 'csv' : 'xlsx';
      onNotify(
        `Berhasil mengekspor ${mergeResult.rows.length.toLocaleString('id-ID')} baris dari ${activeSheets.length} sheet ke ${options.outputFileName || 'Hasil_Gabungan'}.${ext}`
      );
    } finally {
      setIsExporting(false);
    }
  };

  // Source sheet preview rows (show all rows including row 1 so nothing is hidden)
  const sourcePreviewData = useMemo(() => {
    if (!inspectedSheet) {
      return { headers: [], rows: [], displayRows: [], previewStyles: [] };
    }
    const headers = Array.from({ length: inspectedSheet.colCount }, (_, i) => {
      const colLetter = String.fromCharCode(65 + (i % 26));
      return inspectedSheet.colCount <= 26 ? `Kolom ${colLetter}` : `Kolom ${i + 1}`;
    });
    return {
      headers,
      rows: inspectedSheet.rows,
      displayRows: inspectedSheet.displayRows,
      previewStyles: inspectedSheet.richRows.map((r) => r.cells.map((c) => c.style)),
    };
  }, [inspectedSheet]);

  return (
    <div className="space-y-4">
      {/* Page Title & Action Strip */}
      <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 pb-4">
        <div>
          <h1 className="text-lg font-bold tracking-tight text-slate-900 text-balance">
            Gabung Banyak Sheet Menjadi Satu Sheet
          </h1>
          <div className="mt-1 flex flex-wrap items-center gap-2 text-xs text-slate-500 tabular-nums">
            <span>{activeSheets.length} dari {orderedSheets.length} sheet dipilih</span>
            <span aria-hidden="true">·</span>
            <span>{mergeResult.rows.length.toLocaleString('id-ID')} baris hasil</span>
            <span aria-hidden="true">·</span>
            <span>{mergeResult.headers.length} kolom</span>
            {options.preserveStyles && options.outputFormat === 'xlsx' && (
              <>
                <span aria-hidden="true">·</span>
                <span className="font-medium text-emerald-700">Format &amp; gaya sel dipertahankan</span>
              </>
            )}
          </div>
        </div>

        <button
          type="button"
          onClick={() => void handleDownload()}
          disabled={activeSheets.length === 0 || mergeResult.rows.length === 0 || isExporting}
          className="inline-flex items-center gap-2 rounded-md bg-emerald-700 px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-emerald-800 disabled:cursor-not-allowed disabled:bg-slate-300 disabled:text-slate-500 whitespace-nowrap shrink-0"
        >
          <Download className="h-4 w-4" />
          {isExporting ? 'Menyusun File...' : `Unduh 1 Sheet (.${options.outputFormat})`}
        </button>
      </div>

      {/* Main Configuration Grid: Compact so Preview Table sits Above the Fold */}
      <div className="grid gap-4 lg:grid-cols-12">
        {/* Left: Sheet Picker & Ordering */}
        <div className="lg:col-span-5 flex flex-col rounded-lg border border-slate-200 bg-white">
          <div className="flex items-center justify-between border-b border-slate-200 px-3.5 py-2.5">
            <h2 className="text-xs font-semibold text-slate-900">
              Urutan &amp; Pilihan Sheet
            </h2>
            <div className="flex items-center gap-2.5 text-xs">
              <button
                type="button"
                onClick={() => {
                  onSelectAll();
                  setPreviewTab('merged');
                }}
                className="font-medium text-emerald-700 hover:text-emerald-800 whitespace-nowrap shrink-0"
              >
                Pilih Semua
              </button>
              <span className="text-slate-300" aria-hidden="true">|</span>
              <button
                type="button"
                onClick={onClearSelection}
                className="font-medium text-slate-500 hover:text-slate-800 whitespace-nowrap shrink-0"
              >
                Kosongkan
              </button>
            </div>
          </div>

          <div className="max-h-[205px] divide-y divide-slate-100 overflow-y-auto sheet-scroll">
            {orderedSheets.map((sheet, idx) => {
              const checked = selectedSheetIds.has(sheet.id);
              return (
                <div
                  key={sheet.id}
                  className={`flex items-center justify-between gap-2 px-3.5 py-2 transition-colors ${
                    checked ? 'bg-white' : 'bg-slate-50/70 opacity-70'
                  }`}
                >
                  <button
                    type="button"
                    onClick={() => {
                      onToggleSheet(sheet.id);
                      setPreviewTab('merged');
                    }}
                    className="flex min-w-0 flex-1 items-center gap-2.5 text-left"
                  >
                    {checked ? (
                      <CheckSquare className="h-4 w-4 shrink-0 text-emerald-700" />
                    ) : (
                      <Square className="h-4 w-4 shrink-0 text-slate-400" />
                    )}
                    <div className="min-w-0 flex-1">
                      <div className="flex items-center gap-1.5">
                        <FileSpreadsheet className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                        <span className="truncate text-xs font-semibold text-slate-900">
                          {sheet.sheetName}
                        </span>
                      </div>
                      <p className="truncate text-[11px] text-slate-500 tabular-nums">
                        {sheet.fileName} · {sheet.rowCount.toLocaleString('id-ID')} brs · {sheet.colCount} kol
                      </p>
                    </div>
                  </button>

                  <div className="flex items-center gap-1 shrink-0">
                    <button
                      type="button"
                      onClick={() => {
                        onSelectInspectSheet(sheet.id);
                        setPreviewTab('source');
                      }}
                      title="Lihat isi asli sheet ini"
                      aria-label={`Lihat ${sheet.sheetName}`}
                      className="inline-flex h-6 w-6 items-center justify-center rounded border border-slate-200 text-slate-500 hover:bg-slate-50 hover:text-emerald-700"
                    >
                      <Eye className="h-3 w-3" />
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onMoveSheet(sheet.id, 'up');
                        setPreviewTab('merged');
                      }}
                      disabled={idx === 0}
                      title="Geser ke atas"
                      aria-label={`Geser ${sheet.sheetName} ke atas`}
                      className="inline-flex h-6 w-6 items-center justify-center rounded border border-slate-200 text-slate-500 hover:bg-slate-50 hover:text-slate-900 disabled:cursor-not-allowed disabled:opacity-30"
                    >
                      <ArrowUp className="h-3 w-3" />
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onMoveSheet(sheet.id, 'down');
                        setPreviewTab('merged');
                      }}
                      disabled={idx === orderedSheets.length - 1}
                      title="Geser ke bawah"
                      aria-label={`Geser ${sheet.sheetName} ke bawah`}
                      className="inline-flex h-6 w-6 items-center justify-center rounded border border-slate-200 text-slate-500 hover:bg-slate-50 hover:text-slate-900 disabled:cursor-not-allowed disabled:opacity-30"
                    >
                      <ArrowDown className="h-3 w-3" />
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        </div>

        {/* Right: Merge Options */}
        <div className="lg:col-span-7 flex flex-col justify-between rounded-lg border border-slate-200 bg-white p-4 space-y-3">
          <div>
            <div className="flex flex-wrap items-center justify-between gap-2">
              <label className="block text-xs font-semibold text-slate-900">
                Penyelarasan Header Antar Sheet
              </label>
              {options.headerMode !== 'raw' && (
                <div className="flex items-center gap-2">
                  <label
                    htmlFor="merge-header-rows"
                    className="text-[11px] font-medium text-slate-600 whitespace-nowrap"
                  >
                    Baris Header:
                  </label>
                  <select
                    id="merge-header-rows"
                    value={options.headerRowCount}
                    onChange={(e) => {
                      setOptions((prev) => ({
                        ...prev,
                        headerRowCount: Number(e.target.value),
                      }));
                      setPreviewTab('merged');
                    }}
                    className="rounded border border-slate-200 bg-white px-2 py-1 text-xs text-slate-800 focus:border-emerald-600 focus:outline-none"
                  >
                    <option value={1}>Baris 1 (Standar)</option>
                    <option value={2}>Baris 2 (Ada judul baris 1)</option>
                    <option value={3}>Baris 3 (Ada kop 2 baris)</option>
                  </select>
                </div>
              )}
            </div>

            <div className="mt-1.5 grid grid-cols-1 gap-1 rounded-lg bg-slate-100 p-1 sm:grid-cols-3">
              {HEADER_MODE_OPTIONS.map((item) => {
                const active = options.headerMode === item.value;
                return (
                  <button
                    key={item.value}
                    type="button"
                    onClick={() => {
                      setOptions((prev) => ({ ...prev, headerMode: item.value }));
                      setPreviewTab('merged');
                    }}
                    className={`rounded-md px-2.5 py-1.5 text-xs font-medium transition-colors whitespace-nowrap truncate ${
                      active
                        ? 'bg-white text-slate-900 shadow-sm'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {item.label}
                  </button>
                );
              })}
            </div>
            <p className="mt-1.5 text-[11px] text-slate-500">{activeModeHint}</p>
          </div>

          <div className="flex flex-wrap gap-x-4 gap-y-2 border-t border-slate-100 pt-3">
            <label className="inline-flex cursor-pointer items-center gap-1.5 text-xs font-medium text-slate-800">
              <input
                type="checkbox"
                checked={options.preserveStyles}
                onChange={(e) =>
                  setOptions((prev) => ({
                    ...prev,
                    preserveStyles: e.target.checked,
                  }))
                }
                className="h-3.5 w-3.5 rounded border-slate-300 accent-emerald-700"
              />
              Pertahankan format asli
            </label>

            <label className="inline-flex cursor-pointer items-center gap-1.5 text-xs text-slate-700">
              <input
                type="checkbox"
                checked={options.preserveFormulas}
                onChange={(e) =>
                  setOptions((prev) => ({
                    ...prev,
                    preserveFormulas: e.target.checked,
                  }))
                }
                className="h-3.5 w-3.5 rounded border-slate-300 accent-emerald-700"
              />
              Formula
            </label>

            <label className="inline-flex cursor-pointer items-center gap-1.5 text-xs text-slate-700">
              <input
                type="checkbox"
                checked={options.includeSourceSheet}
                onChange={(e) => {
                  setOptions((prev) => ({
                    ...prev,
                    includeSourceSheet: e.target.checked,
                  }));
                  setPreviewTab('merged');
                }}
                className="h-3.5 w-3.5 rounded border-slate-300 accent-emerald-700"
              />
              Kolom <span className="font-mono text-[11px] text-slate-900">Sumber_Sheet</span>
            </label>

            <label className="inline-flex cursor-pointer items-center gap-1.5 text-xs text-slate-700">
              <input
                type="checkbox"
                checked={options.includeSourceFile}
                onChange={(e) => {
                  setOptions((prev) => ({
                    ...prev,
                    includeSourceFile: e.target.checked,
                  }));
                  setPreviewTab('merged');
                }}
                className="h-3.5 w-3.5 rounded border-slate-300 accent-emerald-700"
              />
              Kolom <span className="font-mono text-[11px] text-slate-900">Sumber_File</span>
            </label>

            <label className="inline-flex cursor-pointer items-center gap-1.5 text-xs text-slate-700">
              <input
                type="checkbox"
                checked={options.skipEmptyRows}
                onChange={(e) => {
                  setOptions((prev) => ({
                    ...prev,
                    skipEmptyRows: e.target.checked,
                  }));
                  setPreviewTab('merged');
                }}
                className="h-3.5 w-3.5 rounded border-slate-300 accent-emerald-700"
              />
              Abaikan baris kosong
            </label>
          </div>

          <div className="grid gap-3 border-t border-slate-100 pt-3 sm:grid-cols-3">
            <div>
              <label
                htmlFor="merge-file-name"
                className="block text-[11px] font-medium text-slate-600"
              >
                Nama File Output
              </label>
              <input
                id="merge-file-name"
                type="text"
                value={options.outputFileName}
                onChange={(e) =>
                  setOptions((prev) => ({ ...prev, outputFileName: e.target.value }))
                }
                placeholder="Hasil_Gabungan"
                className="mt-1 w-full rounded-md border border-slate-200 px-2.5 py-1.5 text-xs text-slate-900 focus:border-emerald-600 focus:outline-none focus:ring-1 focus:ring-emerald-600"
              />
            </div>

            <div>
              <label
                htmlFor="merge-sheet-name"
                className="block text-[11px] font-medium text-slate-600"
              >
                Nama Tab Sheet Tunggal
              </label>
              <input
                id="merge-sheet-name"
                type="text"
                maxLength={31}
                value={options.outputSheetName}
                onChange={(e) =>
                  setOptions((prev) => ({ ...prev, outputSheetName: e.target.value }))
                }
                placeholder="Gabungan_Data"
                className="mt-1 w-full rounded-md border border-slate-200 px-2.5 py-1.5 text-xs text-slate-900 focus:border-emerald-600 focus:outline-none focus:ring-1 focus:ring-emerald-600"
              />
            </div>

            <div>
              <span className="block text-[11px] font-medium text-slate-600">
                Format Ekspor
              </span>
              <div className="mt-1 grid grid-cols-2 gap-1 rounded-md bg-slate-100 p-0.5">
                {(['xlsx', 'csv'] as const).map((fmt) => (
                  <button
                    key={fmt}
                    type="button"
                    onClick={() =>
                      setOptions((prev) => ({ ...prev, outputFormat: fmt }))
                    }
                    className={`rounded py-1 text-xs font-medium uppercase transition-colors ${
                      options.outputFormat === fmt
                        ? 'bg-white text-slate-900 shadow-sm'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    .{fmt}
                  </button>
                ))}
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Warning if headerRowCount skipped all rows on a 1-row / header-only sheet */}
      {hasOnlySingleRowSheets && (
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-md border border-amber-200 bg-amber-50 px-4 py-2.5 text-xs text-amber-900">
          <span>
            Sheet yang dipilih hanya memiliki {options.headerRowCount} baris (atau baris data di bawah baris header kosong). Gunakan mode <strong>Gabung Mentah</strong> jika ingin menyertakan seluruh baris apa adanya.
          </span>
          <button
            type="button"
            onClick={() => {
              setOptions((prev) => ({ ...prev, headerMode: 'raw' }));
              setPreviewTab('merged');
            }}
            className="rounded-md bg-amber-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-amber-800 whitespace-nowrap"
          >
            Aktifkan Gabung Mentah
          </button>
        </div>
      )}

      {/* Live Preview Table with Switcher between Merged Output and Raw Source Sheet */}
      <div className="space-y-2">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-1 rounded-lg bg-slate-100 p-1">
            <button
              type="button"
              onClick={() => setPreviewTab('merged')}
              className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                previewTab === 'merged'
                  ? 'bg-white text-slate-900 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Pratinjau Hasil Gabungan ({mergeResult.rows.length.toLocaleString('id-ID')} baris)
            </button>
            {inspectedSheet && (
              <button
                type="button"
                onClick={() => setPreviewTab('source')}
                className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                  previewTab === 'source'
                    ? 'bg-white text-slate-900 shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Data Asli: {inspectedSheet.sheetName} ({inspectedSheet.rowCount.toLocaleString('id-ID')} baris)
              </button>
            )}
          </div>

          <span className="text-xs text-slate-500 font-mono">
            {previewTab === 'merged'
              ? `Sheet Output: ${options.outputSheetName || 'Gabungan_Data'}`
              : `${inspectedSheet?.fileName ?? ''} · ${inspectedSheet?.sheetName ?? ''}`}
          </span>
        </div>

        {previewTab === 'merged' ? (
          <DataTablePreview
            headers={mergeResult.headers}
            rows={mergeResult.rows}
            displayRows={mergeResult.displayRows}
            previewStyles={mergeResult.previewStyles}
            emptyTitle="Belum ada baris hasil gabungan"
            emptyDescription="Pastikan minimal satu sheet dicentang atau ubah Baris Header / mode ke Gabung Mentah jika sheet Anda tidak memiliki baris header."
          />
        ) : (
          <DataTablePreview
            headers={sourcePreviewData.headers}
            rows={sourcePreviewData.rows}
            displayRows={sourcePreviewData.displayRows}
            previewStyles={sourcePreviewData.previewStyles}
            emptyTitle="Sheet ini kosong"
            emptyDescription="Tidak ada sel berisi data pada sheet yang dipilih."
          />
        )}
      </div>
    </div>
  );
}
