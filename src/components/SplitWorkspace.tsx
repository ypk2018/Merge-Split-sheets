import { useEffect, useMemo, useState } from 'react';
import {
  CheckSquare,
  Download,
  FileSpreadsheet,
  FolderArchive,
  Layers,
  Square,
} from 'lucide-react';
import type { ParsedSheet, SplitMethod, SplitOptions, SplitOutputFormat } from '../types/excel';
import { computeSplitGroups, exportSplitGroups, getHeadersAtRow } from '../utils/excelEngine';
import { DataTablePreview } from './DataTablePreview';

interface SplitWorkspaceProps {
  allSheets: ParsedSheet[];
  inspectedSheetId?: string | null;
  previewIntentToken?: number;
  onNotify: (message: string) => void;
}

const SPLIT_METHODS: { value: SplitMethod; label: string }[] = [
  { value: 'by-column', label: 'Berdasarkan Nilai Kolom' },
  { value: 'by-rows', label: 'Berdasarkan Jumlah Baris' },
  { value: 'by-parts', label: 'Bagi Rata N Bagian' },
];

export function SplitWorkspace({
  allSheets,
  inspectedSheetId,
  previewIntentToken = 0,
  onNotify,
}: SplitWorkspaceProps) {
  const [sourceSheetId, setSourceSheetId] = useState<string>(
    () => inspectedSheetId || allSheets[0]?.id || ''
  );
  const [options, setOptions] = useState<SplitOptions>({
    method: 'by-column',
    columnIndex: 1,
    rowsPerPart: 3,
    numberOfParts: 3,
    headerRowCount: 1,
    emptyValueLabel: 'Tanpa_Kategori',
    preserveStyles: true,
    preserveFormulas: true,
    outputFormat: 'single-xlsx',
    outputFileName: 'Hasil_Pisah',
  });
  const [excludedGroupNames, setExcludedGroupNames] = useState<Set<string>>(new Set());
  const [previewGroupId, setPreviewGroupId] = useState<string>('');
  const [isExporting, setIsExporting] = useState(false);

  // Sync when user clicks a sheet in the sidebar
  useEffect(() => {
    if (previewIntentToken > 0 && inspectedSheetId) {
      setSourceSheetId(inspectedSheetId);
      setExcludedGroupNames(new Set());
    }
  }, [previewIntentToken, inspectedSheetId]);

  const sourceSheet = useMemo(() => {
    const found = allSheets.find((s) => s.id === sourceSheetId);
    return found ?? allSheets[0] ?? null;
  }, [allSheets, sourceSheetId]);

  useEffect(() => {
    if (sourceSheet && sourceSheet.id !== sourceSheetId) {
      setSourceSheetId(sourceSheet.id);
    }
  }, [sourceSheet, sourceSheetId]);

  useEffect(() => {
    if (sourceSheet && options.columnIndex >= sourceSheet.colCount) {
      setOptions((prev) => ({ ...prev, columnIndex: 0 }));
    }
    setExcludedGroupNames(new Set());
  }, [sourceSheet, options.columnIndex]);

  const rawGroups = useMemo(
    () => computeSplitGroups(sourceSheet, options),
    [sourceSheet, options]
  );

  const groups = useMemo(
    () =>
      rawGroups.map((g) => ({
        ...g,
        selected: !excludedGroupNames.has(g.name),
      })),
    [rawGroups, excludedGroupNames]
  );

  const activePreviewGroup = useMemo(() => {
    return groups.find((g) => g.id === previewGroupId) ?? groups[0] ?? null;
  }, [groups, previewGroupId]);

  const selectedGroups = useMemo(() => groups.filter((g) => g.selected), [groups]);

  const totalExportRows = useMemo(
    () => selectedGroups.reduce((sum, g) => sum + g.rowCount, 0),
    [selectedGroups]
  );

  const toggleGroup = (name: string) => {
    setExcludedGroupNames((prev) => {
      const next = new Set(prev);
      if (next.has(name)) next.delete(name);
      else next.add(name);
      return next;
    });
  };

  const selectAllGroups = () => setExcludedGroupNames(new Set());
  const clearAllGroups = () =>
    setExcludedGroupNames(new Set(rawGroups.map((g) => g.name)));

  const handleExport = async () => {
    if (selectedGroups.length === 0) return;
    setIsExporting(true);
    try {
      await exportSplitGroups(groups, options);
      const ext = options.outputFormat === 'single-xlsx' ? 'xlsx' : 'zip';
      onNotify(
        `Berhasil memisahkan menjadi ${selectedGroups.length} ${
          options.outputFormat === 'single-xlsx' ? 'sheet dalam 1 file' : 'file Excel terpisah'
        } (${options.outputFileName || 'Hasil_Pisah'}.${ext})`
      );
    } finally {
      setIsExporting(false);
    }
  };

  const availableColumns = useMemo(() => {
    if (!sourceSheet) return [];
    return getHeadersAtRow(sourceSheet, options.headerRowCount);
  }, [sourceSheet, options.headerRowCount]);

  return (
    <div className="space-y-4">
      {/* Header & CTA */}
      <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 pb-4">
        <div>
          <h1 className="text-lg font-bold tracking-tight text-slate-900 text-balance">
            Pisah Satu Sheet Menjadi Banyak Sheet atau File
          </h1>
          <div className="mt-1.5 flex flex-wrap items-center gap-2 text-xs text-slate-500 tabular-nums">
            <span>{selectedGroups.length} dari {groups.length} pecahan dipilih</span>
            <span aria-hidden="true">·</span>
            <span>{totalExportRows.toLocaleString('id-ID')} total baris data</span>
            {options.preserveStyles && (
              <>
                <span aria-hidden="true">·</span>
                <span className="font-medium text-emerald-700">Format &amp; gaya sel dipertahankan</span>
              </>
            )}
            <span aria-hidden="true">·</span>
            <span>
              Output: {options.outputFormat === 'single-xlsx' ? '1 Workbook (.xlsx)' : 'Arsip Terpisah (.zip)'}
            </span>
          </div>
        </div>

        <button
          type="button"
          onClick={() => void handleExport()}
          disabled={selectedGroups.length === 0 || isExporting}
          className="inline-flex items-center gap-2 rounded-md bg-emerald-700 px-4 py-2.5 text-xs font-semibold text-white transition-colors hover:bg-emerald-800 disabled:cursor-not-allowed disabled:bg-slate-300 disabled:text-slate-500 whitespace-nowrap shrink-0"
        >
          <Download className="h-4 w-4" />
          {isExporting
            ? 'Memproses...'
            : options.outputFormat === 'single-xlsx'
              ? `Unduh ${selectedGroups.length} Sheet (.xlsx)`
              : `Unduh ${selectedGroups.length} File (.zip)`}
        </button>
      </div>

      {/* Split Configuration Bar */}
      <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-5">
        <div className="grid gap-5 md:grid-cols-12">
          {/* Source Sheet & Header Rows */}
          <div className="md:col-span-5 space-y-3">
            <div>
              <label
                htmlFor="split-source-sheet"
                className="block text-xs font-semibold text-slate-900"
              >
                Pilih Sheet Sumber
              </label>
              <select
                id="split-source-sheet"
                value={sourceSheet?.id ?? ''}
                onChange={(e) => {
                  setSourceSheetId(e.target.value);
                  setExcludedGroupNames(new Set());
                }}
                className="mt-1.5 w-full rounded-md border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-900 focus:border-emerald-600 focus:outline-none focus:ring-1 focus:ring-emerald-600"
              >
                {allSheets.map((s) => (
                  <option key={s.id} value={s.id}>
                    {s.fileName} — {s.sheetName} ({s.rowCount} baris)
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label
                htmlFor="split-header-rows"
                className="block text-[11px] font-medium text-slate-600"
              >
                Baris Header / Judul (diulang di tiap pecahan)
              </label>
              <select
                id="split-header-rows"
                value={options.headerRowCount}
                onChange={(e) => {
                  setOptions((prev) => ({
                    ...prev,
                    headerRowCount: Number(e.target.value),
                  }));
                  setExcludedGroupNames(new Set());
                }}
                className="mt-1 w-full rounded-md border border-slate-200 bg-white px-3 py-1.5 text-xs text-slate-900 focus:border-emerald-600 focus:outline-none focus:ring-1 focus:ring-emerald-600"
              >
                <option value={0}>Tanpa Header (0 baris)</option>
                <option value={1}>Baris 1 (Header standar)</option>
                <option value={2}>Baris 1–2 (Judul + Header tabel)</option>
                <option value={3}>Baris 1–3 (Kop laporan 2 baris + Header)</option>
              </select>
            </div>
          </div>

          {/* Split Method & Target Parameter */}
          <div className="md:col-span-7 space-y-3">
            <span className="block text-xs font-semibold text-slate-900">
              Metode Pemisahan
            </span>
            <div className="grid grid-cols-1 gap-1.5 rounded-lg bg-slate-100 p-1 sm:grid-cols-3">
              {SPLIT_METHODS.map((m) => (
                <button
                  key={m.value}
                  type="button"
                  onClick={() => {
                    setOptions((prev) => ({ ...prev, method: m.value }));
                    setExcludedGroupNames(new Set());
                  }}
                  className={`rounded-md px-3 py-2 text-xs font-medium transition-colors whitespace-nowrap truncate ${
                    options.method === m.value
                      ? 'bg-white text-slate-900 shadow-sm'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {m.label}
                </button>
              ))}
            </div>

            {options.method === 'by-column' && (
              <div className="grid gap-3 sm:grid-cols-2">
                <div>
                  <label
                    htmlFor="split-col-select"
                    className="block text-[11px] font-medium text-slate-600"
                  >
                    Kolom Acuan Pemisahan
                  </label>
                  <select
                    id="split-col-select"
                    value={options.columnIndex}
                    onChange={(e) => {
                      setOptions((prev) => ({
                        ...prev,
                        columnIndex: Number(e.target.value),
                      }));
                      setExcludedGroupNames(new Set());
                    }}
                    className="mt-1 w-full rounded-md border border-slate-200 bg-white px-3 py-1.5 text-xs text-slate-900 focus:border-emerald-600 focus:outline-none focus:ring-1 focus:ring-emerald-600"
                  >
                    {availableColumns.map((col, idx) => (
                      <option key={`${col}-${idx}`} value={idx}>
                        {col}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label
                    htmlFor="split-empty-label"
                    className="block text-[11px] font-medium text-slate-600"
                  >
                    Label Jika Sel Kosong
                  </label>
                  <input
                    id="split-empty-label"
                    type="text"
                    value={options.emptyValueLabel}
                    onChange={(e) =>
                      setOptions((prev) => ({ ...prev, emptyValueLabel: e.target.value }))
                    }
                    className="mt-1 w-full rounded-md border border-slate-200 px-3 py-1.5 text-xs text-slate-900 focus:border-emerald-600 focus:outline-none focus:ring-1 focus:ring-emerald-600"
                  />
                </div>
              </div>
            )}

            {options.method === 'by-rows' && (
              <div className="max-w-xs">
                <label
                  htmlFor="split-rows-count"
                  className="block text-[11px] font-medium text-slate-600"
                >
                  Maksimal Baris per Sheet / File
                </label>
                <input
                  id="split-rows-count"
                  type="number"
                  min={1}
                  max={100000}
                  value={options.rowsPerPart}
                  onChange={(e) => {
                    setOptions((prev) => ({
                      ...prev,
                      rowsPerPart: Math.max(1, Number(e.target.value) || 1),
                    }));
                    setExcludedGroupNames(new Set());
                  }}
                  className="mt-1 w-full rounded-md border border-slate-200 px-3 py-1.5 font-mono text-xs text-slate-900 tabular-nums focus:border-emerald-600 focus:outline-none focus:ring-1 focus:ring-emerald-600"
                />
              </div>
            )}

            {options.method === 'by-parts' && (
              <div className="max-w-xs">
                <label
                  htmlFor="split-parts-count"
                  className="block text-[11px] font-medium text-slate-600"
                >
                  Jumlah Bagian (Bagi Rata)
                </label>
                <input
                  id="split-parts-count"
                  type="number"
                  min={1}
                  max={200}
                  value={options.numberOfParts}
                  onChange={(e) => {
                    setOptions((prev) => ({
                      ...prev,
                      numberOfParts: Math.max(1, Number(e.target.value) || 1),
                    }));
                    setExcludedGroupNames(new Set());
                  }}
                  className="mt-1 w-full rounded-md border border-slate-200 px-3 py-1.5 font-mono text-xs text-slate-900 tabular-nums focus:border-emerald-600 focus:outline-none focus:ring-1 focus:ring-emerald-600"
                />
              </div>
            )}
          </div>
        </div>

        {/* Preserve Format Checkboxes */}
        <div className="flex flex-wrap gap-x-6 gap-y-2 border-t border-slate-100 pt-4">
          <label className="inline-flex cursor-pointer items-center gap-2 text-xs font-medium text-slate-800">
            <input
              type="checkbox"
              checked={options.preserveStyles}
              onChange={(e) =>
                setOptions((prev) => ({ ...prev, preserveStyles: e.target.checked }))
              }
              className="h-4 w-4 rounded border-slate-300 accent-emerald-700"
            />
            Pertahankan format asli (font, warna, border, lebar kolom, tinggi baris, merged cells)
          </label>

          <label className="inline-flex cursor-pointer items-center gap-2 text-xs text-slate-700">
            <input
              type="checkbox"
              checked={options.preserveFormulas}
              onChange={(e) =>
                setOptions((prev) => ({ ...prev, preserveFormulas: e.target.checked }))
              }
              className="h-4 w-4 rounded border-slate-300 accent-emerald-700"
            />
            Pertahankan formula (sesuaikan referensi baris)
          </label>
        </div>

        {/* Output format row */}
        <div className="grid gap-4 border-t border-slate-100 pt-4 sm:grid-cols-12 sm:items-end">
          <div className="sm:col-span-7">
            <span className="block text-[11px] font-medium text-slate-600">
              Format Hasil Pemisahan
            </span>
            <div className="mt-1 grid grid-cols-1 gap-1.5 rounded-lg bg-slate-100 p-1 sm:grid-cols-2">
              {([
                {
                  id: 'single-xlsx',
                  label: '1 File Excel (Banyak Sheet)',
                  Icon: Layers,
                },
                {
                  id: 'zip-xlsx',
                  label: 'Banyak File Excel (.zip)',
                  Icon: FolderArchive,
                },
              ] as { id: SplitOutputFormat; label: string; Icon: typeof Layers }[]).map(
                ({ id, label, Icon }) => (
                  <button
                    key={id}
                    type="button"
                    onClick={() => setOptions((prev) => ({ ...prev, outputFormat: id }))}
                    className={`inline-flex items-center justify-center gap-2 rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                      options.outputFormat === id
                        ? 'bg-white text-slate-900 shadow-sm'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    <Icon className="h-3.5 w-3.5" />
                    {label}
                  </button>
                )
              )}
            </div>
          </div>

          <div className="sm:col-span-5">
            <label
              htmlFor="split-output-filename"
              className="block text-[11px] font-medium text-slate-600"
            >
              Nama File Output
            </label>
            <input
              id="split-output-filename"
              type="text"
              value={options.outputFileName}
              onChange={(e) =>
                setOptions((prev) => ({ ...prev, outputFileName: e.target.value }))
              }
              placeholder="Hasil_Pisah"
              className="mt-1 w-full rounded-md border border-slate-200 px-3 py-2 text-xs text-slate-900 focus:border-emerald-600 focus:outline-none focus:ring-1 focus:ring-emerald-600"
            />
          </div>
        </div>
      </div>

      {/* Split Groups Inspector + Table Preview */}
      <div className="grid gap-6 lg:grid-cols-12 items-start">
        {/* Group List */}
        <div className="lg:col-span-4 rounded-lg border border-slate-200 bg-white overflow-hidden">
          <div className="flex items-center justify-between border-b border-slate-200 px-4 py-3">
            <h2 className="text-xs font-semibold text-slate-900">
              Daftar Pecahan ({groups.length})
            </h2>
            <div className="flex items-center gap-2.5 text-xs">
              <button
                type="button"
                onClick={selectAllGroups}
                className="font-medium text-emerald-700 hover:text-emerald-800 whitespace-nowrap"
              >
                Semua
              </button>
              <span className="text-slate-300" aria-hidden="true">|</span>
              <button
                type="button"
                onClick={clearAllGroups}
                className="font-medium text-slate-500 hover:text-slate-800 whitespace-nowrap"
              >
                Batal
              </button>
            </div>
          </div>

          <div className="max-h-[460px] divide-y divide-slate-100 overflow-y-auto sheet-scroll">
            {groups.length === 0 ? (
              <div className="px-4 py-10 text-center text-xs text-slate-500">
                Sheet ini tidak memiliki baris data untuk dipisahkan.
              </div>
            ) : (
              groups.map((grp) => {
                const isViewing = activePreviewGroup?.id === grp.id;
                return (
                  <div
                    key={grp.id}
                    className={`flex items-center gap-2.5 px-3 py-2.5 transition-colors ${
                      isViewing ? 'bg-emerald-50/70' : 'hover:bg-slate-50'
                    }`}
                  >
                    <button
                      type="button"
                      onClick={() => toggleGroup(grp.name)}
                      aria-label={`Sertakan ${grp.name}`}
                      className="shrink-0 p-0.5 text-slate-400 hover:text-slate-700"
                    >
                      {grp.selected ? (
                        <CheckSquare className="h-4 w-4 text-emerald-700" />
                      ) : (
                        <Square className="h-4 w-4 text-slate-300" />
                      )}
                    </button>

                    <button
                      type="button"
                      onClick={() => setPreviewGroupId(grp.id)}
                      className="min-w-0 flex-1 text-left"
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span
                          className={`truncate text-xs font-semibold ${
                            grp.selected ? 'text-slate-900' : 'text-slate-400 line-through'
                          }`}
                        >
                          {grp.name}
                        </span>
                        <span className="shrink-0 font-mono text-[11px] text-slate-500 tabular-nums">
                          {grp.rowCount.toLocaleString('id-ID')} brs
                        </span>
                      </div>
                      <p className="mt-0.5 flex items-center gap-1 truncate text-[11px] text-slate-500">
                        <FileSpreadsheet className="h-3 w-3 shrink-0 text-slate-400" />
                        <span className="truncate font-mono">{grp.sheetName}</span>
                      </p>
                    </button>
                  </div>
                );
              })
            )}
          </div>
        </div>

        {/* Group Data Preview */}
        <div className="lg:col-span-8 space-y-2 min-w-0">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <h2 className="text-xs font-semibold text-slate-800">
              {activePreviewGroup
                ? `Pratinjau Pecahan: ${activePreviewGroup.name}`
                : 'Pratinjau Pecahan'}
            </h2>
            {activePreviewGroup && (
              <span className="text-xs text-slate-500 tabular-nums">
                Tab Excel: <span className="font-mono text-slate-800">{activePreviewGroup.sheetName}</span> ·{' '}
                {activePreviewGroup.rowCount.toLocaleString('id-ID')} baris
              </span>
            )}
          </div>

          <DataTablePreview
            headers={activePreviewGroup?.headers ?? []}
            rows={activePreviewGroup?.rows ?? []}
            displayRows={activePreviewGroup?.displayRows}
            previewStyles={activePreviewGroup?.previewStyles}
            emptyTitle="Tidak ada pecahan untuk dipratinjau"
            emptyDescription="Pilih sheet sumber yang memiliki baris data atau ubah pengaturan pemisahan."
            maxHeightClass="max-h-[430px]"
          />
        </div>
      </div>
    </div>
  );
}
