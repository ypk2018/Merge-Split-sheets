import { useCallback, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  FileSpreadsheet,
  Layers,
  Plus,
  Scissors,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { GuideSection } from './components/GuideSection';
import { MergeWorkspace } from './components/MergeWorkspace';
import { SplitWorkspace } from './components/SplitWorkspace';
import type { AppMode, ParsedSheet, ParsedWorkbook } from './types/excel';
import { createSampleWorkbooks, formatBytes, parseExcelFiles } from './utils/excelEngine';

type ActiveView = AppMode | 'guide';

export default function App() {
  const [activeView, setActiveView] = useState<ActiveView>('merge');
  const [workbooks, setWorkbooks] = useState<ParsedWorkbook[]>([]);
  const [orderedSheetIds, setOrderedSheetIds] = useState<string[]>([]);
  const [selectedSheetIds, setSelectedSheetIds] = useState<Set<string>>(new Set());
  const [inspectedSheetId, setInspectedSheetId] = useState<string | null>(null);
  const [previewIntentToken, setPreviewIntentToken] = useState(0);
  const [isDragging, setIsDragging] = useState(false);
  const [isLoadingFiles, setIsLoadingFiles] = useState(false);
  const [feedback, setFeedback] = useState<{ type: 'success' | 'error'; text: string } | null>(
    null
  );

  const fileInputRef = useRef<HTMLInputElement>(null);

  const allSheets: ParsedSheet[] = useMemo(
    () => workbooks.flatMap((wb) => wb.sheets),
    [workbooks]
  );

  const totalRows = useMemo(
    () => allSheets.reduce((sum, s) => sum + s.rowCount, 0),
    [allSheets]
  );

  const showFeedback = useCallback((type: 'success' | 'error', text: string) => {
    setFeedback({ type, text });
  }, []);

  const appendWorkbooks = useCallback(
    (incoming: ParsedWorkbook[]) => {
      if (incoming.length === 0) return;
      const incomingSheetIds = incoming.flatMap((wb) => wb.sheets.map((s) => s.id));

      setWorkbooks((prev) => [...prev, ...incoming]);
      setOrderedSheetIds((prev) => [...prev, ...incomingSheetIds]);
      setSelectedSheetIds((prev) => {
        const next = new Set(prev);
        for (const id of incomingSheetIds) next.add(id);
        return next;
      });
      if (incomingSheetIds.length > 0) {
        setInspectedSheetId(incomingSheetIds[0]);
      }

      if (activeView === 'guide') {
        setActiveView('merge');
      }
    },
    [activeView]
  );

  const handleFilesSelected = useCallback(
    async (fileList: FileList | File[] | null) => {
      if (!fileList || fileList.length === 0) return;
      const filesArray = Array.from(fileList).filter((f) =>
        /\.(xlsx|xlsm|xls|csv|ods)$/i.test(f.name)
      );

      if (filesArray.length === 0) {
        showFeedback(
          'error',
          'Format file tidak didukung. Harap unggah file .xlsx, .xls, atau .csv.'
        );
        return;
      }

      setIsLoadingFiles(true);
      try {
        const parsed = await parseExcelFiles(filesArray);
        const sheetTotal = parsed.reduce((sum, wb) => sum + wb.sheets.length, 0);
        const rowTotal = parsed.reduce(
          (sum, wb) => sum + wb.sheets.reduce((sSum, sh) => sSum + sh.rowCount, 0),
          0
        );
        appendWorkbooks(parsed);
        if (rowTotal === 0) {
          showFeedback(
            'error',
            `${parsed.length} file dimuat (${sheetTotal} sheet), tetapi tidak ditemukan baris data yang terbaca.`
          );
        } else {
          showFeedback(
            'success',
            `${parsed.length} file berhasil dimuat (${sheetTotal} sheet, ${rowTotal.toLocaleString('id-ID')} baris siap diproses).`
          );
        }
      } catch {
        showFeedback(
          'error',
          'Gagal membaca file Excel. Pastikan file tidak rusak atau terproteksi kata sandi.'
        );
      } finally {
        setIsLoadingFiles(false);
        if (fileInputRef.current) {
          fileInputRef.current.value = '';
        }
      }
    },
    [appendWorkbooks, showFeedback]
  );

  const handleLoadSample = useCallback(() => {
    const sample = createSampleWorkbooks();
    const sheetIds = sample.flatMap((wb) => wb.sheets.map((s) => s.id));
    setWorkbooks(sample);
    setOrderedSheetIds(sheetIds);
    setSelectedSheetIds(new Set(sheetIds));
    setInspectedSheetId(sheetIds[0] ?? null);
    if (activeView === 'guide') {
      setActiveView('merge');
    }
    showFeedback(
      'success',
      'Data contoh dimuat: 2 workbook dengan 4 sheet siap digabung atau dipisahkan.'
    );
  }, [activeView, showFeedback]);

  const handleRemoveWorkbook = useCallback((workbookId: string) => {
    setWorkbooks((prev) => {
      const target = prev.find((w) => w.id === workbookId);
      if (target) {
        const removedIds = new Set(target.sheets.map((s) => s.id));
        setOrderedSheetIds((ids) => ids.filter((id) => !removedIds.has(id)));
        setSelectedSheetIds((sel) => {
          const next = new Set(sel);
          removedIds.forEach((id) => next.delete(id));
          return next;
        });
      }
      return prev.filter((w) => w.id !== workbookId);
    });
  }, []);

  const handleClearAll = useCallback(() => {
    setWorkbooks([]);
    setOrderedSheetIds([]);
    setSelectedSheetIds(new Set());
    setFeedback(null);
  }, []);

  const handleToggleSheet = useCallback((sheetId: string) => {
    setSelectedSheetIds((prev) => {
      const next = new Set(prev);
      if (next.has(sheetId)) next.delete(sheetId);
      else next.add(sheetId);
      return next;
    });
  }, []);

  const handleSelectAllSheets = useCallback(() => {
    setSelectedSheetIds(new Set(allSheets.map((s) => s.id)));
  }, [allSheets]);

  const handleClearSheetSelection = useCallback(() => {
    setSelectedSheetIds(new Set());
  }, []);

  const handleMoveSheet = useCallback((sheetId: string, direction: 'up' | 'down') => {
    setOrderedSheetIds((prev) => {
      const idx = prev.indexOf(sheetId);
      if (idx === -1) return prev;
      const swapIdx = direction === 'up' ? idx - 1 : idx + 1;
      if (swapIdx < 0 || swapIdx >= prev.length) return prev;
      const next = [...prev];
      const temp = next[idx];
      next[idx] = next[swapIdx];
      next[swapIdx] = temp;
      return next;
    });
  }, []);

  const openFilePicker = () => {
    fileInputRef.current?.click();
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    void handleFilesSelected(e.dataTransfer.files);
  };

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (!isDragging) setIsDragging(true);
  };

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.currentTarget.contains(e.relatedTarget as Node)) return;
    setIsDragging(false);
  };

  return (
    <div
      className="min-h-screen flex flex-col bg-slate-50 text-slate-900"
      onDragOver={handleDragOver}
      onDragLeave={handleDragLeave}
      onDrop={handleDrop}
    >
      {/* Hidden global file input */}
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xlsm,.xls,.csv,.ods"
        multiple
        onChange={(e) => void handleFilesSelected(e.target.files)}
        className="hidden"
      />

      {/* Top Navigation Bar (Strict 3-Zone Contract) */}
      <header className="sticky top-0 z-30 flex items-center justify-between gap-8 border-b border-slate-200 bg-white px-6 py-3.5">
        <a
          href="#top"
          onClick={(e) => {
            e.preventDefault();
            setActiveView('merge');
          }}
          className="text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0"
        >
          SheetCraft
        </a>

        <nav className="flex items-center gap-6 text-sm font-medium">
          <button
            type="button"
            onClick={() => setActiveView('merge')}
            className={`border-b-2 py-1 transition-colors whitespace-nowrap shrink-0 ${
              activeView === 'merge'
                ? 'border-emerald-700 text-slate-900 font-semibold'
                : 'border-transparent text-slate-500 hover:text-slate-900'
            }`}
          >
            Gabung Sheet
          </button>
          <button
            type="button"
            onClick={() => setActiveView('split')}
            className={`border-b-2 py-1 transition-colors whitespace-nowrap shrink-0 ${
              activeView === 'split'
                ? 'border-emerald-700 text-slate-900 font-semibold'
                : 'border-transparent text-slate-500 hover:text-slate-900'
            }`}
          >
            Pisah Sheet
          </button>
          <button
            type="button"
            onClick={() => setActiveView('guide')}
            className={`border-b-2 py-1 transition-colors whitespace-nowrap shrink-0 ${
              activeView === 'guide'
                ? 'border-emerald-700 text-slate-900 font-semibold'
                : 'border-transparent text-slate-500 hover:text-slate-900'
            }`}
          >
            Panduan
          </button>
        </nav>

        <div className="flex items-center shrink-0">
          <button
            type="button"
            onClick={openFilePicker}
            className="inline-flex items-center gap-2 rounded-md bg-emerald-700 px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-emerald-800 whitespace-nowrap shrink-0"
          >
            <Upload className="h-3.5 w-3.5" />
            Unggah Excel
          </button>
        </div>
      </header>

      {/* Main Workbench Area */}
      <div className="flex flex-1 flex-col lg:flex-row">
        {/* Left Workspace Sidebar */}
        <aside className="w-full border-b border-slate-200 bg-white lg:w-72 lg:shrink-0 lg:border-b-0 lg:border-r flex flex-col justify-between">
          <div className="p-5 space-y-6">
            {/* Mode Switcher */}
            <div>
              <span className="block text-[11px] font-semibold text-slate-500">
                Alur Kerja
              </span>
              <div className="mt-2 grid grid-cols-2 gap-1 rounded-lg bg-slate-100 p-1">
                <button
                  type="button"
                  onClick={() => setActiveView('merge')}
                  className={`inline-flex items-center justify-center gap-1.5 rounded-md px-3 py-2 text-xs font-medium transition-colors whitespace-nowrap ${
                    activeView === 'merge'
                      ? 'bg-white text-slate-900 shadow-sm'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <Layers className="h-3.5 w-3.5" />
                  Gabung
                </button>
                <button
                  type="button"
                  onClick={() => setActiveView('split')}
                  className={`inline-flex items-center justify-center gap-1.5 rounded-md px-3 py-2 text-xs font-medium transition-colors whitespace-nowrap ${
                    activeView === 'split'
                      ? 'bg-white text-slate-900 shadow-sm'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <Scissors className="h-3.5 w-3.5" />
                  Pisah
                </button>
              </div>
            </div>

            {/* Uploaded Files List */}
            <div className="space-y-3">
              <div className="flex items-center justify-between">
                <span className="text-[11px] font-semibold text-slate-500">
                  File Dimuat ({workbooks.length})
                </span>
                <button
                  type="button"
                  onClick={openFilePicker}
                  className="inline-flex items-center gap-1 text-xs font-medium text-emerald-700 hover:text-emerald-800 whitespace-nowrap"
                >
                  <Plus className="h-3.5 w-3.5" />
                  Tambah File
                </button>
              </div>

              {workbooks.length === 0 ? (
                <div className="rounded-md border border-dashed border-slate-200 bg-slate-50/70 px-4 py-5 text-center">
                  <p className="text-xs text-slate-500">
                    Belum ada file Excel yang dimuat.
                  </p>
                  <button
                    type="button"
                    onClick={handleLoadSample}
                    className="mt-2.5 text-xs font-semibold text-emerald-700 hover:text-emerald-800"
                  >
                    Muat Data Contoh
                  </button>
                </div>
              ) : (
                <div className="space-y-2.5 max-h-[380px] overflow-y-auto sheet-scroll pr-0.5">
                  {workbooks.map((wb) => (
                    <div
                      key={wb.id}
                      className="rounded-md border border-slate-200 bg-slate-50/50 p-3"
                    >
                      <div className="flex items-start justify-between gap-2">
                        <div className="min-w-0 flex-1">
                          <p
                            className="truncate text-xs font-semibold text-slate-900"
                            title={wb.fileName}
                          >
                            {wb.fileName}
                          </p>
                          <p className="mt-0.5 text-[11px] text-slate-500 tabular-nums">
                            {wb.sheets.length} sheet · {formatBytes(wb.fileSize)}
                          </p>
                        </div>
                        <button
                          type="button"
                          onClick={() => handleRemoveWorkbook(wb.id)}
                          aria-label={`Hapus ${wb.fileName}`}
                          className="rounded p-1 text-slate-400 hover:bg-slate-200/70 hover:text-red-600"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </div>

                      <div className="mt-2 space-y-0.5 border-t border-slate-200/70 pt-2">
                        {wb.sheets.map((sh) => {
                          const isInspected = inspectedSheetId === sh.id;
                          return (
                            <button
                              key={sh.id}
                              type="button"
                              onClick={() => {
                                setInspectedSheetId(sh.id);
                                setPreviewIntentToken((t) => t + 1);
                                if (activeView === 'guide') setActiveView('merge');
                              }}
                              className={`flex w-full items-center justify-between gap-2 rounded px-1.5 py-1 text-[11px] transition-colors ${
                                isInspected
                                  ? 'bg-emerald-50 font-semibold text-emerald-900'
                                  : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
                              }`}
                            >
                              <span className="flex min-w-0 items-center gap-1.5">
                                <FileSpreadsheet className="h-3 w-3 shrink-0 text-emerald-700" />
                                <span className="truncate">{sh.sheetName}</span>
                              </span>
                              <span className="shrink-0 font-mono text-[10px] text-slate-400 tabular-nums">
                                {sh.rowCount}×{sh.colCount}
                              </span>
                            </button>
                          );
                        })}
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>

          {/* Sidebar Footer Actions */}
          <div className="border-t border-slate-200 p-5 space-y-2.5">
            {workbooks.length > 0 && (
              <div className="text-[11px] text-slate-500 tabular-nums">
                Total: {allSheets.length} sheet · {totalRows.toLocaleString('id-ID')} baris
              </div>
            )}
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={handleLoadSample}
                className="flex-1 rounded-md border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap"
              >
                Data Contoh
              </button>
              {workbooks.length > 0 && (
                <button
                  type="button"
                  onClick={handleClearAll}
                  className="rounded-md border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-red-600 transition-colors hover:bg-red-50 whitespace-nowrap"
                >
                  Reset
                </button>
              )}
            </div>
          </div>
        </aside>

        {/* Main Content Viewport */}
        <main className="relative flex-1 min-w-0 p-5 lg:p-6">
          {/* Drag Overlay */}
          {isDragging && (
            <div className="pointer-events-none fixed inset-0 z-50 flex items-center justify-center bg-slate-900/20 backdrop-blur-[1px]">
              <div className="rounded-lg border-2 border-dashed border-emerald-600 bg-white px-10 py-8 text-center shadow-lg">
                <Upload className="mx-auto h-8 w-8 text-emerald-700" />
                <p className="mt-3 text-sm font-semibold text-slate-900">
                  Lepaskan file Excel di sini
                </p>
                <p className="mt-1 text-xs text-slate-500">
                  Mendukung .xlsx, .xls, dan .csv
                </p>
              </div>
            </div>
          )}

          {/* Feedback Banner */}
          {feedback && (
            <div
              role="status"
              className={`mb-6 flex items-center justify-between gap-3 rounded-md border px-4 py-2.5 text-xs ${
                feedback.type === 'error'
                  ? 'border-red-200 bg-red-50 text-red-800'
                  : 'border-emerald-200 bg-emerald-50 text-emerald-900'
              }`}
            >
              <div className="flex items-center gap-2">
                {feedback.type === 'error' ? (
                  <AlertCircle className="h-4 w-4 shrink-0 text-red-600" />
                ) : (
                  <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-700" />
                )}
                <span>{feedback.text}</span>
              </div>
              <button
                type="button"
                onClick={() => setFeedback(null)}
                aria-label="Tutup notifikasi"
                className="rounded p-0.5 hover:bg-black/5"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
          )}

          {activeView === 'guide' ? (
            <GuideSection
              onStartMode={(mode) => setActiveView(mode)}
              onLoadSample={handleLoadSample}
            />
          ) : workbooks.length === 0 ? (
            /* Empty State / Focal Dropzone */
            <div className="mx-auto max-w-3xl py-8">
              <div className="rounded-lg border-2 border-dashed border-slate-300 bg-white px-6 py-14 text-center transition-colors hover:border-emerald-500">
                <div className="mx-auto flex h-12 w-12 items-center justify-center rounded-lg bg-emerald-50 text-emerald-700">
                  <FileSpreadsheet className="h-6 w-6" />
                </div>
                <h1 className="mt-4 text-2xl font-bold tracking-tight text-slate-900 text-balance">
                  {activeView === 'merge'
                    ? 'Gabungkan Banyak Sheet Menjadi Satu Sheet'
                    : 'Pisahkan Satu Sheet Menjadi Banyak Sheet atau File'}
                </h1>
                <p className="mx-auto mt-2 max-w-lg text-sm text-slate-600">
                  Seret dan lepaskan satu atau beberapa file Excel (.xlsx, .xls, .csv) ke area ini. Semua proses dilakukan langsung di browser tanpa mengunggah data ke server.
                </p>

                <div className="mt-7 flex flex-wrap items-center justify-center gap-3">
                  <button
                    type="button"
                    onClick={openFilePicker}
                    disabled={isLoadingFiles}
                    className="inline-flex items-center gap-2 rounded-md bg-emerald-700 px-5 py-2.5 text-xs font-semibold text-white transition-colors hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap"
                  >
                    <Upload className="h-4 w-4" />
                    {isLoadingFiles ? 'Membaca File...' : 'Pilih File Excel'}
                  </button>
                  <button
                    type="button"
                    onClick={handleLoadSample}
                    className="inline-flex items-center gap-2 rounded-md border border-slate-300 bg-white px-5 py-2.5 text-xs font-semibold text-slate-800 transition-colors hover:bg-slate-50 whitespace-nowrap"
                  >
                    Coba dengan Data Contoh
                  </button>
                </div>

                <div className="mt-8 flex flex-wrap items-center justify-center gap-3 text-xs text-slate-500">
                  <span>Multi-sheet &amp; multi-file</span>
                  <span aria-hidden="true">·</span>
                  <span>Penyelarasan kolom otomatis</span>
                  <span aria-hidden="true">·</span>
                  <span>Ekspor .xlsx, .csv, atau .zip</span>
                </div>
              </div>
            </div>
          ) : activeView === 'merge' ? (
            <MergeWorkspace
              allSheets={allSheets}
              orderedSheetIds={orderedSheetIds}
              selectedSheetIds={selectedSheetIds}
              inspectedSheetId={inspectedSheetId}
              previewIntentToken={previewIntentToken}
              onSelectInspectSheet={(id) => {
                setInspectedSheetId(id);
                setPreviewIntentToken((t) => t + 1);
              }}
              onToggleSheet={handleToggleSheet}
              onSelectAll={handleSelectAllSheets}
              onClearSelection={handleClearSheetSelection}
              onMoveSheet={handleMoveSheet}
              onNotify={(msg) => showFeedback('success', msg)}
            />
          ) : (
            <SplitWorkspace
              allSheets={allSheets}
              inspectedSheetId={inspectedSheetId}
              previewIntentToken={previewIntentToken}
              onNotify={(msg) => showFeedback('success', msg)}
            />
          )}
        </main>
      </div>
    </div>
  );
}
