import { useMemo, useState } from 'react';
import type ExcelJS from 'exceljs';
import { ChevronLeft, ChevronRight, Search, Table } from 'lucide-react';
import type { CellValue } from '../types/excel';

interface DataTablePreviewProps {
  headers: string[];
  rows: CellValue[][];
  displayRows?: string[][];
  previewStyles?: Partial<ExcelJS.Style>[][];
  emptyTitle?: string;
  emptyDescription?: string;
  maxHeightClass?: string;
}

const PAGE_SIZE = 50;

export function DataTablePreview({
  headers,
  rows,
  displayRows,
  previewStyles,
  emptyTitle = 'Belum ada data untuk ditampilkan',
  emptyDescription = 'Pilih minimal satu sheet atau unggah file Excel untuk melihat pratinjau tabel.',
  maxHeightClass = 'max-h-[480px]',
}: DataTablePreviewProps) {
  const [searchQuery, setSearchQuery] = useState('');
  const [page, setPage] = useState(1);

  const indexedRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const mapped = rows.map((row, idx) => ({
      row,
      displayRow: displayRows?.[idx],
      styleRow: previewStyles?.[idx],
      originalIndex: idx,
    }));

    if (!q) return mapped;
    return mapped.filter((entry) =>
      entry.row.some((cell, cIdx) => {
        const disp = entry.displayRow?.[cIdx] ?? '';
        return (
          String(cell ?? '').toLowerCase().includes(q) ||
          disp.toLowerCase().includes(q)
        );
      })
    );
  }, [rows, displayRows, previewStyles, searchQuery]);

  const totalPages = Math.max(1, Math.ceil(indexedRows.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);

  const visibleEntries = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return indexedRows.slice(start, start + PAGE_SIZE);
  }, [indexedRows, safePage]);

  const handleSearchChange = (val: string) => {
    setSearchQuery(val);
    setPage(1);
  };

  if (headers.length === 0 && rows.length === 0) {
    return (
      <div className="flex flex-col items-center justify-center rounded-lg border border-slate-200 bg-white px-6 py-16 text-center">
        <div className="mb-3 flex h-10 w-10 items-center justify-center rounded-lg bg-slate-100 text-slate-500">
          <Table className="h-5 w-5" />
        </div>
        <p className="text-sm font-semibold text-slate-900">{emptyTitle}</p>
        <p className="mt-1 max-w-md text-xs text-slate-500">{emptyDescription}</p>
      </div>
    );
  }

  return (
    <div className="flex flex-col rounded-lg border border-slate-200 bg-white overflow-hidden">
      {/* Table toolbar */}
      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 bg-slate-50/70 px-4 py-2.5">
        <div className="relative min-w-[220px] flex-1 max-w-xs">
          <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => handleSearchChange(e.target.value)}
            placeholder="Cari isi sel atau kata kunci..."
            className="w-full rounded-md border border-slate-200 bg-white py-1.5 pl-8 pr-3 text-xs text-slate-800 placeholder:text-slate-400 focus:border-emerald-600 focus:outline-none focus:ring-1 focus:ring-emerald-600"
          />
        </div>

        <div className="flex items-center gap-4 text-xs text-slate-500 tabular-nums">
          <span>
            Menampilkan {indexedRows.length === 0 ? 0 : (safePage - 1) * PAGE_SIZE + 1}–
            {Math.min(safePage * PAGE_SIZE, indexedRows.length)} dari{' '}
            <strong className="font-semibold text-slate-800">
              {indexedRows.length.toLocaleString('id-ID')}
            </strong>{' '}
            baris
          </span>

          {totalPages > 1 && (
            <div className="flex items-center gap-1">
              <button
                type="button"
                onClick={() => setPage((p) => Math.max(1, p - 1))}
                disabled={safePage <= 1}
                aria-label="Halaman sebelumnya"
                className="inline-flex h-7 w-7 items-center justify-center rounded border border-slate-200 bg-white text-slate-600 hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-40"
              >
                <ChevronLeft className="h-3.5 w-3.5" />
              </button>
              <span className="px-2 font-mono text-[11px] text-slate-600">
                {safePage}/{totalPages}
              </span>
              <button
                type="button"
                onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                disabled={safePage >= totalPages}
                aria-label="Halaman berikutnya"
                className="inline-flex h-7 w-7 items-center justify-center rounded border border-slate-200 bg-white text-slate-600 hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-40"
              >
                <ChevronRight className="h-3.5 w-3.5" />
              </button>
            </div>
          )}
        </div>
      </div>

      {/* Scrollable grid */}
      <div className={`overflow-auto sheet-scroll ${maxHeightClass}`}>
        <table className="w-full border-collapse text-left text-xs">
          <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700 shadow-[0_1px_0_0_#e2e8f0]">
            <tr>
              <th className="w-12 border-r border-slate-200 bg-slate-100 px-3 py-2.5 text-center font-mono text-[11px] font-medium text-slate-500 tabular-nums">
                #
              </th>
              {headers.map((header, idx) => (
                <th
                  key={`${header}-${idx}`}
                  className="whitespace-nowrap border-r border-slate-200 px-3 py-2.5 font-semibold text-slate-800 last:border-r-0"
                >
                  {header}
                </th>
              ))}
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100 bg-white">
            {visibleEntries.length === 0 ? (
              <tr>
                <td
                  colSpan={headers.length + 1}
                  className="px-4 py-10 text-center text-xs text-slate-500"
                >
                  Tidak ada baris yang cocok dengan pencarian &ldquo;{searchQuery}&rdquo;.
                </td>
              </tr>
            ) : (
              visibleEntries.map((entry, rIdx) => {
                const displayRowNum = (safePage - 1) * PAGE_SIZE + rIdx + 1;
                return (
                  <tr
                    key={entry.originalIndex}
                    className="transition-colors hover:bg-emerald-50/40"
                  >
                    <td className="border-r border-slate-100 bg-slate-50/50 px-3 py-2 text-center font-mono text-[11px] text-slate-400 tabular-nums">
                      {displayRowNum}
                    </td>
                    {headers.map((_, cIdx) => {
                      const val = entry.row[cIdx];
                      const formatted = entry.displayRow?.[cIdx];
                      const cellStyle = entry.styleRow?.[cIdx];

                      const isNumeric =
                        typeof val === 'number' ||
                        (typeof val === 'string' &&
                          val.trim() !== '' &&
                          !Number.isNaN(Number(val)) &&
                          /^-?\d+(\.\d+)?$/.test(val.trim()));

                      const alignClass =
                        cellStyle?.alignment?.horizontal === 'right'
                          ? 'text-right'
                          : cellStyle?.alignment?.horizontal === 'center'
                            ? 'text-center'
                            : isNumeric
                              ? 'text-right'
                              : 'text-left';

                      const fontClass = [
                        cellStyle?.font?.bold ? 'font-semibold' : '',
                        cellStyle?.font?.italic ? 'italic' : '',
                        isNumeric ? 'font-mono tabular-nums text-slate-800' : 'text-slate-700',
                      ]
                        .filter(Boolean)
                        .join(' ');

                      const displayContent =
                        formatted && formatted !== ''
                          ? formatted
                          : val === null || val === undefined || val === ''
                            ? ''
                            : typeof val === 'number'
                              ? val.toLocaleString('id-ID')
                              : String(val);

                      return (
                        <td
                          key={cIdx}
                          className={`max-w-[260px] truncate border-r border-slate-100 px-3 py-2 last:border-r-0 ${alignClass} ${fontClass}`}
                          title={displayContent}
                        >
                          {displayContent === '' ? (
                            <span className="text-slate-300">—</span>
                          ) : (
                            displayContent
                          )}
                        </td>
                      );
                    })}
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
}
