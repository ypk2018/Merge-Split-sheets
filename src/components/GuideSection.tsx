import { ArrowRight, FileSpreadsheet, Layers, Lock, Scissors } from 'lucide-react';
import type { AppMode } from '../types/excel';

interface GuideSectionProps {
  onStartMode: (mode: AppMode) => void;
  onLoadSample: () => void;
}

export function GuideSection({ onStartMode, onLoadSample }: GuideSectionProps) {
  return (
    <div className="mx-auto max-w-4xl space-y-10 py-4">
      <div className="border-b border-slate-200 pb-6">
        <h1 className="text-2xl font-bold tracking-tight text-slate-900 text-balance">
          Panduan Penggunaan SheetCraft
        </h1>
        <p className="mt-2 max-w-2xl text-sm leading-relaxed text-slate-600">
          Alat kerja lokal untuk menggabungkan beberapa sheet atau file Excel menjadi satu sheet terstruktur, maupun memecah satu sheet besar menjadi banyak sheet atau arsip file terpisah.
        </p>
      </div>

      <div className="grid gap-8 md:grid-cols-2">
        {/* Merge guide */}
        <section className="rounded-lg border border-slate-200 bg-white p-6">
          <div className="mb-4 flex items-center gap-3">
            <div className="flex h-9 w-9 items-center justify-center rounded-md bg-emerald-50 text-emerald-700">
              <Layers className="h-4.5 w-4.5" />
            </div>
            <h2 className="text-base font-semibold text-slate-900">
              01. Gabung Banyak Sheet ke Satu Sheet
            </h2>
          </div>
          <ol className="space-y-3 text-sm text-slate-600">
            <li className="flex gap-2.5">
              <span className="font-mono text-xs font-semibold text-emerald-700 pt-0.5">1.</span>
              <span>Unggah satu file Excel berisi banyak sheet, atau beberapa file Excel sekaligus (.xlsx, .xls, .csv).</span>
            </li>
            <li className="flex gap-2.5">
              <span className="font-mono text-xs font-semibold text-emerald-700 pt-0.5">2.</span>
              <span>Centang sheet yang ingin digabungkan dan atur urutannya bila perlu.</span>
            </li>
            <li className="flex gap-2.5">
              <span className="font-mono text-xs font-semibold text-emerald-700 pt-0.5">3.</span>
              <span>Pilih mode header: <strong>Cocokkan Nama Kolom</strong> otomatis menyelaraskan kolom meski urutannya berbeda antar sheet.</span>
            </li>
            <li className="flex gap-2.5">
              <span className="font-mono text-xs font-semibold text-emerald-700 pt-0.5">4.</span>
              <span>Aktifkan kolom sumber untuk melacak asal file/sheet tiap baris, lalu unduh sebagai satu file Excel (.xlsx) atau CSV.</span>
            </li>
          </ol>
          <button
            type="button"
            onClick={() => onStartMode('merge')}
            className="mt-6 inline-flex items-center gap-2 rounded-md bg-emerald-700 px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-emerald-800 whitespace-nowrap shrink-0"
          >
            Buka Mode Gabung
            <ArrowRight className="h-3.5 w-3.5" />
          </button>
        </section>

        {/* Split guide */}
        <section className="rounded-lg border border-slate-200 bg-white p-6">
          <div className="mb-4 flex items-center gap-3">
            <div className="flex h-9 w-9 items-center justify-center rounded-md bg-slate-100 text-slate-700">
              <Scissors className="h-4.5 w-4.5" />
            </div>
            <h2 className="text-base font-semibold text-slate-900">
              02. Pisah Satu Sheet ke Banyak Sheet/File
            </h2>
          </div>
          <ol className="space-y-3 text-sm text-slate-600">
            <li className="flex gap-2.5">
              <span className="font-mono text-xs font-semibold text-slate-700 pt-0.5">1.</span>
              <span>Pilih satu sheet sumber dari file yang sudah Anda unggah.</span>
            </li>
            <li className="flex gap-2.5">
              <span className="font-mono text-xs font-semibold text-slate-700 pt-0.5">2.</span>
              <span>Tentukan metode pemisahan: berdasarkan <strong>Nilai Kolom</strong> (mis. Cabang/Kategori), <strong>Jumlah Baris</strong>, atau <strong>Bagi Rata N Bagian</strong>.</span>
            </li>
            <li className="flex gap-2.5">
              <span className="font-mono text-xs font-semibold text-slate-700 pt-0.5">3.</span>
              <span>Periksa pratinjau setiap kelompok pecahan di panel kiri sebelum mengekspor.</span>
            </li>
            <li className="flex gap-2.5">
              <span className="font-mono text-xs font-semibold text-slate-700 pt-0.5">4.</span>
              <span>Pilih hasil unduhan berupa <strong>1 File Excel multi-sheet (.xlsx)</strong> atau <strong>Arsip ZIP (.zip)</strong> berisi file terpisah.</span>
            </li>
          </ol>
          <button
            type="button"
            onClick={() => onStartMode('split')}
            className="mt-6 inline-flex items-center gap-2 rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-800 transition-colors hover:bg-slate-50 whitespace-nowrap shrink-0"
          >
            Buka Mode Pisah
            <ArrowRight className="h-3.5 w-3.5" />
          </button>
        </section>
      </div>

      {/* Privacy & Sample Banner */}
      <div className="flex flex-col items-start justify-between gap-4 rounded-lg border border-slate-200 bg-white p-6 sm:flex-row sm:items-center">
        <div className="flex items-start gap-3.5">
          <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-md bg-slate-100 text-slate-700">
            <Lock className="h-4.5 w-4.5" />
          </div>
          <div>
            <h3 className="text-sm font-semibold text-slate-900">
              Format Asli Utuh &amp; Pemrosesan 100% Lokal
            </h3>
            <p className="mt-0.5 text-xs text-slate-600">
              Font, warna sel, border, lebar kolom, tinggi baris, merged cells, format mata uang/tanggal, hingga formula dipertahankan langsung di browser tanpa mengirim data ke server.
            </p>
          </div>
        </div>
        <button
          type="button"
          onClick={onLoadSample}
          className="inline-flex items-center gap-2 rounded-md border border-slate-300 bg-slate-50 px-4 py-2 text-xs font-semibold text-slate-800 transition-colors hover:bg-slate-100 whitespace-nowrap shrink-0"
        >
          <FileSpreadsheet className="h-3.5 w-3.5 text-emerald-700" />
          Muat Data Contoh
        </button>
      </div>
    </div>
  );
}
