import React from 'react';
import {
  ExternalLink,
  FileSpreadsheet,
  FileText,
  FolderSync,
  Image as ImageIcon,
  MessageCircle,
  RefreshCw,
  Share2,
} from 'lucide-react';

interface ExportToolbarProps {
  label?: string;
  onExportDocx?: () => void;
  onExportXlsx: () => void;
  onExportXls: () => void;
  onExportPng: () => void;
  onExportJpg: () => void;
  onExportTxt?: () => void;
  onSendWhatsApp?: () => void;
  wpsLinkedName?: string | null;
  wpsAutoSync?: boolean;
  wpsBusy?: boolean;
  inIframe?: boolean;
  canShareApk?: boolean;
  onSaveSameWps?: () => void;
  onChangeWpsFile?: () => void;
  onToggleWpsAutoSync?: () => void;
  onShareWpsApk?: () => void;
  disabled?: boolean;
}

export const ExportToolbar: React.FC<ExportToolbarProps> = ({
  label = 'Ekspor PC & Bagikan:',
  onExportDocx,
  onExportXlsx,
  onExportXls,
  onExportPng,
  onExportJpg,
  onExportTxt,
  onSendWhatsApp,
  wpsLinkedName,
  wpsAutoSync,
  wpsBusy = false,
  inIframe = false,
  canShareApk = false,
  onSaveSameWps,
  onChangeWpsFile,
  onToggleWpsAutoSync,
  onShareWpsApk,
  disabled = false,
}) => {
  const fullTabHref = typeof window !== 'undefined' ? window.location.href : '/';

  return (
    <div className="flex flex-wrap items-center gap-2">
      {label && (
        <span className="text-xs font-semibold text-slate-500 dark:text-slate-400 mr-1 whitespace-nowrap">
          {label}
        </span>
      )}

      {onSaveSameWps && (
        <div className="inline-flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            disabled={disabled || wpsBusy}
            onClick={onSaveSameWps}
            title={
              wpsLinkedName
                ? `Timpa langsung file "${wpsLinkedName}" tanpa membuat download baru`
                : 'Simpan langsung ke 1 file WPS/XLS tetap tanpa membuat download ganda'
            }
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-teal-600 dark:border-teal-500 bg-teal-600 hover:bg-teal-700 text-white text-xs font-semibold transition-colors disabled:opacity-45 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <FolderSync className="w-3.5 h-3.5" />
            <span>
              {wpsBusy
                ? 'Menyimpan WPS...'
                : wpsLinkedName
                ? `Save WPS (${wpsLinkedName})`
                : 'Save WPS (File Sama · Tanpa Download)'}
            </span>
          </button>

          {wpsLinkedName && onToggleWpsAutoSync && (
            <button
              type="button"
              disabled={disabled || wpsBusy}
              onClick={onToggleWpsAutoSync}
              className={`inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                wpsAutoSync
                  ? 'border-emerald-300 dark:border-emerald-700 bg-emerald-50 dark:bg-emerald-950/50 text-emerald-800 dark:text-emerald-200'
                  : 'border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-600 dark:text-slate-300'
              }`}
            >
              <RefreshCw className="w-3 h-3" />
              <span>{wpsAutoSync ? 'Auto-Sync: ON' : 'Auto-Sync: OFF'}</span>
            </button>
          )}

          {wpsLinkedName && onChangeWpsFile && (
            <button
              type="button"
              disabled={disabled || wpsBusy}
              onClick={onChangeWpsFile}
              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-slate-50 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-200 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <span>Ganti File</span>
            </button>
          )}

          {onShareWpsApk && canShareApk && (
            <button
              type="button"
              disabled={disabled || wpsBusy}
              onClick={onShareWpsApk}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-orange-300 dark:border-orange-700 bg-orange-50 dark:bg-orange-950/50 hover:bg-orange-100 text-orange-900 dark:text-orange-200 text-xs font-semibold transition-colors disabled:opacity-45 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Share2 className="w-3.5 h-3.5" />
              <span>Buka di APK WPS</span>
            </button>
          )}

          {inIframe && !wpsLinkedName && (
            <a
              href={fullTabHref}
              target="_blank"
              rel="noopener noreferrer"
              title="Buka di tab penuh agar browser PC bisa menimpa langsung file WPS lokal"
              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-sky-300 dark:border-sky-700 bg-sky-50 dark:bg-sky-950/40 hover:bg-sky-100 text-sky-900 dark:text-sky-200 text-xs font-semibold transition-colors whitespace-nowrap shrink-0"
            >
              <ExternalLink className="w-3 h-3" />
              <span>Tab Penuh PC</span>
            </a>
          )}
        </div>
      )}

      {onExportDocx && (
        <button
          type="button"
          disabled={disabled}
          onClick={onExportDocx}
          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-blue-200 dark:border-blue-800 bg-blue-50/70 dark:bg-blue-950/40 hover:bg-blue-100 dark:hover:bg-blue-900/60 text-blue-900 dark:text-blue-100 text-xs font-semibold transition-colors disabled:opacity-45 whitespace-nowrap shrink-0 cursor-pointer"
        >
          <FileText className="w-3.5 h-3.5 text-blue-600 dark:text-blue-400" />
          <span>MS Word (.docx)</span>
        </button>
      )}

      <button
        type="button"
        disabled={disabled}
        onClick={onExportXlsx}
        className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-slate-50 dark:hover:bg-slate-700 text-slate-800 dark:text-slate-100 text-xs font-semibold transition-colors disabled:opacity-45 whitespace-nowrap shrink-0 cursor-pointer"
      >
        <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />
        <span>WPS / Excel (.xlsx)</span>
      </button>

      <button
        type="button"
        disabled={disabled}
        onClick={onExportXls}
        className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-slate-50 dark:hover:bg-slate-700 text-slate-800 dark:text-slate-100 text-xs font-semibold transition-colors disabled:opacity-45 whitespace-nowrap shrink-0 cursor-pointer"
      >
        <FileSpreadsheet className="w-3.5 h-3.5 text-teal-600 dark:text-teal-400" />
        <span>Download .xls</span>
      </button>

      <button
        type="button"
        disabled={disabled}
        onClick={onExportPng}
        className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-slate-50 dark:hover:bg-slate-700 text-slate-800 dark:text-slate-100 text-xs font-semibold transition-colors disabled:opacity-45 whitespace-nowrap shrink-0 cursor-pointer"
      >
        <ImageIcon className="w-3.5 h-3.5 text-sky-600 dark:text-sky-400" />
        <span>Gambar PNG</span>
      </button>

      <button
        type="button"
        disabled={disabled}
        onClick={onExportJpg}
        className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-slate-50 dark:hover:bg-slate-700 text-slate-800 dark:text-slate-100 text-xs font-semibold transition-colors disabled:opacity-45 whitespace-nowrap shrink-0 cursor-pointer"
      >
        <ImageIcon className="w-3.5 h-3.5 text-indigo-600 dark:text-indigo-400" />
        <span>Gambar JPG</span>
      </button>

      {onExportTxt && (
        <button
          type="button"
          disabled={disabled}
          onClick={onExportTxt}
          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-slate-50 dark:hover:bg-slate-700 text-slate-800 dark:text-slate-100 text-xs font-semibold transition-colors disabled:opacity-45 whitespace-nowrap shrink-0 cursor-pointer"
        >
          <FileText className="w-3.5 h-3.5 text-slate-600 dark:text-slate-300" />
          <span>File .TXT</span>
        </button>
      )}

      {onSendWhatsApp && (
        <button
          type="button"
          disabled={disabled}
          onClick={onSendWhatsApp}
          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold transition-colors disabled:opacity-45 whitespace-nowrap shrink-0 cursor-pointer"
        >
          <MessageCircle className="w-3.5 h-3.5" />
          <span>WhatsApp</span>
        </button>
      )}
    </div>
  );
};
