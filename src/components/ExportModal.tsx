import { useState } from 'react';
import { Download, FileSpreadsheet, FileText, Globe, X } from 'lucide-react';
import {
  generateCsvReportBlob,
  generateDocxReportBlob,
  generateHtmlReportBlob,
  triggerDownload,
} from '../lib/reportGenerator';
import type { ContextLength, DocumentMetadata, ExportOptions, TrackedChange } from '../types/changes';

interface ExportModalProps {
  open: boolean;
  onClose: () => void;
  metadata: DocumentMetadata;
  allChanges: TrackedChange[];
  filteredChanges: TrackedChange[];
  defaultContextLength: ContextLength;
}

export function ExportModal({
  open,
  onClose,
  metadata,
  allChanges,
  filteredChanges,
  defaultContextLength,
}: ExportModalProps) {
  const baseName = metadata.fileName.replace(/\.docx$/i, '');

  const [options, setOptions] = useState<ExportOptions>({
    format: 'docx',
    reportTitle: `Change Log — ${metadata.title || baseName}`,
    scope: 'all',
    grouping: 'document',
    contextLength: defaultContextLength,
    includeFormatting: true,
    includeComments: true,
    includeSummary: true,
    includeAuthorBreakdown: true,
    orientation: 'landscape',
  });
  const [isExporting, setIsExporting] = useState(false);
  const [exportedMessage, setExportedMessage] = useState<string | null>(null);

  if (!open) return null;

  const baseList = options.scope === 'filtered' ? filteredChanges : allChanges;
  const exportList = baseList.filter((ch) => {
    if (!options.includeFormatting && ch.type === 'formatting') return false;
    if (!options.includeComments && ch.type === 'comment') return false;
    return true;
  });

  const handleExport = async () => {
    setIsExporting(true);
    setExportedMessage(null);
    try {
      const safeBase = baseName.replace(/[^a-zA-Z0-9._-]+/g, '_');
      if (options.format === 'docx') {
        const blob = await generateDocxReportBlob(metadata, exportList, options);
        const outName = `${safeBase}_Change_Log.docx`;
        triggerDownload(blob, outName);
        setExportedMessage(`Downloaded ${outName}`);
      } else if (options.format === 'csv') {
        const blob = generateCsvReportBlob(exportList, options);
        const outName = `${safeBase}_Change_Log.csv`;
        triggerDownload(blob, outName);
        setExportedMessage(`Downloaded ${outName}`);
      } else {
        const blob = generateHtmlReportBlob(metadata, exportList, options);
        const outName = `${safeBase}_Change_Log.html`;
        triggerDownload(blob, outName);
        setExportedMessage(`Downloaded ${outName}`);
      }
    } finally {
      setIsExporting(false);
    }
  };

  const formatCards: Array<{
    id: ExportOptions['format'];
    label: string;
    desc: string;
    icon: React.ReactNode;
  }> = [
    {
      id: 'docx',
      label: 'Word (.docx)',
      desc: 'Formatted tables, redlines & page numbers',
      icon: <FileText className="w-4 h-4" />,
    },
    {
      id: 'csv',
      label: 'Spreadsheet (.csv)',
      desc: 'Opens cleanly in Excel or Google Sheets',
      icon: <FileSpreadsheet className="w-4 h-4" />,
    },
    {
      id: 'html',
      label: 'HTML / Print',
      desc: 'Standalone report ready to print to PDF',
      icon: <Globe className="w-4 h-4" />,
    },
  ];

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 no-print">
      <div
        className="fixed inset-0 bg-[#101828]/35"
        onClick={onClose}
        aria-hidden="true"
      />
      <div
        role="dialog"
        aria-modal="true"
        aria-label="Export change log report"
        className="relative z-10 w-full max-w-[560px] bg-white border border-[#E4E7EC] rounded-lg overflow-hidden"
      >
        {/* Header */}
        <div className="flex items-center justify-between px-6 py-4 border-b border-[#E4E7EC]">
          <div>
            <h2 className="font-display text-lg text-[#101828]">Export Change Log Report</h2>
            <p className="text-xs text-[#667085] mt-0.5 tabular-nums">
              {exportList.length} change{exportList.length === 1 ? '' : 's'} will be included
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close export dialog"
            className="p-1.5 rounded-md text-[#475467] hover:bg-[#F2F4F7] cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="px-6 py-5 space-y-5 max-h-[75vh] overflow-y-auto">
          {/* Format */}
          <div>
            <label className="block text-xs font-semibold text-[#344054] mb-2">
              Output Format
            </label>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
              {formatCards.map((fc) => {
                const active = options.format === fc.id;
                return (
                  <button
                    key={fc.id}
                    type="button"
                    onClick={() => setOptions((o) => ({ ...o, format: fc.id }))}
                    className={`text-left px-3.5 py-3 rounded-md border transition-colors cursor-pointer ${
                      active
                        ? 'border-[#1D2939] bg-[#F8F9FA] text-[#101828]'
                        : 'border-[#E4E7EC] bg-white text-[#475467] hover:border-[#D0D5DD]'
                    }`}
                  >
                    <div className="flex items-center gap-2 font-semibold text-[13px] text-[#101828]">
                      {fc.icon}
                      {fc.label}
                    </div>
                    <div className="text-[11px] text-[#667085] mt-1 leading-snug">{fc.desc}</div>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Title */}
          <div>
            <label
              htmlFor="export-report-title"
              className="block text-xs font-semibold text-[#344054] mb-1.5"
            >
              Report Title
            </label>
            <input
              id="export-report-title"
              type="text"
              value={options.reportTitle}
              onChange={(e) => setOptions((o) => ({ ...o, reportTitle: e.target.value }))}
              className="w-full px-3 py-2 text-sm text-[#101828] bg-white border border-[#D0D5DD] rounded-md focus:outline-none focus:border-[#2E5AAC]"
            />
          </div>

          {/* Scope + Grouping */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div>
              <label
                htmlFor="export-scope"
                className="block text-xs font-semibold text-[#344054] mb-1.5"
              >
                Changes to Include
              </label>
              <select
                id="export-scope"
                value={options.scope}
                onChange={(e) =>
                  setOptions((o) => ({ ...o, scope: e.target.value as ExportOptions['scope'] }))
                }
                className="w-full px-3 py-2 text-sm text-[#101828] bg-white border border-[#D0D5DD] rounded-md focus:outline-none focus:border-[#2E5AAC]"
              >
                <option value="all">All changes ({allChanges.length})</option>
                <option value="filtered">Current filtered view ({filteredChanges.length})</option>
              </select>
            </div>

            <div>
              <label
                htmlFor="export-grouping"
                className="block text-xs font-semibold text-[#344054] mb-1.5"
              >
                Organization
              </label>
              <select
                id="export-grouping"
                value={options.grouping}
                onChange={(e) =>
                  setOptions((o) => ({
                    ...o,
                    grouping: e.target.value as ExportOptions['grouping'],
                  }))
                }
                className="w-full px-3 py-2 text-sm text-[#101828] bg-white border border-[#D0D5DD] rounded-md focus:outline-none focus:border-[#2E5AAC]"
              >
                <option value="document">Document order</option>
                <option value="chronological">Chronological order</option>
                <option value="author">Grouped by author</option>
              </select>
            </div>
          </div>

          {/* Context Length + Orientation */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div>
              <label
                htmlFor="export-context"
                className="block text-xs font-semibold text-[#344054] mb-1.5"
              >
                Context Length
              </label>
              <select
                id="export-context"
                value={options.contextLength}
                onChange={(e) =>
                  setOptions((o) => ({
                    ...o,
                    contextLength: e.target.value as ContextLength,
                  }))
                }
                className="w-full px-3 py-2 text-sm text-[#101828] bg-white border border-[#D0D5DD] rounded-md focus:outline-none focus:border-[#2E5AAC]"
              >
                <option value="short">Short snippet (~55 chars each side)</option>
                <option value="medium">Medium snippet (~120 chars each side)</option>
                <option value="full">Full paragraph context</option>
              </select>
            </div>

            {options.format === 'docx' && (
              <div>
                <label
                  htmlFor="export-orientation"
                  className="block text-xs font-semibold text-[#344054] mb-1.5"
                >
                  Page Orientation
                </label>
                <select
                  id="export-orientation"
                  value={options.orientation}
                  onChange={(e) =>
                    setOptions((o) => ({
                      ...o,
                      orientation: e.target.value as ExportOptions['orientation'],
                    }))
                  }
                  className="w-full px-3 py-2 text-sm text-[#101828] bg-white border border-[#D0D5DD] rounded-md focus:outline-none focus:border-[#2E5AAC]"
                >
                  <option value="landscape">Landscape (recommended for tables)</option>
                  <option value="portrait">Portrait</option>
                </select>
              </div>
            )}
          </div>

          {/* Checkboxes */}
          <div className="pt-2 border-t border-[#E4E7EC] grid grid-cols-1 sm:grid-cols-2 gap-y-2.5 gap-x-4 text-sm text-[#344054]">
            {options.format === 'docx' && (
              <label className="flex items-center gap-2 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={options.includeSummary}
                  onChange={(e) => setOptions((o) => ({ ...o, includeSummary: e.target.checked }))}
                  className="rounded border-[#D0D5DD] accent-[#1D2939]"
                />
                Include summary totals
              </label>
            )}
            {options.format !== 'csv' && (
              <label className="flex items-center gap-2 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={options.includeAuthorBreakdown}
                  onChange={(e) =>
                    setOptions((o) => ({ ...o, includeAuthorBreakdown: e.target.checked }))
                  }
                  className="rounded border-[#D0D5DD] accent-[#1D2939]"
                />
                Include author breakdown table
              </label>
            )}
            <label className="flex items-center gap-2 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={options.includeFormatting}
                onChange={(e) => setOptions((o) => ({ ...o, includeFormatting: e.target.checked }))}
                className="rounded border-[#D0D5DD] accent-[#1D2939]"
              />
              Include formatting edits
            </label>
            <label className="flex items-center gap-2 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={options.includeComments}
                onChange={(e) => setOptions((o) => ({ ...o, includeComments: e.target.checked }))}
                className="rounded border-[#D0D5DD] accent-[#1D2939]"
              />
              Include comments
            </label>
          </div>

          {exportedMessage && (
            <div className="rounded-md border border-[#ABEFC6] bg-[#ECFDF3] px-3.5 py-2.5 text-xs font-medium text-[#067647]">
              {exportedMessage}
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-6 py-4 border-t border-[#E4E7EC] bg-[#FCFCFD] flex items-center justify-end gap-3">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 text-sm font-medium text-[#344054] hover:text-[#101828] cursor-pointer"
          >
            Cancel
          </button>
          <button
            type="button"
            onClick={handleExport}
            disabled={isExporting || exportList.length === 0}
            className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-white bg-[#1D2939] rounded-md hover:bg-[#344054] transition-colors cursor-pointer disabled:opacity-50 whitespace-nowrap"
          >
            <Download className="w-4 h-4" />
            {isExporting
              ? 'Generating…'
              : `Download .${options.format}`}
          </button>
        </div>
      </div>
    </div>
  );
}
