import { useEffect, useState } from 'react';
import { ChevronLeft, ChevronRight, Copy, Check, X } from 'lucide-react';
import { formatDateTime } from '../lib/docxParser';
import type { TrackedChange } from '../types/changes';
import { ChangeTypeText, ContextSnippetView, ExactChangeView } from './ChangeText';

interface ChangeDetailDrawerProps {
  change: TrackedChange | null;
  index: number;
  total: number;
  onClose: () => void;
  onPrev: () => void;
  onNext: () => void;
}

export function ChangeDetailDrawer({
  change,
  index,
  total,
  onClose,
  onPrev,
  onNext,
}: ChangeDetailDrawerProps) {
  const [paragraphView, setParagraphView] = useState<'redline' | 'compare'>('redline');
  const [copied, setCopied] = useState(false);

  useEffect(() => {
    if (!change) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
      if (e.key === 'ArrowLeft' && index > 0) onPrev();
      if (e.key === 'ArrowRight' && index < total - 1) onNext();
    };
    window.addEventListener('keydown', handleKey);
    return () => window.removeEventListener('keydown', handleKey);
  }, [change, index, total, onClose, onPrev, onNext]);

  if (!change) return null;

  const handleCopy = async () => {
    const lines = [
      `Change #${index + 1} (${change.type})`,
      `Author: ${change.author}`,
      `Date: ${formatDateTime(change.date)}`,
      `Location: ${change.locationLabel}`,
    ];
    if (change.deletedText) lines.push(`Deleted: ${change.deletedText}`);
    if (change.insertedText) lines.push(`Inserted: ${change.insertedText}`);
    if (change.formattingDetails?.length) {
      lines.push(`Formatting: ${change.formattingDetails.join('; ')}`);
    }
    if (change.commentText) lines.push(`Comment: ${change.commentText}`);
    lines.push(`Context: ${change.paragraphRevised || change.paragraphOriginal}`);
    try {
      await navigator.clipboard.writeText(lines.join('\n'));
      setCopied(true);
      setTimeout(() => setCopied(false), 1800);
    } catch {
      // Clipboard unavailable
    }
  };

  return (
    <div className="fixed inset-0 z-40 flex justify-end no-print">
      <div
        className="fixed inset-0 bg-[#101828]/25 transition-opacity"
        onClick={onClose}
        aria-hidden="true"
      />
      <aside
        role="dialog"
        aria-label="Change details"
        className="relative z-10 w-full max-w-[540px] bg-white border-l border-[#E4E7EC] h-full flex flex-col"
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-4 px-6 py-4 border-b border-[#E4E7EC]">
          <div className="flex items-center gap-2.5 min-w-0">
            <span className="font-mono text-xs text-[#667085] tabular-nums whitespace-nowrap">
              Change {index + 1} of {total}
            </span>
            <span aria-hidden="true" className="text-[#D0D5DD]">
              ·
            </span>
            <ChangeTypeText type={change.type} />
          </div>
          <div className="flex items-center gap-1 shrink-0">
            <button
              type="button"
              onClick={onPrev}
              disabled={index <= 0}
              aria-label="Previous change"
              className="p-1.5 rounded-md text-[#475467] hover:bg-[#F2F4F7] disabled:opacity-35 disabled:hover:bg-transparent cursor-pointer"
            >
              <ChevronLeft className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={onNext}
              disabled={index >= total - 1}
              aria-label="Next change"
              className="p-1.5 rounded-md text-[#475467] hover:bg-[#F2F4F7] disabled:opacity-35 disabled:hover:bg-transparent cursor-pointer"
            >
              <ChevronRight className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={onClose}
              aria-label="Close detail panel"
              className="p-1.5 rounded-md text-[#475467] hover:bg-[#F2F4F7] ml-1 cursor-pointer"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto px-6 py-6 space-y-6">
          {/* Attribution metadata */}
          <dl className="grid grid-cols-2 gap-x-6 gap-y-4 text-sm">
            <div>
              <dt className="text-xs text-[#667085] mb-0.5">Author</dt>
              <dd className="font-semibold text-[#101828]">{change.author}</dd>
            </div>
            <div>
              <dt className="text-xs text-[#667085] mb-0.5">Date & Time</dt>
              <dd className="font-mono text-[13px] text-[#344054] tabular-nums">
                {formatDateTime(change.date)}
              </dd>
              {change.secondaryDate && (
                <dd className="font-mono text-[11px] text-[#667085] tabular-nums mt-0.5">
                  Paired edit: {formatDateTime(change.secondaryDate)}
                </dd>
              )}
            </div>
            <div>
              <dt className="text-xs text-[#667085] mb-0.5">Section</dt>
              <dd className="text-[#101828] font-medium">{change.sectionHeading}</dd>
            </div>
            <div>
              <dt className="text-xs text-[#667085] mb-0.5">Location</dt>
              <dd className="font-mono text-[13px] text-[#344054] tabular-nums">
                {[
                  change.partLabel,
                  change.tableContext,
                  change.paragraphNumber ? `¶${change.paragraphNumber}` : '',
                ]
                  .filter(Boolean)
                  .join(' · ')}
              </dd>
            </div>
            {change.revisionId && (
              <div>
                <dt className="text-xs text-[#667085] mb-0.5">Word Revision ID</dt>
                <dd className="font-mono text-[12px] text-[#667085] tabular-nums">
                  {change.revisionId}
                </dd>
              </div>
            )}
          </dl>

          {/* Exact Change */}
          <div className="pt-5 border-t border-[#E4E7EC]">
            <div className="flex items-center justify-between mb-2.5">
              <h3 className="text-xs font-semibold text-[#344054]">Exact Change</h3>
              <button
                type="button"
                onClick={handleCopy}
                className="inline-flex items-center gap-1.5 text-xs font-medium text-[#475467] hover:text-[#101828] cursor-pointer"
              >
                {copied ? <Check className="w-3.5 h-3.5 text-[#067647]" /> : <Copy className="w-3.5 h-3.5" />}
                {copied ? 'Copied' : 'Copy details'}
              </button>
            </div>
            <div className="rounded-md bg-[#F9FAFB] border border-[#E4E7EC] px-4 py-3.5">
              <ExactChangeView change={change} />
            </div>
            {change.note && (
              <p className="text-xs text-[#667085] mt-2">{change.note}</p>
            )}
          </div>

          {/* Paragraph Context */}
          <div className="pt-5 border-t border-[#E4E7EC]">
            <div className="flex items-center justify-between mb-3">
              <h3 className="text-xs font-semibold text-[#344054]">Full Paragraph Context</h3>
              <div className="flex items-center gap-1 p-0.5 bg-[#F2F4F7] rounded-md">
                <button
                  type="button"
                  onClick={() => setParagraphView('redline')}
                  className={`px-2.5 py-1 text-xs font-medium rounded transition-colors cursor-pointer whitespace-nowrap ${
                    paragraphView === 'redline'
                      ? 'bg-white text-[#101828]'
                      : 'text-[#475467] hover:text-[#101828]'
                  }`}
                >
                  In context
                </button>
                <button
                  type="button"
                  onClick={() => setParagraphView('compare')}
                  className={`px-2.5 py-1 text-xs font-medium rounded transition-colors cursor-pointer whitespace-nowrap ${
                    paragraphView === 'compare'
                      ? 'bg-white text-[#101828]'
                      : 'text-[#475467] hover:text-[#101828]'
                  }`}
                >
                  Before / After
                </button>
              </div>
            </div>

            {paragraphView === 'redline' ? (
              <div className="rounded-md border border-[#E4E7EC] bg-white px-4 py-3.5 text-sm leading-[1.7] text-[#344054]">
                <ContextSnippetView change={change} contextLength="full" />
              </div>
            ) : (
              <div className="space-y-3">
                <div className="rounded-md border border-[#E4E7EC] bg-[#FCFCFD] px-4 py-3">
                  <div className="text-xs font-semibold text-[#B42318] mb-1">
                    Original (all deletions kept)
                  </div>
                  <p className="text-[13px] leading-[1.65] text-[#475467]">
                    {change.paragraphOriginal || '—'}
                  </p>
                </div>
                <div className="rounded-md border border-[#E4E7EC] bg-white px-4 py-3">
                  <div className="text-xs font-semibold text-[#067647] mb-1">
                    Revised (all insertions kept)
                  </div>
                  <p className="text-[13px] leading-[1.65] text-[#101828]">
                    {change.paragraphRevised || '—'}
                  </p>
                </div>
              </div>
            )}
          </div>
        </div>

        {/* Footer */}
        <div className="px-6 py-3.5 border-t border-[#E4E7EC] bg-[#FCFCFD] flex items-center justify-between text-xs text-[#667085]">
          <span>Use ← and → arrow keys to step through changes</span>
          <button
            type="button"
            onClick={onClose}
            className="text-[#344054] font-medium hover:text-[#101828] cursor-pointer"
          >
            Done
          </button>
        </div>
      </aside>
    </div>
  );
}
