import { computeAuthorSummaries, formatDateTime, formatShortDate } from '../lib/docxParser';
import type { ContextLength, TrackedChange } from '../types/changes';
import { ChangeTypeText, ContextSnippetView, ExactChangeView } from './ChangeText';

interface ByAuthorViewProps {
  changes: TrackedChange[];
  contextLength: ContextLength;
  onSelectChange: (change: TrackedChange) => void;
  onFilterToAuthor: (author: string) => void;
}

export function ByAuthorView({
  changes,
  contextLength,
  onSelectChange,
  onFilterToAuthor,
}: ByAuthorViewProps) {
  const summaries = computeAuthorSummaries(changes);

  if (summaries.length === 0) {
    return (
      <div className="border border-[#E4E7EC] rounded-lg bg-white px-6 py-14 text-center text-sm text-[#475467]">
        No matching changes to group by author. Try clearing your filters.
      </div>
    );
  }

  return (
    <div className="space-y-8">
      {/* Author summary table */}
      <div className="border border-[#E4E7EC] rounded-lg bg-white overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse min-w-[780px]">
            <thead>
              <tr className="bg-[#F2F4F7] border-b border-[#E4E7EC] text-xs font-semibold text-[#344054]">
                <th className="py-2.5 px-4">Author</th>
                <th className="py-2.5 px-4 text-right">Inserted</th>
                <th className="py-2.5 px-4 text-right">Deleted</th>
                <th className="py-2.5 px-4 text-right">Replaced</th>
                <th className="py-2.5 px-4 text-right">Moved</th>
                <th className="py-2.5 px-4 text-right">Format</th>
                <th className="py-2.5 px-4 text-right">Comments</th>
                <th className="py-2.5 px-4 text-right">Total</th>
                <th className="py-2.5 px-4 text-right">Net Words</th>
                <th className="py-2.5 px-4">Activity Span</th>
                <th className="py-2.5 px-4 text-right"></th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[#E4E7EC] text-[13px]">
              {summaries.map((s) => {
                const net = s.wordsInserted - s.wordsDeleted;
                return (
                  <tr key={s.author} className="hover:bg-[#F9FAFB] transition-colors">
                    <td className="py-3 px-4 font-semibold text-[#101828]">{s.author}</td>
                    <td className="py-3 px-4 text-right font-mono tabular-nums text-[#067647]">
                      {s.insertions}
                    </td>
                    <td className="py-3 px-4 text-right font-mono tabular-nums text-[#B42318]">
                      {s.deletions}
                    </td>
                    <td className="py-3 px-4 text-right font-mono tabular-nums text-[#101828]">
                      {s.replacements}
                    </td>
                    <td className="py-3 px-4 text-right font-mono tabular-nums text-[#175CD3]">
                      {s.moves}
                    </td>
                    <td className="py-3 px-4 text-right font-mono tabular-nums text-[#B54708]">
                      {s.formatting}
                    </td>
                    <td className="py-3 px-4 text-right font-mono tabular-nums text-[#475467]">
                      {s.comments}
                    </td>
                    <td className="py-3 px-4 text-right font-mono tabular-nums font-semibold text-[#101828]">
                      {s.total}
                    </td>
                    <td className="py-3 px-4 text-right font-mono tabular-nums text-[#475467]">
                      {net > 0 ? `+${net}` : net}
                    </td>
                    <td className="py-3 px-4 font-mono text-xs text-[#667085] whitespace-nowrap tabular-nums">
                      {formatShortDate(s.firstDate)}
                      {s.lastDate && s.lastDate !== s.firstDate
                        ? ` – ${formatShortDate(s.lastDate)}`
                        : ''}
                    </td>
                    <td className="py-3 px-4 text-right">
                      <button
                        type="button"
                        onClick={() => onFilterToAuthor(s.author)}
                        className="text-xs font-medium text-[#2E5AAC] hover:underline whitespace-nowrap cursor-pointer"
                      >
                        View in log
                      </button>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      {/* Per-author detailed list */}
      {summaries.map((s) => {
        const authorChanges = changes.filter((c) => c.author === s.author);
        return (
          <section key={s.author}>
            <div className="flex flex-wrap items-baseline justify-between gap-2 pb-2.5 mb-3 border-b border-[#E4E7EC]">
              <h3 className="font-display text-lg text-[#101828]">{s.author}</h3>
              <p className="text-xs text-[#667085] font-mono tabular-nums">
                {s.total} change{s.total === 1 ? '' : 's'}
                <span className="mx-1.5" aria-hidden="true">·</span>
                +{s.wordsInserted} / −{s.wordsDeleted} words
              </p>
            </div>

            <div className="border border-[#E4E7EC] rounded-lg bg-white overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse min-w-[740px]">
                  <thead>
                    <tr className="bg-[#F9FAFB] border-b border-[#E4E7EC] text-xs font-semibold text-[#475467]">
                      <th className="py-2 px-4 w-44">Location</th>
                      <th className="py-2 px-4 w-24">Type</th>
                      <th className="py-2 px-4 w-40">Timestamp</th>
                      <th className="py-2 px-4 w-60">Exact Change</th>
                      <th className="py-2 px-4">Context</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#E4E7EC]">
                    {authorChanges.map((ch) => (
                      <tr
                        key={ch.id}
                        onClick={() => onSelectChange(ch)}
                        className="hover:bg-[#F9FAFB] cursor-pointer transition-colors align-top"
                      >
                        <td className="py-3 px-4">
                          <div className="text-[13px] font-medium text-[#101828]">
                            {ch.sectionHeading}
                          </div>
                          <div className="text-[11px] font-mono text-[#667085] mt-0.5 tabular-nums">
                            {[
                              ch.partLabel,
                              ch.tableContext,
                              ch.paragraphNumber ? `¶${ch.paragraphNumber}` : '',
                            ]
                              .filter(Boolean)
                              .join(' · ')}
                          </div>
                        </td>
                        <td className="py-3 px-4">
                          <ChangeTypeText type={ch.type} />
                        </td>
                        <td className="py-3 px-4 font-mono text-[11px] text-[#667085] tabular-nums whitespace-nowrap">
                          {formatDateTime(ch.date)}
                        </td>
                        <td className="py-3 px-4">
                          <ExactChangeView change={ch} compact />
                        </td>
                        <td className="py-3 px-4">
                          <ContextSnippetView change={ch} contextLength={contextLength} />
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </section>
        );
      })}
    </div>
  );
}
