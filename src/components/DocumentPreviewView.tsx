import type { ParsedParagraph, TrackedChange } from '../types/changes';

interface DocumentPreviewViewProps {
  paragraphs: ParsedParagraph[];
  rawChanges: TrackedChange[];
  displayChanges: TrackedChange[];
  onSelectChange: (change: TrackedChange) => void;
}

export function DocumentPreviewView({
  paragraphs,
  rawChanges,
  displayChanges,
  onSelectChange,
}: DocumentPreviewViewProps) {
  // Map raw change ID -> corresponding display change (handles grouped replacements)
  const rawToDisplay = new Map<string, TrackedChange>();
  for (const ch of displayChanges) {
    rawToDisplay.set(ch.id, ch);
    if (ch.groupedFromIds) {
      for (const rid of ch.groupedFromIds) {
        rawToDisplay.set(rid, ch);
      }
    }
  }
  const rawById = new Map<string, TrackedChange>();
  for (const ch of rawChanges) {
    rawById.set(ch.id, ch);
  }

  // Group paragraphs by document part (Header, Body, Footnotes, Footer)
  const partsOrder: Array<{ partLabel: string; items: ParsedParagraph[] }> = [];
  for (const p of paragraphs) {
    const last = partsOrder[partsOrder.length - 1];
    if (last && last.partLabel === p.partLabel) {
      last.items.push(p);
    } else {
      partsOrder.push({ partLabel: p.partLabel, items: [p] });
    }
  }

  const handleTokenClick = (rawChangeId?: string) => {
    if (!rawChangeId) return;
    const match = rawToDisplay.get(rawChangeId) || rawById.get(rawChangeId);
    if (match) onSelectChange(match);
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-center gap-x-5 gap-y-2 text-xs text-[#475467]">
        <span>
          <ins className="redline-ins mr-1">Inserted</ins>
          added text
        </span>
        <span>
          <del className="redline-del mr-1">Deleted</del>
          removed text
        </span>
        <span>
          <span className="redline-move-to mr-1">Moved</span>
          relocated text
        </span>
        <span className="text-[#667085]">Click any highlighted edit to inspect its author and timestamp.</span>
      </div>

      <article className="bg-white border border-[#E4E7EC] rounded-lg max-w-[860px] px-8 sm:px-12 py-10 space-y-8">
        {partsOrder.map((group) => (
          <div key={group.partLabel} className="space-y-4">
            <div className="text-xs font-semibold text-[#667085] pb-2 border-b border-[#E4E7EC]">
              {group.partLabel}
            </div>

            {group.items.map((p) => {
              const pChanges = displayChanges.filter(
                (c) => c.paragraphId === p.id && (c.type === 'formatting' || c.type === 'comment')
              );

              const textClass =
                p.isHeading && p.headingLevel === 0
                  ? 'font-display text-2xl font-semibold text-[#101828] pt-2'
                  : p.isHeading
                  ? 'font-display text-lg font-semibold text-[#101828] pt-4'
                  : 'text-[14.5px] leading-[1.75] text-[#344054]';

              return (
                <div key={p.id} className="group">
                  <div className="flex items-start gap-4">
                    <span className="w-8 shrink-0 font-mono text-[11px] text-[#98A2B3] pt-1 text-right select-none tabular-nums">
                      ¶{p.paragraphNumber}
                    </span>
                    <div className="flex-1 min-w-0">
                      {p.tableContext && (
                        <div className="text-[11px] font-mono text-[#667085] mb-1">
                          {p.tableContext}
                        </div>
                      )}
                      <p className={textClass}>
                        {p.tokens.map((tok, i) => {
                          if (tok.kind === 'text' || tok.kind === 'commentAnchor') {
                            return <span key={i}>{tok.text}</span>;
                          }
                          if (tok.kind === 'ins') {
                            return (
                              <ins
                                key={i}
                                className="redline-ins cursor-pointer"
                                title={tok.author ? `Inserted by ${tok.author}` : 'Inserted text'}
                                onClick={() => handleTokenClick(tok.changeId)}
                              >
                                {tok.text}
                              </ins>
                            );
                          }
                          if (tok.kind === 'del') {
                            return (
                              <del
                                key={i}
                                className="redline-del cursor-pointer"
                                title={tok.author ? `Deleted by ${tok.author}` : 'Deleted text'}
                                onClick={() => handleTokenClick(tok.changeId)}
                              >
                                {tok.text}
                              </del>
                            );
                          }
                          if (tok.kind === 'moveFrom') {
                            return (
                              <span
                                key={i}
                                className="redline-move-from cursor-pointer"
                                title={tok.author ? `Moved from here by ${tok.author}` : 'Moved text'}
                                onClick={() => handleTokenClick(tok.changeId)}
                              >
                                {tok.text}
                              </span>
                            );
                          }
                          return (
                            <span
                              key={i}
                              className="redline-move-to cursor-pointer"
                              title={tok.author ? `Moved here by ${tok.author}` : 'Moved text'}
                              onClick={() => handleTokenClick(tok.changeId)}
                            >
                              {tok.text}
                            </span>
                          );
                        })}
                      </p>

                      {pChanges.length > 0 && (
                        <div className="mt-2 space-y-1.5">
                          {pChanges.map((ch) => (
                            <button
                              key={ch.id}
                              type="button"
                              onClick={() => onSelectChange(ch)}
                              className="block w-full text-left rounded bg-[#F9FAFB] border border-[#E4E7EC] px-3 py-1.5 text-xs hover:bg-[#F2F4F7] transition-colors cursor-pointer"
                            >
                              <span
                                className={`font-semibold mr-1.5 ${
                                  ch.type === 'formatting' ? 'text-[#B54708]' : 'text-[#344054]'
                                }`}
                              >
                                {ch.type === 'formatting' ? 'Format' : 'Comment'}
                              </span>
                              <span className="font-medium text-[#101828] mr-1.5">
                                {ch.author}:
                              </span>
                              <span className="text-[#475467]">
                                {ch.type === 'formatting'
                                  ? (ch.formattingDetails || []).join('; ')
                                  : ch.commentText}
                              </span>
                            </button>
                          ))}
                        </div>
                      )}
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        ))}
      </article>
    </div>
  );
}
