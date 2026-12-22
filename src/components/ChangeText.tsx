import {
  getChangeTypeLabel,
  getContextChars,
  sliceContextAfter,
  sliceContextBefore,
} from '../lib/docxParser';
import type { ContextLength, TrackedChange } from '../types/changes';

export function typeTextClass(type: TrackedChange['type']): string {
  switch (type) {
    case 'insertion':
      return 'text-[#067647]';
    case 'deletion':
      return 'text-[#B42318]';
    case 'replacement':
      return 'text-[#101828]';
    case 'moveFrom':
    case 'moveTo':
      return 'text-[#175CD3]';
    case 'formatting':
      return 'text-[#B54708]';
    case 'comment':
      return 'text-[#344054]';
  }
}

export function ChangeTypeText({ type }: { type: TrackedChange['type'] }) {
  return (
    <span className={`text-xs font-semibold whitespace-nowrap ${typeTextClass(type)}`}>
      {getChangeTypeLabel(type)}
    </span>
  );
}

export function ExactChangeView({
  change,
  compact = false,
}: {
  change: TrackedChange;
  compact?: boolean;
}) {
  const baseText = compact ? 'text-[13px] leading-[1.45]' : 'text-sm leading-relaxed';

  if (change.type === 'insertion') {
    return (
      <div className={baseText}>
        <ins className="redline-ins">{change.insertedText || '[Empty insertion]'}</ins>
      </div>
    );
  }

  if (change.type === 'deletion') {
    return (
      <div className={baseText}>
        <del className="redline-del">{change.deletedText || '[Empty deletion]'}</del>
      </div>
    );
  }

  if (change.type === 'replacement') {
    return (
      <div className={`${baseText} space-y-1`}>
        <div>
          <del className="redline-del">{change.deletedText}</del>
        </div>
        <div className="flex items-start gap-1.5">
          <span className="text-[#667085] font-medium select-none" aria-label="replaced with">
            →
          </span>
          <ins className="redline-ins">{change.insertedText}</ins>
        </div>
      </div>
    );
  }

  if (change.type === 'moveFrom') {
    return (
      <div className={baseText}>
        <span className="redline-move-from">{change.deletedText}</span>
        <div className="text-[11px] text-[#667085] mt-1">Moved away from this location</div>
      </div>
    );
  }

  if (change.type === 'moveTo') {
    return (
      <div className={baseText}>
        <span className="redline-move-to">{change.insertedText}</span>
        <div className="text-[11px] text-[#667085] mt-1">Moved into this location</div>
      </div>
    );
  }

  if (change.type === 'formatting') {
    return (
      <div className={`${baseText} space-y-1`}>
        <div className="text-[#B54708] font-medium">
          {(change.formattingDetails || ['Formatting updated']).join('; ')}
        </div>
        {change.affectedText && (
          <div className="text-xs text-[#667085] line-clamp-2">
            On: “{change.affectedText}”
          </div>
        )}
      </div>
    );
  }

  // Comment
  return (
    <div className={`${baseText} space-y-1`}>
      <div className="text-[#101828] italic">{change.commentText || '[Empty comment]'}</div>
      {change.affectedText && (
        <div className="text-xs text-[#667085] line-clamp-2">
          On: “{change.affectedText}”
        </div>
      )}
    </div>
  );
}

export function ContextSnippetView({
  change,
  contextLength,
}: {
  change: TrackedChange;
  contextLength: ContextLength;
}) {
  const maxChars = getContextChars(contextLength);

  if (
    change.type === 'comment' &&
    !change.beforeContextFull &&
    !change.afterContextFull &&
    !change.affectedText
  ) {
    return <span className="text-[13px] text-[#667085] italic">Unanchored document comment</span>;
  }

  const before = sliceContextBefore(change.beforeContextFull, maxChars);
  const after = sliceContextAfter(change.afterContextFull, maxChars);

  let highlight: React.ReactNode = null;
  if (change.type === 'insertion') {
    highlight = <ins className="redline-ins">{change.insertedText}</ins>;
  } else if (change.type === 'deletion') {
    highlight = <del className="redline-del">{change.deletedText}</del>;
  } else if (change.type === 'replacement') {
    highlight = (
      <>
        <del className="redline-del">{change.deletedText}</del>
        <ins className="redline-ins">{change.insertedText}</ins>
      </>
    );
  } else if (change.type === 'moveFrom') {
    highlight = <span className="redline-move-from">{change.deletedText}</span>;
  } else if (change.type === 'moveTo') {
    highlight = <span className="redline-move-to">{change.insertedText}</span>;
  } else if (change.type === 'formatting' && change.affectedText) {
    highlight = (
      <span className="bg-[#FFFAEB] text-[#B54708] px-0.5 rounded-[2px]">
        {change.affectedText}
      </span>
    );
  } else if (change.type === 'comment' && change.affectedText) {
    highlight = <span className="redline-cmt-anchor">{change.affectedText}</span>;
  }

  if (!before && !highlight && !after) {
    return (
      <span className="text-[13px] text-[#475467]">
        {change.paragraphRevised || change.paragraphOriginal || '—'}
      </span>
    );
  }

  return (
    <span className="text-[13px] leading-[1.5] text-[#475467]">
      {before}
      {highlight}
      {after}
    </span>
  );
}
