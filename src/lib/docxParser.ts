import JSZip from 'jszip';
import type {
  AuthorSummary,
  ChangeType,
  DocumentMetadata,
  DocumentPartType,
  ParagraphToken,
  ParsedDocument,
  ParsedParagraph,
  TrackedChange,
} from '../types/changes';

const WORD_NS_LOCAL = new Set([
  'w',
]);

function localName(node: Element): string {
  return node.localName || node.nodeName.replace(/^.*:/, '');
}

function getAttr(node: Element, name: string): string | null {
  if (node.hasAttribute(name)) return node.getAttribute(name);
  if (node.hasAttribute(`w:${name}`)) return node.getAttribute(`w:${name}`);
  for (let i = 0; i < node.attributes.length; i++) {
    const attr = node.attributes[i];
    const attrLocal = attr.localName || attr.name.replace(/^.*:/, '');
    if (attrLocal === name) return attr.value;
  }
  return null;
}

function directChildren(el: Element, tag?: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < el.childNodes.length; i++) {
    const child = el.childNodes[i];
    if (child.nodeType === 1) {
      const elem = child as Element;
      if (!tag || localName(elem) === tag) {
        out.push(elem);
      }
    }
  }
  return out;
}

function firstChild(el: Element, tag: string): Element | null {
  for (let i = 0; i < el.childNodes.length; i++) {
    const child = el.childNodes[i];
    if (child.nodeType === 1 && localName(child as Element) === tag) {
      return child as Element;
    }
  }
  return null;
}

function parseXml(xmlText: string): Document {
  const parser = new DOMParser();
  const doc = parser.parseFromString(xmlText, 'application/xml');
  const parseErr = doc.getElementsByTagName('parsererror')[0];
  if (parseErr) {
    throw new Error('Could not parse XML inside Word document.');
  }
  return doc;
}

function extractTextFromRun(run: Element, includeDelText = false): string {
  let text = '';
  for (let i = 0; i < run.childNodes.length; i++) {
    const node = run.childNodes[i];
    if (node.nodeType !== 1) continue;
    const elem = node as Element;
    const name = localName(elem);
    if (name === 't' && !includeDelText) {
      text += elem.textContent || '';
    } else if (name === 'delText' && includeDelText) {
      text += elem.textContent || '';
    } else if (name === 't' && includeDelText) {
      // Some Word versions occasionally put w:t inside w:del
      text += elem.textContent || '';
    } else if (name === 'tab') {
      text += '\t';
    } else if (name === 'br' || name === 'cr') {
      text += ' ↵ ';
    } else if (name === 'noBreakHyphen') {
      text += '-';
    } else if (name === 'softHyphen') {
      text += '';
    } else if (name === 'sym') {
      text += '';
    }
  }
  return text;
}

function extractAllText(container: Element, mode: 'ins' | 'del' | 'both' = 'both'): string {
  let text = '';
  const walk = (el: Element) => {
    const name = localName(el);
    if (name === 'r') {
      if (mode === 'del') {
        text += extractTextFromRun(el, true);
      } else if (mode === 'ins') {
        text += extractTextFromRun(el, false);
      } else {
        const hasDel = directChildren(el, 'delText').length > 0;
        text += extractTextFromRun(el, hasDel);
      }
      return;
    }
    if (name === 't' && mode !== 'del') {
      text += el.textContent || '';
      return;
    }
    if (name === 'delText' && mode !== 'ins') {
      text += el.textContent || '';
      return;
    }
    if (name === 'hyperlink' || name === 'smartTag' || name === 'sdt' || name === 'sdtContent' || name === 'ins' || name === 'del' || name === 'moveTo' || name === 'moveFrom' || name === 'fldSimple') {
      for (let i = 0; i < el.childNodes.length; i++) {
        if (el.childNodes[i].nodeType === 1) {
          walk(el.childNodes[i] as Element);
        }
      }
    }
  };

  for (let i = 0; i < container.childNodes.length; i++) {
    if (container.childNodes[i].nodeType === 1) {
      walk(container.childNodes[i] as Element);
    }
  }
  return text;
}

function parseTimestamp(dateStr: string | null): number | null {
  if (!dateStr) return null;
  const parsed = Date.parse(dateStr);
  return Number.isNaN(parsed) ? null : parsed;
}

function toggleLabel(el: Element | null): string {
  if (!el) return 'off';
  const val = getAttr(el, 'val');
  if (val === '0' || val === 'false' || val === 'off' || val === 'none') return 'off';
  return 'on';
}

function describeRPr(rPr: Element | null): Record<string, string> {
  const props: Record<string, string> = {};
  if (!rPr) return props;

  const b = firstChild(rPr, 'b');
  if (b) props['Bold'] = toggleLabel(b);

  const it = firstChild(rPr, 'i');
  if (it) props['Italic'] = toggleLabel(it);

  const u = firstChild(rPr, 'u');
  if (u) {
    const val = getAttr(u, 'val');
    props['Underline'] = val === 'none' ? 'off' : val && val !== 'single' ? val : 'on';
  }

  const strike = firstChild(rPr, 'strike');
  if (strike) props['Strikethrough'] = toggleLabel(strike);

  const dstrike = firstChild(rPr, 'dstrike');
  if (dstrike) props['Double strike'] = toggleLabel(dstrike);

  const caps = firstChild(rPr, 'caps');
  if (caps) props['All caps'] = toggleLabel(caps);

  const smallCaps = firstChild(rPr, 'smallCaps');
  if (smallCaps) props['Small caps'] = toggleLabel(smallCaps);

  const sz = firstChild(rPr, 'sz');
  if (sz) {
    const val = Number(getAttr(sz, 'val'));
    if (!Number.isNaN(val) && val > 0) props['Font size'] = `${val / 2} pt`;
  }

  const rFonts = firstChild(rPr, 'rFonts');
  if (rFonts) {
    const font = getAttr(rFonts, 'ascii') || getAttr(rFonts, 'hAnsi') || getAttr(rFonts, 'cs');
    if (font) props['Font'] = font;
  }

  const color = firstChild(rPr, 'color');
  if (color) {
    const val = getAttr(color, 'val');
    if (val) props['Color'] = val === 'auto' ? 'auto' : `#${val.toUpperCase()}`;
  }

  const highlight = firstChild(rPr, 'highlight');
  if (highlight) {
    const val = getAttr(highlight, 'val');
    if (val) props['Highlight'] = val;
  }

  const shd = firstChild(rPr, 'shd');
  if (shd) {
    const fill = getAttr(shd, 'fill');
    if (fill && fill !== 'auto') props['Shading'] = `#${fill.toUpperCase()}`;
  }

  const vertAlign = firstChild(rPr, 'vertAlign');
  if (vertAlign) {
    const val = getAttr(vertAlign, 'val');
    if (val) props['Vertical align'] = val;
  }

  const rStyle = firstChild(rPr, 'rStyle');
  if (rStyle) {
    const val = getAttr(rStyle, 'val');
    if (val) props['Text style'] = val;
  }

  const spacing = firstChild(rPr, 'spacing');
  if (spacing) {
    const val = Number(getAttr(spacing, 'val'));
    if (!Number.isNaN(val)) props['Character spacing'] = `${(val / 20).toFixed(1)} pt`;
  }

  return props;
}

function describePPr(pPr: Element | null): Record<string, string> {
  const props: Record<string, string> = {};
  if (!pPr) return props;

  const pStyle = firstChild(pPr, 'pStyle');
  if (pStyle) {
    const val = getAttr(pStyle, 'val');
    if (val) props['Style'] = val;
  }

  const jc = firstChild(pPr, 'jc');
  if (jc) {
    const val = getAttr(jc, 'val');
    if (val) props['Alignment'] = val === 'both' ? 'justified' : val;
  }

  const spacing = firstChild(pPr, 'spacing');
  if (spacing) {
    const before = getAttr(spacing, 'before');
    const after = getAttr(spacing, 'after');
    const line = getAttr(spacing, 'line');
    const lineRule = getAttr(spacing, 'lineRule');
    if (before) props['Space before'] = `${Math.round((Number(before) / 20) * 10) / 10} pt`;
    if (after) props['Space after'] = `${Math.round((Number(after) / 20) * 10) / 10} pt`;
    if (line) {
      if (lineRule === 'auto' || !lineRule) {
        props['Line spacing'] = `${(Number(line) / 240).toFixed(2)}x`;
      } else {
        props['Line spacing'] = `${Math.round((Number(line) / 20) * 10) / 10} pt`;
      }
    }
  }

  const ind = firstChild(pPr, 'ind');
  if (ind) {
    const left = getAttr(ind, 'left') || getAttr(ind, 'start');
    const firstLine = getAttr(ind, 'firstLine');
    const hanging = getAttr(ind, 'hanging');
    if (left) props['Left indent'] = `${(Number(left) / 1440).toFixed(2)} in`;
    if (firstLine) props['First line indent'] = `${(Number(firstLine) / 1440).toFixed(2)} in`;
    if (hanging) props['Hanging indent'] = `${(Number(hanging) / 1440).toFixed(2)} in`;
  }

  const keepNext = firstChild(pPr, 'keepNext');
  if (keepNext) props['Keep with next'] = toggleLabel(keepNext);

  const numPr = firstChild(pPr, 'numPr');
  if (numPr) {
    const ilvl = firstChild(numPr, 'ilvl');
    const lvl = ilvl ? getAttr(ilvl, 'val') : null;
    props['List numbering'] = lvl !== null ? `level ${Number(lvl) + 1}` : 'list item';
  }

  return props;
}

function diffProps(
  oldProps: Record<string, string>,
  newProps: Record<string, string>,
  fallbackLabel: string
): string[] {
  const keys = new Set([...Object.keys(oldProps), ...Object.keys(newProps)]);
  const diffs: string[] = [];
  for (const key of keys) {
    const oldVal = oldProps[key] ?? (isToggleKey(key) ? 'off' : 'default');
    const newVal = newProps[key] ?? (isToggleKey(key) ? 'off' : 'default');
    if (oldVal !== newVal) {
      diffs.push(`${key}: ${oldVal} → ${newVal}`);
    }
  }
  if (diffs.length === 0) {
    diffs.push(fallbackLabel);
  }
  return diffs;
}

function isToggleKey(key: string): boolean {
  return (
    key === 'Bold' ||
    key === 'Italic' ||
    key === 'Underline' ||
    key === 'Strikethrough' ||
    key === 'Double strike' ||
    key === 'All caps' ||
    key === 'Small caps' ||
    key === 'Keep with next'
  );
}

interface RawComment {
  id: string;
  author: string;
  initials?: string;
  date: string | null;
  text: string;
}

function parseCommentsXml(doc: Document): Map<string, RawComment> {
  const map = new Map<string, RawComment>();
  const root = doc.documentElement;
  const comments = directChildren(root, 'comment');
  for (const c of comments) {
    const id = getAttr(c, 'id');
    if (!id) continue;
    const author = getAttr(c, 'author') || 'Unknown Author';
    const initials = getAttr(c, 'initials') || undefined;
    const date = getAttr(c, 'date');
    const paragraphs = directChildren(c, 'p');
    const text = paragraphs
      .map((p) => extractAllText(p, 'ins').trim())
      .filter(Boolean)
      .join(' ');
    map.set(id, { id, author, initials, date, text });
  }
  return map;
}

function parseCoreProps(doc: Document): Partial<DocumentMetadata> {
  const getVal = (tag: string): string | null => {
    const nodes = doc.getElementsByTagName('*');
    for (let i = 0; i < nodes.length; i++) {
      if (localName(nodes[i]) === tag) {
        const val = nodes[i].textContent?.trim();
        return val || null;
      }
    }
    return null;
  };
  return {
    title: getVal('title') || '',
    creator: getVal('creator') || '',
    lastModifiedBy: getVal('lastModifiedBy') || '',
    createdDate: getVal('created'),
    modifiedDate: getVal('modified'),
  };
}

function detectHeading(p: Element): { isHeading: boolean; level?: number } {
  const pPr = firstChild(p, 'pPr');
  if (!pPr) return { isHeading: false };
  const pStyle = firstChild(pPr, 'pStyle');
  if (!pStyle) return { isHeading: false };
  const styleVal = (getAttr(pStyle, 'val') || '').trim();
  const lower = styleVal.toLowerCase();
  if (lower === 'title') return { isHeading: true, level: 0 };
  const headingMatch = lower.match(/^heading\s*(\d+)$/);
  if (headingMatch) {
    return { isHeading: true, level: Number(headingMatch[1]) };
  }
  return { isHeading: false };
}

function buildLocationLabel(
  partLabel: string,
  paragraphNumber: number,
  sectionHeading: string,
  tableContext?: string
): string {
  const bits: string[] = [partLabel];
  if (tableContext) bits.push(tableContext);
  bits.push(`¶${paragraphNumber}`);
  if (sectionHeading && sectionHeading !== 'Document Start') {
    const trimmed =
      sectionHeading.length > 48 ? `${sectionHeading.slice(0, 47).trim()}…` : sectionHeading;
    bits.push(trimmed);
  }
  return bits.join(' · ');
}

function computeParagraphTexts(tokens: ParagraphToken[]): { original: string; revised: string } {
  let original = '';
  let revised = '';
  for (const tok of tokens) {
    if (tok.kind === 'text' || tok.kind === 'commentAnchor') {
      original += tok.text;
      revised += tok.text;
    } else if (tok.kind === 'ins' || tok.kind === 'moveTo') {
      revised += tok.text;
    } else if (tok.kind === 'del' || tok.kind === 'moveFrom') {
      original += tok.text;
    }
  }
  return { original: original.trim(), revised: revised.trim() };
}

function contextBeforeFromTokens(tokens: ParagraphToken[], startIndex: number): string {
  let out = '';
  for (let i = 0; i < startIndex; i++) {
    const tok = tokens[i];
    if (tok.kind === 'text' || tok.kind === 'ins' || tok.kind === 'moveTo' || tok.kind === 'commentAnchor') {
      out += tok.text;
    }
  }
  return out;
}

function contextAfterFromTokens(tokens: ParagraphToken[], endIndex: number): string {
  let out = '';
  for (let i = endIndex + 1; i < tokens.length; i++) {
    const tok = tokens[i];
    if (tok.kind === 'text' || tok.kind === 'ins' || tok.kind === 'moveTo' || tok.kind === 'commentAnchor') {
      out += tok.text;
    }
  }
  return out;
}

export function sliceContextBefore(text: string, maxChars: number): string {
  const clean = text.replace(/\s+/g, ' ');
  if (clean.length <= maxChars) return clean;
  const sliceStart = clean.length - maxChars;
  const nextSpace = clean.indexOf(' ', sliceStart);
  const trimmed = nextSpace > sliceStart && nextSpace < clean.length - 4 ? clean.slice(nextSpace + 1) : clean.slice(sliceStart);
  return `…${trimmed}`;
}

export function sliceContextAfter(text: string, maxChars: number): string {
  const clean = text.replace(/\s+/g, ' ');
  if (clean.length <= maxChars) return clean;
  const lastSpace = clean.lastIndexOf(' ', maxChars);
  const trimmed = lastSpace > 4 ? clean.slice(0, lastSpace) : clean.slice(0, maxChars);
  return `${trimmed}…`;
}

export function getContextChars(length: 'short' | 'medium' | 'full'): number {
  if (length === 'short') return 55;
  if (length === 'medium') return 120;
  return 10000;
}

function makeChangeId(orderIndex: number): string {
  return `chg-${String(orderIndex + 1).padStart(4, '0')}`;
}

function parsePartXml(
  doc: Document,
  part: DocumentPartType,
  partLabel: string,
  commentsMap: Map<string, RawComment>,
  startOrderIndex: number,
  seenComments: Set<string>
): { paragraphs: ParsedParagraph[]; changes: TrackedChange[]; nextOrderIndex: number } {
  const paragraphs: ParsedParagraph[] = [];
  const changes: TrackedChange[] = [];
  let orderIndex = startOrderIndex;
  let paragraphNumber = 0;
  let tableCounter = 0;
  let currentSection = 'Document Start';

  const activeCommentAnchors = new Map<string, string>();

  interface PendingChange {
    revisionId: string;
    type: ChangeType;
    author: string;
    date: string | null;
    insertedText: string;
    deletedText: string;
    formattingDetails?: string[];
    affectedText?: string;
    commentText?: string;
    moveName?: string;
    note?: string;
    tokenStart: number;
    tokenEnd: number;
    initials?: string;
  }

  const processParagraph = (p: Element, tableContext?: string) => {
    paragraphNumber += 1;
    const pId = `${part}-${paragraphNumber}`;
    const tokens: ParagraphToken[] = [];
    const pending: PendingChange[] = [];

    // Check paragraph-level property changes (pPrChange) and paragraph mark ins/del
    const pPr = firstChild(p, 'pPr');
    let pPrMarkChange: { kind: 'ins' | 'del'; author: string; date: string | null; revId: string } | null = null;
    let pPrFormatChange: { author: string; date: string | null; revId: string; diffs: string[] } | null = null;

    if (pPr) {
      const pPrChange = firstChild(pPr, 'pPrChange');
      if (pPrChange) {
        const oldPPr = firstChild(pPrChange, 'pPr');
        const diffs = diffProps(describePPr(oldPPr), describePPr(pPr), 'Paragraph formatting updated');
        pPrFormatChange = {
          author: getAttr(pPrChange, 'author') || 'Unknown Author',
          date: getAttr(pPrChange, 'date'),
          revId: getAttr(pPrChange, 'id') || '',
          diffs,
        };
      }

      const pPrRPr = firstChild(pPr, 'rPr');
      if (pPrRPr) {
        const pMarkIns = firstChild(pPrRPr, 'ins');
        const pMarkDel = firstChild(pPrRPr, 'del');
        if (pMarkIns) {
          pPrMarkChange = {
            kind: 'ins',
            author: getAttr(pMarkIns, 'author') || 'Unknown Author',
            date: getAttr(pMarkIns, 'date'),
            revId: getAttr(pMarkIns, 'id') || '',
          };
        } else if (pMarkDel) {
          pPrMarkChange = {
            kind: 'del',
            author: getAttr(pMarkDel, 'author') || 'Unknown Author',
            date: getAttr(pMarkDel, 'date'),
            revId: getAttr(pMarkDel, 'id') || '',
          };
        }
      }
    }

    const pushCommentText = (txt: string) => {
      if (!txt) return;
      for (const [cid, acc] of activeCommentAnchors.entries()) {
        activeCommentAnchors.set(cid, acc + txt);
      }
    };

    const handleRun = (r: Element, wrapperKind: 'text' | 'ins' | 'del' | 'moveFrom' | 'moveTo', wrapperMeta?: { author: string; date: string | null; revId: string; moveName?: string }) => {
      const rPr = firstChild(r, 'rPr');
      const runText = extractTextFromRun(r, wrapperKind === 'del' || wrapperKind === 'moveFrom');

      // Check commentReference inside run
      const commentRefs = directChildren(r, 'commentReference');
      for (const ref of commentRefs) {
        const cid = getAttr(ref, 'id');
        if (cid && commentsMap.has(cid) && !seenComments.has(cid)) {
          seenComments.add(cid);
          const c = commentsMap.get(cid)!;
          const anchor = (activeCommentAnchors.get(cid) || '').trim();
          const tokIdx = Math.max(0, tokens.length - 1);
          pending.push({
            revisionId: `comment-${cid}`,
            type: 'comment',
            author: c.author,
            initials: c.initials,
            date: c.date,
            insertedText: '',
            deletedText: '',
            affectedText: anchor || undefined,
            commentText: c.text,
            tokenStart: tokIdx,
            tokenEnd: tokIdx,
          });
        }
      }

      if (rPr) {
        const rPrChange = firstChild(rPr, 'rPrChange');
        if (rPrChange) {
          const oldRPr = firstChild(rPrChange, 'rPr');
          const diffs = diffProps(describeRPr(oldRPr), describeRPr(rPr), 'Character formatting updated');
          const author = getAttr(rPrChange, 'author') || 'Unknown Author';
          const date = getAttr(rPrChange, 'date');
          const revId = getAttr(rPrChange, 'id') || '';

          const tokStart = tokens.length;
          if (runText) {
            tokens.push({
              kind: wrapperKind,
              text: runText,
              author: wrapperMeta?.author,
              date: wrapperMeta?.date || undefined,
            });
            pushCommentText(runText);
          }
          const tokEnd = Math.max(tokStart, tokens.length - 1);

          // Merge consecutive identical formatting edits within the same paragraph
          const prev = pending[pending.length - 1];
          if (
            prev &&
            prev.type === 'formatting' &&
            prev.author === author &&
            prev.formattingDetails?.join('|') === diffs.join('|') &&
            prev.tokenEnd === tokStart - 1
          ) {
            prev.affectedText = `${prev.affectedText || ''}${runText}`;
            prev.tokenEnd = tokEnd;
          } else {
            pending.push({
              revisionId: revId,
              type: 'formatting',
              author,
              date,
              insertedText: '',
              deletedText: '',
              formattingDetails: diffs,
              affectedText: runText || undefined,
              tokenStart: tokStart,
              tokenEnd: tokEnd,
            });
          }
          return;
        }
      }

      if (!runText) return;
      if (wrapperKind === 'text') {
        tokens.push({ kind: 'text', text: runText });
        pushCommentText(runText);
      } else {
        tokens.push({
          kind: wrapperKind,
          text: runText,
          author: wrapperMeta?.author,
          date: wrapperMeta?.date || undefined,
        });
        if (wrapperKind === 'ins' || wrapperKind === 'moveTo') {
          pushCommentText(runText);
        }
      }
    };

    const walkChildren = (parent: Element) => {
      for (let i = 0; i < parent.childNodes.length; i++) {
        const node = parent.childNodes[i];
        if (node.nodeType !== 1) continue;
        const elem = node as Element;
        const name = localName(elem);

        if (name === 'pPr') continue;

        if (name === 'commentRangeStart') {
          const cid = getAttr(elem, 'id');
          if (cid && !activeCommentAnchors.has(cid)) {
            activeCommentAnchors.set(cid, '');
          }
          continue;
        }

        if (name === 'commentRangeEnd') {
          const cid = getAttr(elem, 'id');
          if (cid && commentsMap.has(cid) && !seenComments.has(cid)) {
            // Will normally be captured at commentReference; keep anchor text around until then
          }
          continue;
        }

        if (name === 'r') {
          handleRun(elem, 'text');
          continue;
        }

        if (name === 'ins' || name === 'del' || name === 'moveFrom' || name === 'moveTo') {
          const author = getAttr(elem, 'author') || 'Unknown Author';
          const date = getAttr(elem, 'date');
          const revId = getAttr(elem, 'id') || '';
          const tokStart = tokens.length;

          const subRuns = directChildren(elem, 'r');
          const allTextParts: string[] = [];

          const collectFromWrapper = (wrapper: Element) => {
            for (let j = 0; j < wrapper.childNodes.length; j++) {
              const sub = wrapper.childNodes[j];
              if (sub.nodeType !== 1) continue;
              const subEl = sub as Element;
              const subName = localName(subEl);
              if (subName === 'r') {
                const txt = extractTextFromRun(subEl, name === 'del' || name === 'moveFrom');
                allTextParts.push(txt);
                handleRun(subEl, name as 'ins' | 'del' | 'moveFrom' | 'moveTo', { author, date, revId });
              } else if (subName === 'hyperlink' || subName === 'smartTag' || subName === 'sdt' || subName === 'sdtContent' || subName === 'fldSimple') {
                collectFromWrapper(subEl);
              } else if (subName === 'ins' && name === 'del') {
                // Rare nested ins inside del — keep collecting
                collectFromWrapper(subEl);
              } else if (subName === 'del' && name === 'ins') {
                collectFromWrapper(subEl);
              }
            }
          };

          if (subRuns.length === 0) {
            collectFromWrapper(elem);
          } else {
            collectFromWrapper(elem);
          }

          const combinedText = allTextParts.join('');
          const tokEnd = Math.max(tokStart, tokens.length - 1);

          if (combinedText.length > 0) {
            const changeType: ChangeType =
              name === 'ins'
                ? 'insertion'
                : name === 'del'
                ? 'deletion'
                : name === 'moveFrom'
                ? 'moveFrom'
                : 'moveTo';

            pending.push({
              revisionId: revId,
              type: changeType,
              author,
              date,
              insertedText: name === 'ins' || name === 'moveTo' ? combinedText : '',
              deletedText: name === 'del' || name === 'moveFrom' ? combinedText : '',
              tokenStart: tokStart,
              tokenEnd: tokEnd,
              note:
                name === 'moveFrom'
                  ? 'Text relocated away from here'
                  : name === 'moveTo'
                  ? 'Text relocated to here'
                  : undefined,
            });
          }
          continue;
        }

        if (
          name === 'hyperlink' ||
          name === 'smartTag' ||
          name === 'sdt' ||
          name === 'sdtContent' ||
          name === 'fldSimple' ||
          name === 'customXml' ||
          name === 'bdo' ||
          name === 'dir'
        ) {
          walkChildren(elem);
          continue;
        }

        // Ignore drawing/textbox nested paragraphs inside the current paragraph pass
        // (we process txbxContent paragraphs separately in the main container walk if needed)
      }
    };

    walkChildren(p);

    const { original, revised } = computeParagraphTexts(tokens);
    const headingInfo = detectHeading(p);
    if (headingInfo.isHeading && revised.trim()) {
      currentSection = revised.trim();
    }

    // Add paragraph-level formatting change
    if (pPrFormatChange) {
      pending.push({
        revisionId: pPrFormatChange.revId,
        type: 'formatting',
        author: pPrFormatChange.author,
        date: pPrFormatChange.date,
        insertedText: '',
        deletedText: '',
        formattingDetails: pPrFormatChange.diffs,
        affectedText: revised.slice(0, 80) + (revised.length > 80 ? '…' : '') || undefined,
        note: 'Paragraph-level formatting',
        tokenStart: 0,
        tokenEnd: Math.max(0, tokens.length - 1),
      });
    }

    // Add paragraph break insertion/deletion if paragraph had no text change duplicating it
    if (pPrMarkChange && original.length === 0 && revised.length === 0) {
      pending.push({
        revisionId: pPrMarkChange.revId,
        type: pPrMarkChange.kind === 'ins' ? 'insertion' : 'deletion',
        author: pPrMarkChange.author,
        date: pPrMarkChange.date,
        insertedText: pPrMarkChange.kind === 'ins' ? '[Paragraph break]' : '',
        deletedText: pPrMarkChange.kind === 'del' ? '[Paragraph break]' : '',
        note: pPrMarkChange.kind === 'ins' ? 'Empty paragraph break inserted' : 'Paragraph break deleted',
        tokenStart: 0,
        tokenEnd: 0,
      });
    }

    const locationLabel = buildLocationLabel(partLabel, paragraphNumber, currentSection, tableContext);

    // Build TrackedChange objects with exact context
    const createdChanges: TrackedChange[] = [];
    for (const item of pending) {
      const id = makeChangeId(orderIndex);
      const beforeContextFull = contextBeforeFromTokens(tokens, item.tokenStart);
      const afterContextFull = contextAfterFromTokens(tokens, item.tokenEnd);

      // Attach changeId to matching tokens for preview cross-highlighting
      if (item.type === 'insertion' || item.type === 'deletion' || item.type === 'moveFrom' || item.type === 'moveTo') {
        for (let t = item.tokenStart; t <= item.tokenEnd && t < tokens.length; t++) {
          if (tokens[t].kind !== 'text') {
            tokens[t].changeId = id;
          }
        }
      }

      createdChanges.push({
        id,
        orderIndex,
        revisionId: item.revisionId,
        type: item.type,
        author: item.author,
        initials: item.initials,
        date: item.date,
        timestampMs: parseTimestamp(item.date),
        part,
        partLabel,
        sectionHeading: currentSection,
        paragraphId: pId,
        paragraphNumber,
        tableContext,
        locationLabel,
        insertedText: item.insertedText,
        deletedText: item.deletedText,
        formattingDetails: item.formattingDetails,
        affectedText: item.affectedText,
        commentText: item.commentText,
        moveName: item.moveName,
        note: item.note,
        tokenStart: item.tokenStart,
        tokenEnd: item.tokenEnd,
        beforeContextFull,
        afterContextFull,
        paragraphOriginal: original,
        paragraphRevised: revised,
      });
      orderIndex += 1;
    }

    const hasAnyContent = original.length > 0 || revised.length > 0 || createdChanges.length > 0;
    if (hasAnyContent) {
      paragraphs.push({
        id: pId,
        part,
        partLabel,
        paragraphNumber,
        sectionHeading: currentSection,
        isHeading: headingInfo.isHeading,
        headingLevel: headingInfo.level,
        tableContext,
        tokens,
        fullOriginalText: original,
        fullRevisedText: revised,
      });
      changes.push(...createdChanges);
    }
  };

  const walkBlockContainer = (container: Element, tableContext?: string) => {
    for (let i = 0; i < container.childNodes.length; i++) {
      const node = container.childNodes[i];
      if (node.nodeType !== 1) continue;
      const elem = node as Element;
      const name = localName(elem);

      if (name === 'p') {
        processParagraph(elem, tableContext);
      } else if (name === 'tbl') {
        tableCounter += 1;
        const tNum = tableCounter;
        const rows = directChildren(elem, 'tr');
        rows.forEach((tr, rIdx) => {
          const cells = directChildren(tr, 'tc');
          cells.forEach((tc, cIdx) => {
            walkBlockContainer(tc, `Table ${tNum}, R${rIdx + 1}C${cIdx + 1}`);
          });
        });
      } else if (name === 'sdt') {
        const sdtContent = firstChild(elem, 'sdtContent');
        if (sdtContent) walkBlockContainer(sdtContent, tableContext);
      } else if (name === 'footnote' || name === 'endnote') {
        const noteId = getAttr(elem, 'id');
        if (noteId === '-1' || noteId === '0') continue; // Separator notes
        walkBlockContainer(elem, `${partLabel} #${noteId}`);
      } else if (name === 'body' || name === 'hdr' || name === 'ftr' || name === 'footnotes' || name === 'endnotes') {
        walkBlockContainer(elem, tableContext);
      }
    }
  };

  walkBlockContainer(doc.documentElement);

  return { paragraphs, changes, nextOrderIndex: orderIndex };
}

/**
 * Group adjacent deletion + insertion by the same author within the same paragraph
 * into a single intuitive "replacement" entry.
 */
export function groupReplacements(rawChanges: TrackedChange[]): TrackedChange[] {
  const result: TrackedChange[] = [];
  let i = 0;
  let newOrder = 0;

  while (i < rawChanges.length) {
    const curr = rawChanges[i];
    const next = rawChanges[i + 1];

    if (
      next &&
      curr.paragraphId === next.paragraphId &&
      curr.author === next.author &&
      ((curr.type === 'deletion' && next.type === 'insertion') ||
        (curr.type === 'insertion' && next.type === 'deletion')) &&
      Math.abs(curr.tokenEnd - next.tokenStart) <= 2 &&
      isWhitespaceOnlyBetween(curr, next)
    ) {
      const del = curr.type === 'deletion' ? curr : next;
      const ins = curr.type === 'insertion' ? curr : next;
      const first = curr.tokenStart <= next.tokenStart ? curr : next;
      const last = curr.tokenEnd >= next.tokenEnd ? curr : next;

      // Ensure timestamps are reasonably close (within 24h) or missing
      const timeGapOk =
        del.timestampMs === null ||
        ins.timestampMs === null ||
        Math.abs(del.timestampMs - ins.timestampMs) <= 24 * 60 * 60 * 1000;

      if (timeGapOk) {
        result.push({
          ...del,
          id: `rep-${String(newOrder + 1).padStart(4, '0')}`,
          orderIndex: newOrder,
          type: 'replacement',
          deletedText: del.deletedText,
          insertedText: ins.insertedText,
          date: ins.date || del.date,
          secondaryDate: del.date && ins.date && del.date !== ins.date ? del.date : null,
          timestampMs: ins.timestampMs ?? del.timestampMs,
          tokenStart: first.tokenStart,
          tokenEnd: last.tokenEnd,
          beforeContextFull: first.beforeContextFull,
          afterContextFull: last.afterContextFull,
          groupedFromIds: [del.id, ins.id],
          note: undefined,
        });
        newOrder += 1;
        i += 2;
        continue;
      }
    }

    result.push({
      ...curr,
      orderIndex: newOrder,
    });
    newOrder += 1;
    i += 1;
  }

  return result;
}

function isWhitespaceOnlyBetween(a: TrackedChange, b: TrackedChange): boolean {
  // Check token adjacency: tokenEnd + 1 === tokenStart, OR only whitespace separated in context
  if (a.tokenEnd + 1 === b.tokenStart || b.tokenEnd + 1 === a.tokenStart) return true;
  const first = a.tokenStart <= b.tokenStart ? a : b;
  const second = first === a ? b : a;
  if (second.beforeContextFull.startsWith(first.beforeContextFull)) {
    const gap = second.beforeContextFull.slice(first.beforeContextFull.length);
    return gap.trim().length <= 1;
  }
  return false;
}

export function computeAuthorSummaries(changes: TrackedChange[]): AuthorSummary[] {
  const map = new Map<string, AuthorSummary>();

  const countWords = (s: string) =>
    s
      .trim()
      .split(/\s+/)
      .filter(Boolean).length;

  for (const ch of changes) {
    let summary = map.get(ch.author);
    if (!summary) {
      summary = {
        author: ch.author,
        total: 0,
        insertions: 0,
        deletions: 0,
        replacements: 0,
        moves: 0,
        formatting: 0,
        comments: 0,
        firstDate: ch.date,
        lastDate: ch.date,
        wordsInserted: 0,
        wordsDeleted: 0,
      };
      map.set(ch.author, summary);
    }

    summary.total += 1;
    if (ch.type === 'insertion') {
      summary.insertions += 1;
      summary.wordsInserted += countWords(ch.insertedText);
    } else if (ch.type === 'deletion') {
      summary.deletions += 1;
      summary.wordsDeleted += countWords(ch.deletedText);
    } else if (ch.type === 'replacement') {
      summary.replacements += 1;
      summary.wordsInserted += countWords(ch.insertedText);
      summary.wordsDeleted += countWords(ch.deletedText);
    } else if (ch.type === 'moveFrom' || ch.type === 'moveTo') {
      summary.moves += 1;
    } else if (ch.type === 'formatting') {
      summary.formatting += 1;
    } else if (ch.type === 'comment') {
      summary.comments += 1;
    }

    if (ch.timestampMs !== null) {
      const firstMs = parseTimestamp(summary.firstDate);
      const lastMs = parseTimestamp(summary.lastDate);
      if (firstMs === null || ch.timestampMs < firstMs) summary.firstDate = ch.date;
      if (lastMs === null || ch.timestampMs > lastMs) summary.lastDate = ch.date;
    }
  }

  return Array.from(map.values()).sort((a, b) => b.total - a.total);
}

export function formatDateTime(dateStr: string | null): string {
  if (!dateStr) return 'No timestamp';
  const d = new Date(dateStr);
  if (Number.isNaN(d.getTime())) return dateStr;
  return d.toLocaleString(undefined, {
    year: 'numeric',
    month: 'short',
    day: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });
}

export function formatShortDate(dateStr: string | null): string {
  if (!dateStr) return '—';
  const d = new Date(dateStr);
  if (Number.isNaN(d.getTime())) return dateStr;
  return d.toLocaleDateString(undefined, {
    year: 'numeric',
    month: 'short',
    day: 'numeric',
  });
}

export function getChangeTypeLabel(type: ChangeType): string {
  switch (type) {
    case 'insertion':
      return 'Inserted';
    case 'deletion':
      return 'Deleted';
    case 'replacement':
      return 'Replaced';
    case 'moveFrom':
      return 'Moved from';
    case 'moveTo':
      return 'Moved to';
    case 'formatting':
      return 'Formatting';
    case 'comment':
      return 'Comment';
  }
}

export async function parseDocxArrayBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  isSample = false
): Promise<ParsedDocument> {
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch {
    throw new Error(
      'This file could not be opened as a .docx Word document. Make sure it is a valid .docx file (not an older binary .doc file).'
    );
  }

  const docXmlFile = zip.file('word/document.xml');
  if (!docXmlFile) {
    throw new Error(
      'No word/document.xml found inside this archive. Please upload a valid Microsoft Word (.docx) document.'
    );
  }

  // Parse core metadata if present
  let coreProps: Partial<DocumentMetadata> = {};
  const coreFile = zip.file('docProps/core.xml');
  if (coreFile) {
    try {
      const coreXml = await coreFile.async('text');
      coreProps = parseCoreProps(parseXml(coreXml));
    } catch {
      // Ignore malformed optional metadata
    }
  }

  // Parse comments if present
  let commentsMap = new Map<string, RawComment>();
  const commentsFile = zip.file('word/comments.xml');
  if (commentsFile) {
    try {
      const commentsXml = await commentsFile.async('text');
      commentsMap = parseCommentsXml(parseXml(commentsXml));
    } catch {
      // Continue without comments if comments.xml is malformed
    }
  }

  const allParagraphs: ParsedParagraph[] = [];
  const allChanges: TrackedChange[] = [];
  const partsScanned: string[] = [];
  const seenComments = new Set<string>();
  let orderIndex = 0;

  // Ordered parts: headers -> document body -> footnotes -> endnotes -> footers
  const partEntries: Array<{ path: string; part: DocumentPartType; label: string }> = [];

  const filePaths = Object.keys(zip.files).sort();
  filePaths
    .filter((p) => /^word\/header\d*\.xml$/i.test(p))
    .forEach((p, idx) => partEntries.push({ path: p, part: 'header', label: `Header ${idx + 1}` }));

  partEntries.push({ path: 'word/document.xml', part: 'body', label: 'Body' });

  filePaths
    .filter((p) => /^word\/footnotes\.xml$/i.test(p))
    .forEach((p) => partEntries.push({ path: p, part: 'footnote', label: 'Footnotes' }));

  filePaths
    .filter((p) => /^word\/endnotes\.xml$/i.test(p))
    .forEach((p) => partEntries.push({ path: p, part: 'endnote', label: 'Endnotes' }));

  filePaths
    .filter((p) => /^word\/footer\d*\.xml$/i.test(p))
    .forEach((p, idx) => partEntries.push({ path: p, part: 'footer', label: `Footer ${idx + 1}` }));

  for (const entry of partEntries) {
    const f = zip.file(entry.path);
    if (!f) continue;
    const xmlStr = await f.async('text');
    const xmlDoc = parseXml(xmlStr);
    const { paragraphs, changes, nextOrderIndex } = parsePartXml(
      xmlDoc,
      entry.part,
      entry.label,
      commentsMap,
      orderIndex,
      seenComments
    );
    allParagraphs.push(...paragraphs);
    allChanges.push(...changes);
    orderIndex = nextOrderIndex;
    partsScanned.push(entry.label);
  }

  // Catch any orphan comments in comments.xml not referenced inline
  for (const [cid, c] of commentsMap.entries()) {
    if (seenComments.has(cid)) continue;
    allChanges.push({
      id: makeChangeId(orderIndex),
      orderIndex,
      revisionId: `comment-${cid}`,
      type: 'comment',
      author: c.author,
      initials: c.initials,
      date: c.date,
      timestampMs: parseTimestamp(c.date),
      part: 'body',
      partLabel: 'Document',
      sectionHeading: 'Unanchored Comment',
      paragraphId: `orphan-${cid}`,
      paragraphNumber: 0,
      locationLabel: 'Document · Unanchored Comment',
      insertedText: '',
      deletedText: '',
      commentText: c.text,
      tokenStart: 0,
      tokenEnd: 0,
      beforeContextFull: '',
      afterContextFull: '',
      paragraphOriginal: '',
      paragraphRevised: '',
    });
    orderIndex += 1;
  }

  const authorsSet = new Set<string>();
  let earliestMs: number | null = null;
  let latestMs: number | null = null;
  let earliestDate: string | null = null;
  let latestDate: string | null = null;

  for (const ch of allChanges) {
    authorsSet.add(ch.author);
    if (ch.timestampMs !== null) {
      if (earliestMs === null || ch.timestampMs < earliestMs) {
        earliestMs = ch.timestampMs;
        earliestDate = ch.date;
      }
      if (latestMs === null || ch.timestampMs > latestMs) {
        latestMs = ch.timestampMs;
        latestDate = ch.date;
      }
    }
  }

  // Keep lint happy on unused WORD_NS_LOCAL
  void WORD_NS_LOCAL;

  const metadata: DocumentMetadata = {
    fileName,
    fileSizeBytes: buffer.byteLength,
    title: coreProps.title || fileName.replace(/\.docx$/i, ''),
    creator: coreProps.creator || '',
    lastModifiedBy: coreProps.lastModifiedBy || '',
    createdDate: coreProps.createdDate || null,
    modifiedDate: coreProps.modifiedDate || null,
    totalParagraphs: allParagraphs.length,
    partsScanned,
    isSample,
  };

  return {
    metadata,
    paragraphs: allParagraphs,
    rawChanges: allChanges,
    authors: Array.from(authorsSet).sort(),
    earliestDate,
    latestDate,
  };
}
