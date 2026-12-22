export type ChangeType =
  | 'insertion'
  | 'deletion'
  | 'replacement'
  | 'moveFrom'
  | 'moveTo'
  | 'formatting'
  | 'comment';

export type ContextLength = 'short' | 'medium' | 'full';

export type DocumentPartType = 'body' | 'header' | 'footer' | 'footnote' | 'endnote';

export interface ParagraphToken {
  kind: 'text' | 'ins' | 'del' | 'moveFrom' | 'moveTo' | 'commentAnchor';
  text: string;
  changeId?: string;
  author?: string;
  date?: string;
  commentId?: string;
}

export interface ParsedParagraph {
  id: string;
  part: DocumentPartType;
  partLabel: string;
  paragraphNumber: number;
  sectionHeading: string;
  isHeading: boolean;
  headingLevel?: number;
  tableContext?: string;
  tokens: ParagraphToken[];
  fullOriginalText: string;
  fullRevisedText: string;
}

export interface TrackedChange {
  id: string;
  orderIndex: number;
  revisionId: string;
  type: ChangeType;
  author: string;
  initials?: string;
  date: string | null;
  timestampMs: number | null;
  part: DocumentPartType;
  partLabel: string;
  sectionHeading: string;
  paragraphId: string;
  paragraphNumber: number;
  tableContext?: string;
  locationLabel: string;
  /** Exact text inserted (or new text for replacement, or moved text for moveTo) */
  insertedText: string;
  /** Exact text deleted (or old text for replacement, or moved text for moveFrom) */
  deletedText: string;
  /** For formatting edits: human-readable property diffs */
  formattingDetails?: string[];
  /** For formatting edits or comments: the text span affected */
  affectedText?: string;
  /** For comments: comment body text */
  commentText?: string;
  /** Move group name if part of moveFrom / moveTo */
  moveName?: string;
  /** Special note (e.g. "Paragraph break inserted", "Table row deleted") */
  note?: string;
  /** Token index range inside the parent paragraph for exact highlight placement */
  tokenStart: number;
  tokenEnd: number;
  /** Surrounding text immediately before the change (full available in paragraph) */
  beforeContextFull: string;
  /** Surrounding text immediately after the change (full available in paragraph) */
  afterContextFull: string;
  /** Original paragraph text (before edits) */
  paragraphOriginal: string;
  /** Revised paragraph text (after edits) */
  paragraphRevised: string;
  /** If grouped replacement, stores the constituent raw change IDs */
  groupedFromIds?: string[];
  /** Paired timestamp for replacement when del and ins dates differ slightly */
  secondaryDate?: string | null;
}

export interface DocumentMetadata {
  fileName: string;
  fileSizeBytes: number;
  title: string;
  creator: string;
  lastModifiedBy: string;
  createdDate: string | null;
  modifiedDate: string | null;
  totalParagraphs: number;
  partsScanned: string[];
  isSample?: boolean;
}

export interface ParsedDocument {
  metadata: DocumentMetadata;
  paragraphs: ParsedParagraph[];
  rawChanges: TrackedChange[];
  authors: string[];
  earliestDate: string | null;
  latestDate: string | null;
}

export interface AuthorSummary {
  author: string;
  total: number;
  insertions: number;
  deletions: number;
  replacements: number;
  moves: number;
  formatting: number;
  comments: number;
  firstDate: string | null;
  lastDate: string | null;
  wordsInserted: number;
  wordsDeleted: number;
}

export type SortMode = 'document' | 'newest' | 'oldest' | 'author' | 'type';

export type WorkspaceView = 'log' | 'authors' | 'preview';

export interface ExportOptions {
  format: 'docx' | 'csv' | 'html';
  reportTitle: string;
  scope: 'all' | 'filtered';
  grouping: 'document' | 'chronological' | 'author';
  contextLength: ContextLength;
  includeFormatting: boolean;
  includeComments: boolean;
  includeSummary: boolean;
  includeAuthorBreakdown: boolean;
  orientation: 'landscape' | 'portrait';
}
