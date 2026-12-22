import {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  Header,
  HeadingLevel,
  Packer,
  PageNumber,
  PageOrientation,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  UnderlineType,
  WidthType,
} from 'docx';
import {
  computeAuthorSummaries,
  formatDateTime,
  getChangeTypeLabel,
  getContextChars,
  sliceContextAfter,
  sliceContextBefore,
} from './docxParser';
import type { DocumentMetadata, ExportOptions, TrackedChange } from '../types/changes';

const COLORS = {
  ink: '101828',
  muted: '475467',
  subtle: '667085',
  border: 'D0D5DD',
  headerBg: 'F2F4F7',
  altRowBg: 'F9FAFB',
  insInk: '067647',
  insBg: 'ECFDF3',
  delInk: 'B42318',
  delBg: 'FEF3F2',
  moveInk: '175CD3',
  moveBg: 'EFF8FF',
  fmtInk: 'B54708',
  fmtBg: 'FFFAEB',
  cmtInk: '344054',
  cmtBg: 'F2F4F7',
};

const HAIRLINE_BORDER = {
  style: BorderStyle.SINGLE,
  size: 4,
  color: COLORS.border,
};

const CELL_BORDERS = {
  top: HAIRLINE_BORDER,
  bottom: HAIRLINE_BORDER,
  left: HAIRLINE_BORDER,
  right: HAIRLINE_BORDER,
};

function typeColorHex(type: TrackedChange['type']): string {
  switch (type) {
    case 'insertion':
      return COLORS.insInk;
    case 'deletion':
      return COLORS.delInk;
    case 'replacement':
      return COLORS.ink;
    case 'moveFrom':
    case 'moveTo':
      return COLORS.moveInk;
    case 'formatting':
      return COLORS.fmtInk;
    case 'comment':
      return COLORS.cmtInk;
  }
}

function buildExactChangeRuns(ch: TrackedChange): TextRun[] {
  const runs: TextRun[] = [];
  const size = 17; // 8.5pt

  if (ch.type === 'insertion') {
    runs.push(
      new TextRun({
        text: ch.insertedText || '[Empty insertion]',
        color: COLORS.insInk,
        underline: { type: UnderlineType.SINGLE, color: COLORS.insInk },
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.insBg },
        size,
        font: 'Calibri',
      })
    );
  } else if (ch.type === 'deletion') {
    runs.push(
      new TextRun({
        text: ch.deletedText || '[Empty deletion]',
        color: COLORS.delInk,
        strike: true,
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.delBg },
        size,
        font: 'Calibri',
      })
    );
  } else if (ch.type === 'replacement') {
    runs.push(
      new TextRun({
        text: ch.deletedText,
        color: COLORS.delInk,
        strike: true,
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.delBg },
        size,
        font: 'Calibri',
      })
    );
    runs.push(
      new TextRun({
        text: '  →  ',
        color: COLORS.subtle,
        bold: true,
        size,
        font: 'Calibri',
      })
    );
    runs.push(
      new TextRun({
        text: ch.insertedText,
        color: COLORS.insInk,
        underline: { type: UnderlineType.SINGLE, color: COLORS.insInk },
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.insBg },
        size,
        font: 'Calibri',
      })
    );
  } else if (ch.type === 'moveFrom') {
    runs.push(
      new TextRun({
        text: ch.deletedText,
        color: COLORS.moveInk,
        strike: true,
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.moveBg },
        size,
        font: 'Calibri',
      })
    );
  } else if (ch.type === 'moveTo') {
    runs.push(
      new TextRun({
        text: ch.insertedText,
        color: COLORS.moveInk,
        underline: { type: UnderlineType.DOUBLE, color: COLORS.moveInk },
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.moveBg },
        size,
        font: 'Calibri',
      })
    );
  } else if (ch.type === 'formatting') {
    const details = ch.formattingDetails?.join('; ') || 'Formatting changed';
    runs.push(
      new TextRun({
        text: details,
        color: COLORS.fmtInk,
        bold: true,
        size,
        font: 'Calibri',
      })
    );
    if (ch.affectedText) {
      runs.push(
        new TextRun({
          text: `\nApplied to: “${ch.affectedText.slice(0, 100)}${ch.affectedText.length > 100 ? '…' : ''}”`,
          color: COLORS.muted,
          italics: true,
          size: 16,
          font: 'Calibri',
        })
      );
    }
  } else if (ch.type === 'comment') {
    runs.push(
      new TextRun({
        text: ch.commentText || '[Empty comment]',
        color: COLORS.ink,
        italics: true,
        size,
        font: 'Calibri',
      })
    );
    if (ch.affectedText) {
      runs.push(
        new TextRun({
          text: `\nOn text: “${ch.affectedText.slice(0, 90)}${ch.affectedText.length > 90 ? '…' : ''}”`,
          color: COLORS.subtle,
          size: 15,
          font: 'Calibri',
        })
      );
    }
  }

  return runs;
}

function buildContextRuns(ch: TrackedChange, contextLength: ExportOptions['contextLength']): TextRun[] {
  const size = 16; // 8pt
  const maxChars = getContextChars(contextLength);
  const runs: TextRun[] = [];

  if (ch.type === 'comment' && !ch.beforeContextFull && !ch.afterContextFull && !ch.affectedText) {
    runs.push(new TextRun({ text: 'Unanchored document comment.', color: COLORS.subtle, italics: true, size, font: 'Calibri' }));
    return runs;
  }

  const before = sliceContextBefore(ch.beforeContextFull, maxChars);
  const after = sliceContextAfter(ch.afterContextFull, maxChars);

  if (before) {
    runs.push(new TextRun({ text: before, color: COLORS.muted, size, font: 'Calibri' }));
  }

  if (ch.type === 'deletion') {
    runs.push(
      new TextRun({
        text: ch.deletedText,
        color: COLORS.delInk,
        strike: true,
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.delBg },
        size,
        font: 'Calibri',
      })
    );
  } else if (ch.type === 'insertion') {
    runs.push(
      new TextRun({
        text: ch.insertedText,
        color: COLORS.insInk,
        underline: { type: UnderlineType.SINGLE, color: COLORS.insInk },
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.insBg },
        size,
        font: 'Calibri',
      })
    );
  } else if (ch.type === 'replacement') {
    runs.push(
      new TextRun({
        text: ch.deletedText,
        color: COLORS.delInk,
        strike: true,
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.delBg },
        size,
        font: 'Calibri',
      })
    );
    runs.push(
      new TextRun({
        text: ch.insertedText,
        color: COLORS.insInk,
        underline: { type: UnderlineType.SINGLE, color: COLORS.insInk },
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.insBg },
        size,
        font: 'Calibri',
      })
    );
  } else if (ch.type === 'moveFrom') {
    runs.push(
      new TextRun({
        text: ch.deletedText,
        color: COLORS.moveInk,
        strike: true,
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.moveBg },
        size,
        font: 'Calibri',
      })
    );
  } else if (ch.type === 'moveTo') {
    runs.push(
      new TextRun({
        text: ch.insertedText,
        color: COLORS.moveInk,
        underline: { type: UnderlineType.DOUBLE, color: COLORS.moveInk },
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.moveBg },
        size,
        font: 'Calibri',
      })
    );
  } else if (ch.type === 'formatting' && ch.affectedText) {
    runs.push(
      new TextRun({
        text: ch.affectedText,
        color: COLORS.fmtInk,
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.fmtBg },
        size,
        font: 'Calibri',
      })
    );
  } else if (ch.type === 'comment' && ch.affectedText) {
    runs.push(
      new TextRun({
        text: ch.affectedText,
        color: COLORS.ink,
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: 'FEF9C3' },
        size,
        font: 'Calibri',
      })
    );
  }

  if (after) {
    runs.push(new TextRun({ text: after, color: COLORS.muted, size, font: 'Calibri' }));
  }

  if (runs.length === 0) {
    runs.push(new TextRun({ text: ch.paragraphRevised || ch.paragraphOriginal || '—', color: COLORS.muted, size, font: 'Calibri' }));
  }

  return runs;
}

function headerCell(text: string, widthPct: number, align: (typeof AlignmentType)[keyof typeof AlignmentType] = AlignmentType.LEFT): TableCell {
  return new TableCell({
    width: { size: widthPct, type: WidthType.PERCENTAGE },
    shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.headerBg },
    borders: CELL_BORDERS,
    margins: { top: 90, bottom: 90, left: 110, right: 110 },
    children: [
      new Paragraph({
        alignment: align,
        children: [
          new TextRun({
            text,
            bold: true,
            size: 16,
            color: COLORS.ink,
            font: 'Calibri',
          }),
        ],
      }),
    ],
  });
}

function buildChangeLogTable(changes: TrackedChange[], contextLength: ExportOptions['contextLength']): Table {
  // Column widths sum to 100%
  const colWidths = [4, 15, 9, 14, 24, 34];

  const headerRow = new TableRow({
    tableHeader: true,
    cantSplit: true,
    children: [
      headerCell('#', colWidths[0], AlignmentType.CENTER),
      headerCell('Location & Section', colWidths[1]),
      headerCell('Change Type', colWidths[2]),
      headerCell('Author & Timestamp', colWidths[3]),
      headerCell('Exact Change', colWidths[4]),
      headerCell('Surrounding Context', colWidths[5]),
    ],
  });

  const rows = changes.map((ch, idx) => {
    const fill = idx % 2 === 1 ? COLORS.altRowBg : undefined;
    const shading = fill ? { type: ShadingType.CLEAR, color: 'auto', fill } : undefined;

    return new TableRow({
      cantSplit: true,
      children: [
        new TableCell({
          width: { size: colWidths[0], type: WidthType.PERCENTAGE },
          shading,
          borders: CELL_BORDERS,
          margins: { top: 80, bottom: 80, left: 70, right: 70 },
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [new TextRun({ text: String(idx + 1), size: 16, color: COLORS.subtle, font: 'Calibri' })],
            }),
          ],
        }),
        new TableCell({
          width: { size: colWidths[1], type: WidthType.PERCENTAGE },
          shading,
          borders: CELL_BORDERS,
          margins: { top: 80, bottom: 80, left: 100, right: 100 },
          children: [
            new Paragraph({
              spacing: { after: 30 },
              children: [
                new TextRun({
                  text: ch.sectionHeading || ch.partLabel,
                  bold: true,
                  size: 16,
                  color: COLORS.ink,
                  font: 'Calibri',
                }),
              ],
            }),
            new Paragraph({
              children: [
                new TextRun({
                  text: [ch.partLabel, ch.tableContext, ch.paragraphNumber ? `¶${ch.paragraphNumber}` : '']
                    .filter(Boolean)
                    .join(' · '),
                  size: 14,
                  color: COLORS.subtle,
                  font: 'Calibri',
                }),
              ],
            }),
          ],
        }),
        new TableCell({
          width: { size: colWidths[2], type: WidthType.PERCENTAGE },
          shading,
          borders: CELL_BORDERS,
          margins: { top: 80, bottom: 80, left: 90, right: 90 },
          children: [
            new Paragraph({
              children: [
                new TextRun({
                  text: getChangeTypeLabel(ch.type),
                  bold: true,
                  size: 16,
                  color: typeColorHex(ch.type),
                  font: 'Calibri',
                }),
              ],
            }),
            ...(ch.note
              ? [
                  new Paragraph({
                    spacing: { before: 20 },
                    children: [new TextRun({ text: ch.note, size: 14, color: COLORS.subtle, font: 'Calibri' })],
                  }),
                ]
              : []),
          ],
        }),
        new TableCell({
          width: { size: colWidths[3], type: WidthType.PERCENTAGE },
          shading,
          borders: CELL_BORDERS,
          margins: { top: 80, bottom: 80, left: 100, right: 100 },
          children: [
            new Paragraph({
              spacing: { after: 25 },
              children: [new TextRun({ text: ch.author, bold: true, size: 16, color: COLORS.ink, font: 'Calibri' })],
            }),
            new Paragraph({
              children: [
                new TextRun({
                  text: formatDateTime(ch.date),
                  size: 14,
                  color: COLORS.subtle,
                  font: 'Calibri',
                }),
              ],
            }),
          ],
        }),
        new TableCell({
          width: { size: colWidths[4], type: WidthType.PERCENTAGE },
          shading,
          borders: CELL_BORDERS,
          margins: { top: 80, bottom: 80, left: 100, right: 100 },
          children: [
            new Paragraph({
              spacing: { line: 240 },
              children: buildExactChangeRuns(ch),
            }),
          ],
        }),
        new TableCell({
          width: { size: colWidths[5], type: WidthType.PERCENTAGE },
          shading,
          borders: CELL_BORDERS,
          margins: { top: 80, bottom: 80, left: 100, right: 100 },
          children: [
            new Paragraph({
              spacing: { line: 240 },
              children: buildContextRuns(ch, contextLength),
            }),
          ],
        }),
      ],
    });
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [headerRow, ...rows],
  });
}

function buildAuthorSummaryTable(changes: TrackedChange[]): Table {
  const summaries = computeAuthorSummaries(changes);
  const widths = [24, 10, 10, 11, 9, 10, 9, 8, 9];

  const headerRow = new TableRow({
    tableHeader: true,
    cantSplit: true,
    children: [
      headerCell('Reviewer / Author', widths[0]),
      headerCell('Inserted', widths[1], AlignmentType.RIGHT),
      headerCell('Deleted', widths[2], AlignmentType.RIGHT),
      headerCell('Replaced', widths[3], AlignmentType.RIGHT),
      headerCell('Moved', widths[4], AlignmentType.RIGHT),
      headerCell('Format', widths[5], AlignmentType.RIGHT),
      headerCell('Comment', widths[6], AlignmentType.RIGHT),
      headerCell('Total', widths[7], AlignmentType.RIGHT),
      headerCell('Net Words', widths[8], AlignmentType.RIGHT),
    ],
  });

  const rows = summaries.map((s, idx) => {
    const net = s.wordsInserted - s.wordsDeleted;
    const fill = idx % 2 === 1 ? COLORS.altRowBg : undefined;
    const shading = fill ? { type: ShadingType.CLEAR, color: 'auto', fill } : undefined;
    const numCell = (val: string, widthPct: number, bold = false, color = COLORS.ink) =>
      new TableCell({
        width: { size: widthPct, type: WidthType.PERCENTAGE },
        shading,
        borders: CELL_BORDERS,
        margins: { top: 70, bottom: 70, left: 80, right: 80 },
        children: [
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [new TextRun({ text: val, bold, size: 16, color, font: 'Calibri' })],
          }),
        ],
      });

    return new TableRow({
      cantSplit: true,
      children: [
        new TableCell({
          width: { size: widths[0], type: WidthType.PERCENTAGE },
          shading,
          borders: CELL_BORDERS,
          margins: { top: 70, bottom: 70, left: 100, right: 100 },
          children: [
            new Paragraph({
              children: [new TextRun({ text: s.author, bold: true, size: 16, color: COLORS.ink, font: 'Calibri' })],
            }),
          ],
        }),
        numCell(String(s.insertions), widths[1], false, COLORS.insInk),
        numCell(String(s.deletions), widths[2], false, COLORS.delInk),
        numCell(String(s.replacements), widths[3]),
        numCell(String(s.moves), widths[4], false, COLORS.moveInk),
        numCell(String(s.formatting), widths[5], false, COLORS.fmtInk),
        numCell(String(s.comments), widths[6], false, COLORS.cmtInk),
        numCell(String(s.total), widths[7], true),
        numCell(net > 0 ? `+${net}` : String(net), widths[8], false, COLORS.muted),
      ],
    });
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [headerRow, ...rows],
  });
}

function buildOverviewStrip(changes: TrackedChange[]): Table {
  const counts = {
    total: changes.length,
    ins: changes.filter((c) => c.type === 'insertion').length,
    del: changes.filter((c) => c.type === 'deletion').length,
    rep: changes.filter((c) => c.type === 'replacement').length,
    move: changes.filter((c) => c.type === 'moveFrom' || c.type === 'moveTo').length,
    fmt: changes.filter((c) => c.type === 'formatting').length,
    cmt: changes.filter((c) => c.type === 'comment').length,
    authors: new Set(changes.map((c) => c.author)).size,
  };

  const items: Array<{ label: string; value: number; color: string }> = [
    { label: 'Total Changes', value: counts.total, color: COLORS.ink },
    { label: 'Reviewers', value: counts.authors, color: COLORS.ink },
    { label: 'Insertions', value: counts.ins, color: COLORS.insInk },
    { label: 'Deletions', value: counts.del, color: COLORS.delInk },
    { label: 'Replacements', value: counts.rep, color: COLORS.ink },
    { label: 'Moves', value: counts.move, color: COLORS.moveInk },
    { label: 'Formatting', value: counts.fmt, color: COLORS.fmtInk },
    { label: 'Comments', value: counts.cmt, color: COLORS.cmtInk },
  ];

  const widthPct = 100 / items.length;
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        cantSplit: true,
        children: items.map(
          (item) =>
            new TableCell({
              width: { size: widthPct, type: WidthType.PERCENTAGE },
              shading: { type: ShadingType.CLEAR, color: 'auto', fill: COLORS.headerBg },
              borders: CELL_BORDERS,
              margins: { top: 90, bottom: 90, left: 90, right: 90 },
              children: [
                new Paragraph({
                  spacing: { after: 25 },
                  children: [
                    new TextRun({
                      text: item.label,
                      size: 14,
                      color: COLORS.subtle,
                      font: 'Calibri',
                    }),
                  ],
                }),
                new Paragraph({
                  children: [
                    new TextRun({
                      text: String(item.value),
                      bold: true,
                      size: 28,
                      color: item.color,
                      font: 'Calibri',
                    }),
                  ],
                }),
              ],
            })
        ),
      }),
    ],
  });
}

function orderChangesForExport(changes: TrackedChange[], grouping: ExportOptions['grouping']): TrackedChange[] {
  const copy = [...changes];
  if (grouping === 'chronological') {
    copy.sort((a, b) => (a.timestampMs ?? Number.MAX_SAFE_INTEGER) - (b.timestampMs ?? Number.MAX_SAFE_INTEGER));
  } else if (grouping === 'author') {
    copy.sort((a, b) => a.author.localeCompare(b.author) || a.orderIndex - b.orderIndex);
  } else {
    copy.sort((a, b) => a.orderIndex - b.orderIndex);
  }
  return copy;
}

export async function generateDocxReportBlob(
  metadata: DocumentMetadata,
  changes: TrackedChange[],
  options: ExportOptions
): Promise<Blob> {
  const ordered = orderChangesForExport(changes, options.grouping);
  const generatedAt = new Date().toLocaleString(undefined, {
    year: 'numeric',
    month: 'long',
    day: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });

  const children: Array<Paragraph | Table> = [
    new Paragraph({
      spacing: { after: 60 },
      children: [
        new TextRun({
          text: options.reportTitle || 'Tracked Changes Audit Report',
          bold: true,
          size: 36,
          color: COLORS.ink,
          font: 'Georgia',
        }),
      ],
    }),
    new Paragraph({
      spacing: { after: 200 },
      children: [
        new TextRun({
          text: `Source document: ${metadata.fileName}  ·  Generated: ${generatedAt}  ·  ${ordered.length} change${ordered.length === 1 ? '' : 's'} included`,
          size: 18,
          color: COLORS.muted,
          font: 'Calibri',
        }),
      ],
    }),
  ];

  if (options.includeSummary) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        spacing: { before: 120, after: 80 },
        children: [new TextRun({ text: 'Summary', bold: true, size: 24, color: COLORS.ink, font: 'Georgia' })],
      })
    );
    children.push(buildOverviewStrip(ordered));
  }

  if (options.includeAuthorBreakdown) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        spacing: { before: 240, after: 80 },
        children: [
          new TextRun({ text: 'Changes by Author', bold: true, size: 24, color: COLORS.ink, font: 'Georgia' }),
        ],
      })
    );
    children.push(buildAuthorSummaryTable(ordered));
  }

  if (options.grouping === 'author') {
    const byAuthor = new Map<string, TrackedChange[]>();
    for (const ch of ordered) {
      const list = byAuthor.get(ch.author) || [];
      list.push(ch);
      byAuthor.set(ch.author, list);
    }
    for (const [author, authorChanges] of byAuthor.entries()) {
      children.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 280, after: 80 },
          children: [
            new TextRun({
              text: `${author} (${authorChanges.length} change${authorChanges.length === 1 ? '' : 's'})`,
              bold: true,
              size: 24,
              color: COLORS.ink,
              font: 'Georgia',
            }),
          ],
        })
      );
      children.push(buildChangeLogTable(authorChanges, options.contextLength));
    }
  } else {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        spacing: { before: 280, after: 80 },
        children: [
          new TextRun({
            text:
              options.grouping === 'chronological'
                ? 'Complete Change Log (Chronological Order)'
                : 'Complete Change Log (Document Order)',
            bold: true,
            size: 24,
            color: COLORS.ink,
            font: 'Georgia',
          }),
        ],
      })
    );
    children.push(buildChangeLogTable(ordered, options.contextLength));
  }

  const isLandscape = options.orientation === 'landscape';

  const doc = new Document({
    title: options.reportTitle || `Change Log — ${metadata.title}`,
    creator: 'Redline Ledger',
    description: `Complete tracked changes audit report for ${metadata.fileName}`,
    sections: [
      {
        properties: {
          page: {
            size: isLandscape
              ? { orientation: PageOrientation.LANDSCAPE, width: 15840, height: 12240 }
              : { orientation: PageOrientation.PORTRAIT, width: 12240, height: 15840 },
            margin: {
              top: 720,
              right: 720,
              bottom: 720,
              left: 720,
            },
          },
        },
        headers: {
          default: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [
                  new TextRun({
                    text: `${options.reportTitle || 'Tracked Changes Audit Report'} — ${metadata.fileName}`,
                    size: 14,
                    color: COLORS.subtle,
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          }),
        },
        footers: {
          default: new Footer({
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({ text: 'Page ', size: 14, color: COLORS.subtle, font: 'Calibri' }),
                  new TextRun({ children: [PageNumber.CURRENT], size: 14, color: COLORS.subtle, font: 'Calibri' }),
                  new TextRun({ text: ' of ', size: 14, color: COLORS.subtle, font: 'Calibri' }),
                  new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 14, color: COLORS.subtle, font: 'Calibri' }),
                ],
              }),
            ],
          }),
        },
        children,
      },
    ],
  });

  return Packer.toBlob(doc);
}

function escapeCsv(val: string): string {
  const safe = val.replace(/\r?\n/g, ' ');
  if (/[",]/.test(safe)) {
    return `"${safe.replace(/"/g, '""')}"`;
  }
  return safe;
}

export function generateCsvReportBlob(changes: TrackedChange[], options: ExportOptions): Blob {
  const ordered = orderChangesForExport(changes, options.grouping);
  const maxChars = getContextChars(options.contextLength);

  const header = [
    '#',
    'Location',
    'Part',
    'Table / Sub-location',
    'Section Heading',
    'Paragraph #',
    'Change Type',
    'Author',
    'Timestamp',
    'Deleted / Before',
    'Inserted / After',
    'Formatting Details',
    'Comment Text',
    'Context Before',
    'Context After',
    'Full Paragraph (Original)',
    'Full Paragraph (Revised)',
  ];

  const rows = ordered.map((ch, idx) => [
    String(idx + 1),
    ch.locationLabel,
    ch.partLabel,
    ch.tableContext || '',
    ch.sectionHeading,
    ch.paragraphNumber ? String(ch.paragraphNumber) : '',
    getChangeTypeLabel(ch.type),
    ch.author,
    ch.date ? formatDateTime(ch.date) : '',
    ch.deletedText,
    ch.insertedText,
    ch.formattingDetails ? ch.formattingDetails.join('; ') : '',
    ch.commentText || '',
    sliceContextBefore(ch.beforeContextFull, maxChars),
    sliceContextAfter(ch.afterContextFull, maxChars),
    ch.paragraphOriginal,
    ch.paragraphRevised,
  ]);

  const csvLines = [header, ...rows].map((row) => row.map(escapeCsv).join(','));
  // Add UTF-8 BOM so Excel opens curly quotes and arrows properly
  return new Blob(['\uFEFF' + csvLines.join('\r\n')], { type: 'text/csv;charset=utf-8' });
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function generateHtmlReportBlob(
  metadata: DocumentMetadata,
  changes: TrackedChange[],
  options: ExportOptions
): Blob {
  const ordered = orderChangesForExport(changes, options.grouping);
  const maxChars = getContextChars(options.contextLength);
  const summaries = computeAuthorSummaries(ordered);

  const renderExact = (ch: TrackedChange): string => {
    if (ch.type === 'insertion') return `<ins>${escapeHtml(ch.insertedText)}</ins>`;
    if (ch.type === 'deletion') return `<del>${escapeHtml(ch.deletedText)}</del>`;
    if (ch.type === 'replacement') {
      return `<del>${escapeHtml(ch.deletedText)}</del> <span class="arrow">→</span> <ins>${escapeHtml(ch.insertedText)}</ins>`;
    }
    if (ch.type === 'moveFrom') return `<span class="move-from">${escapeHtml(ch.deletedText)}</span>`;
    if (ch.type === 'moveTo') return `<span class="move-to">${escapeHtml(ch.insertedText)}</span>`;
    if (ch.type === 'formatting') {
      return `<span class="fmt">${escapeHtml((ch.formattingDetails || []).join('; '))}</span>${
        ch.affectedText ? `<div class="sub">On: “${escapeHtml(ch.affectedText)}”</div>` : ''
      }`;
    }
    return `<div class="cmt">${escapeHtml(ch.commentText || '')}</div>${
      ch.affectedText ? `<div class="sub">Anchor: “${escapeHtml(ch.affectedText)}”</div>` : ''
    }`;
  };

  const renderContext = (ch: TrackedChange): string => {
    const before = escapeHtml(sliceContextBefore(ch.beforeContextFull, maxChars));
    const after = escapeHtml(sliceContextAfter(ch.afterContextFull, maxChars));
    let mid = '';
    if (ch.type === 'deletion') mid = `<del>${escapeHtml(ch.deletedText)}</del>`;
    else if (ch.type === 'insertion') mid = `<ins>${escapeHtml(ch.insertedText)}</ins>`;
    else if (ch.type === 'replacement') {
      mid = `<del>${escapeHtml(ch.deletedText)}</del><ins>${escapeHtml(ch.insertedText)}</ins>`;
    } else if (ch.type === 'moveFrom') mid = `<span class="move-from">${escapeHtml(ch.deletedText)}</span>`;
    else if (ch.type === 'moveTo') mid = `<span class="move-to">${escapeHtml(ch.insertedText)}</span>`;
    else if (ch.type === 'formatting' && ch.affectedText) {
      mid = `<span class="fmt-hl">${escapeHtml(ch.affectedText)}</span>`;
    } else if (ch.type === 'comment' && ch.affectedText) {
      mid = `<span class="cmt-hl">${escapeHtml(ch.affectedText)}</span>`;
    }
    return `${before}${mid}${after}` || escapeHtml(ch.paragraphRevised || ch.paragraphOriginal || '—');
  };

  const authorRows = summaries
    .map(
      (s) => `<tr>
        <td><strong>${escapeHtml(s.author)}</strong></td>
        <td class="num ins-txt">${s.insertions}</td>
        <td class="num del-txt">${s.deletions}</td>
        <td class="num">${s.replacements}</td>
        <td class="num">${s.moves}</td>
        <td class="num">${s.formatting}</td>
        <td class="num">${s.comments}</td>
        <td class="num"><strong>${s.total}</strong></td>
      </tr>`
    )
    .join('');

  const changeRows = ordered
    .map(
      (ch, idx) => `<tr>
        <td class="num muted">${idx + 1}</td>
        <td>
          <strong>${escapeHtml(ch.sectionHeading)}</strong>
          <div class="sub">${escapeHtml([ch.partLabel, ch.tableContext, ch.paragraphNumber ? `¶${ch.paragraphNumber}` : ''].filter(Boolean).join(' · '))}</div>
        </td>
        <td class="type-cell">${escapeHtml(getChangeTypeLabel(ch.type))}</td>
        <td>
          <strong>${escapeHtml(ch.author)}</strong>
          <div class="sub">${escapeHtml(formatDateTime(ch.date))}</div>
        </td>
        <td>${renderExact(ch)}</td>
        <td class="context">${renderContext(ch)}</td>
      </tr>`
    )
    .join('');

  const html = `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8"/>
<title>${escapeHtml(options.reportTitle)} — ${escapeHtml(metadata.fileName)}</title>
<style>
  body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif; color: #101828; margin: 32px; font-size: 13px; line-height: 1.45; }
  h1 { font-family: Georgia, serif; font-size: 26px; margin: 0 0 6px; }
  h2 { font-family: Georgia, serif; font-size: 17px; margin: 28px 0 10px; border-bottom: 1px solid #E4E7EC; padding-bottom: 6px; }
  .meta { color: #475467; font-size: 12px; margin-bottom: 20px; }
  table { width: 100%; border-collapse: collapse; margin-top: 8px; }
  th, td { border: 1px solid #E4E7EC; padding: 8px 10px; text-align: left; vertical-align: top; }
  th { background: #F2F4F7; font-weight: 600; font-size: 12px; }
  tbody tr:nth-child(even) { background: #F9FAFB; }
  .num { text-align: right; font-variant-numeric: tabular-nums; }
  .sub { font-size: 11px; color: #667085; margin-top: 3px; }
  .muted { color: #667085; }
  .type-cell { font-weight: 600; white-space: nowrap; }
  ins { background: #ECFDF3; color: #067647; text-decoration: underline; padding: 0 2px; }
  del { background: #FEF3F2; color: #B42318; text-decoration: line-through; padding: 0 2px; }
  .ins-txt { color: #067647; }
  .del-txt { color: #B42318; }
  .move-from { background: #EFF8FF; color: #175CD3; text-decoration: line-through; padding: 0 2px; }
  .move-to { background: #EFF8FF; color: #175CD3; text-decoration: underline; padding: 0 2px; }
  .fmt { color: #B54708; font-weight: 600; }
  .fmt-hl { background: #FFFAEB; color: #B54708; }
  .cmt-hl { background: #FEF9C3; border-bottom: 1px solid #CA8A04; }
  .arrow { color: #667085; font-weight: 700; }
  .context { color: #475467; }
  @media print { body { margin: 12px; } tr { break-inside: avoid; } }
</style>
</head>
<body>
  <h1>${escapeHtml(options.reportTitle)}</h1>
  <div class="meta">Source file: ${escapeHtml(metadata.fileName)} · Generated: ${escapeHtml(new Date().toLocaleString())} · ${ordered.length} change${ordered.length === 1 ? '' : 's'}</div>
  ${
    options.includeAuthorBreakdown
      ? `<h2>Changes by Author</h2>
        <table>
          <thead><tr><th>Author</th><th class="num">Inserted</th><th class="num">Deleted</th><th class="num">Replaced</th><th class="num">Moved</th><th class="num">Format</th><th class="num">Comments</th><th class="num">Total</th></tr></thead>
          <tbody>${authorRows}</tbody>
        </table>`
      : ''
  }
  <h2>Complete Change Log</h2>
  <table>
    <thead><tr><th class="num">#</th><th>Location & Section</th><th>Type</th><th>Author & Timestamp</th><th>Exact Change</th><th>Surrounding Context</th></tr></thead>
    <tbody>${changeRows}</tbody>
  </table>
</body>
</html>`;

  return new Blob([html], { type: 'text/html;charset=utf-8' });
}

export function triggerDownload(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}
