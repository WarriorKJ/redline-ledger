/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { useMemo, useRef, useState } from 'react';
import { Download, Search, Upload, X } from 'lucide-react';
import { ByAuthorView } from './components/ByAuthorView';
import { ChangeDetailDrawer } from './components/ChangeDetailDrawer';
import { ChangeTypeText, ContextSnippetView, ExactChangeView } from './components/ChangeText';
import { DocumentPreviewView } from './components/DocumentPreviewView';
import { ExportModal } from './components/ExportModal';
import { UploadScreen } from './components/UploadScreen';
import {
  formatDateTime,
  formatShortDate,
  groupReplacements,
  parseDocxArrayBuffer,
} from './lib/docxParser';
import { generateSampleDocxBuffer } from './lib/sampleDocx';
import type {
  ChangeType,
  ContextLength,
  ParsedDocument,
  SortMode,
  TrackedChange,
  WorkspaceView,
} from './types/changes';

type TypeFilter = 'all' | 'insertion' | 'deletion' | 'replacement' | 'moves' | 'formatting' | 'comment';

export default function App() {
  const [doc, setDoc] = useState<ParsedDocument | null>(null);
  const [isLoading, setIsLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const [activeView, setActiveView] = useState<WorkspaceView>('log');
  const [groupRep, setGroupRep] = useState(true);
  const [searchQuery, setSearchQuery] = useState('');
  const [authorFilter, setAuthorFilter] = useState<string>('all');
  const [typeFilter, setTypeFilter] = useState<TypeFilter>('all');
  const [sortMode, setSortMode] = useState<SortMode>('document');
  const [contextLength, setContextLength] = useState<ContextLength>('medium');

  const [selectedChangeId, setSelectedChangeId] = useState<string | null>(null);
  const [exportOpen, setExportOpen] = useState(false);

  const headerFileInputRef = useRef<HTMLInputElement>(null);

  const loadBuffer = async (buffer: ArrayBuffer, fileName: string, isSample = false) => {
    setIsLoading(true);
    setError(null);
    try {
      const parsed = await parseDocxArrayBuffer(buffer, fileName, isSample);
      setDoc(parsed);
      setActiveView('log');
      setSearchQuery('');
      setAuthorFilter('all');
      setTypeFilter('all');
      setSortMode('document');
      setSelectedChangeId(null);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Unable to read this Word document.');
    } finally {
      setIsLoading(false);
    }
  };

  const handleFileSelected = async (file: File) => {
    const isDocx =
      file.name.toLowerCase().endsWith('.docx') ||
      file.type === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    if (!isDocx) {
      setError(
        'Please upload a Microsoft Word .docx file. Legacy .doc files can be saved as .docx in Word before uploading.'
      );
      return;
    }
    const buffer = await file.arrayBuffer();
    await loadBuffer(buffer, file.name, false);
  };

  const handleLoadSample = async () => {
    setIsLoading(true);
    setError(null);
    try {
      const { buffer, fileName } = await generateSampleDocxBuffer();
      await loadBuffer(buffer, fileName, true);
    } catch {
      setError('Could not generate the sample document.');
      setIsLoading(false);
    }
  };

  // All changes according to grouping setting
  const displayChanges = useMemo<TrackedChange[]>(() => {
    if (!doc) return [];
    return groupRep ? groupReplacements(doc.rawChanges) : doc.rawChanges;
  }, [doc, groupRep]);

  // Summary counts computed from displayChanges (before search/type filtering)
  const counts = useMemo(() => {
    const c = {
      total: displayChanges.length,
      insertion: 0,
      deletion: 0,
      replacement: 0,
      moves: 0,
      formatting: 0,
      comment: 0,
    };
    for (const ch of displayChanges) {
      if (ch.type === 'insertion') c.insertion += 1;
      else if (ch.type === 'deletion') c.deletion += 1;
      else if (ch.type === 'replacement') c.replacement += 1;
      else if (ch.type === 'moveFrom' || ch.type === 'moveTo') c.moves += 1;
      else if (ch.type === 'formatting') c.formatting += 1;
      else if (ch.type === 'comment') c.comment += 1;
    }
    return c;
  }, [displayChanges]);

  // Filtered and sorted changes
  const filteredChanges = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const list = displayChanges.filter((ch) => {
      if (authorFilter !== 'all' && ch.author !== authorFilter) return false;
      if (typeFilter === 'moves') {
        if (ch.type !== 'moveFrom' && ch.type !== 'moveTo') return false;
      } else if (typeFilter !== 'all' && ch.type !== (typeFilter as ChangeType)) {
        return false;
      }
      if (!q) return true;
      return (
        ch.author.toLowerCase().includes(q) ||
        ch.insertedText.toLowerCase().includes(q) ||
        ch.deletedText.toLowerCase().includes(q) ||
        ch.beforeContextFull.toLowerCase().includes(q) ||
        ch.afterContextFull.toLowerCase().includes(q) ||
        ch.sectionHeading.toLowerCase().includes(q) ||
        ch.locationLabel.toLowerCase().includes(q) ||
        (ch.commentText || '').toLowerCase().includes(q) ||
        (ch.formattingDetails || []).join(' ').toLowerCase().includes(q)
      );
    });

    const sorted = [...list];
    if (sortMode === 'newest') {
      sorted.sort((a, b) => (b.timestampMs ?? -1) - (a.timestampMs ?? -1));
    } else if (sortMode === 'oldest') {
      sorted.sort(
        (a, b) =>
          (a.timestampMs ?? Number.MAX_SAFE_INTEGER) -
          (b.timestampMs ?? Number.MAX_SAFE_INTEGER)
      );
    } else if (sortMode === 'author') {
      sorted.sort((a, b) => a.author.localeCompare(b.author) || a.orderIndex - b.orderIndex);
    } else if (sortMode === 'type') {
      sorted.sort((a, b) => a.type.localeCompare(b.type) || a.orderIndex - b.orderIndex);
    } else {
      sorted.sort((a, b) => a.orderIndex - b.orderIndex);
    }
    return sorted;
  }, [displayChanges, authorFilter, typeFilter, searchQuery, sortMode]);

  const drawerList = activeView === 'preview' ? displayChanges : filteredChanges;

  const selectedIndex = useMemo(() => {
    if (!selectedChangeId) return -1;
    return drawerList.findIndex((c) => c.id === selectedChangeId);
  }, [selectedChangeId, drawerList]);

  const selectedChange = selectedIndex >= 0 ? drawerList[selectedIndex] : null;

  const hasActiveFilters =
    authorFilter !== 'all' || typeFilter !== 'all' || searchQuery.trim().length > 0;

  const summaryItems: Array<{ label: string; value: number; filter: TypeFilter; accent: string }> = [
    { label: 'Total Changes', value: counts.total, filter: 'all', accent: 'text-[#101828]' },
    { label: 'Insertions', value: counts.insertion, filter: 'insertion', accent: 'text-[#067647]' },
    { label: 'Deletions', value: counts.deletion, filter: 'deletion', accent: 'text-[#B42318]' },
    { label: 'Replacements', value: counts.replacement, filter: 'replacement', accent: 'text-[#101828]' },
    { label: 'Moves', value: counts.moves, filter: 'moves', accent: 'text-[#175CD3]' },
    { label: 'Formatting', value: counts.formatting, filter: 'formatting', accent: 'text-[#B54708]' },
    { label: 'Comments', value: counts.comment, filter: 'comment', accent: 'text-[#344054]' },
  ];

  const typeTabs: Array<{ id: TypeFilter; label: string; count: number }> = [
    { id: 'all', label: 'All', count: counts.total },
    { id: 'replacement', label: 'Replaced', count: counts.replacement },
    { id: 'insertion', label: 'Inserted', count: counts.insertion },
    { id: 'deletion', label: 'Deleted', count: counts.deletion },
    { id: 'moves', label: 'Moved', count: counts.moves },
    { id: 'formatting', label: 'Format', count: counts.formatting },
    { id: 'comment', label: 'Comments', count: counts.comment },
  ];

  return (
    <div className="min-h-screen bg-[#F8F9FA] text-[#101828] flex flex-col">
      {/* Hidden input for header upload action */}
      <input
        ref={headerFileInputRef}
        type="file"
        accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        className="hidden"
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) handleFileSelected(file);
          e.target.value = '';
        }}
      />

      {/* Top Bar — 3 zones separated by gap-8 */}
      <header className="sticky top-0 z-30 bg-white border-b border-[#E4E7EC] no-print">
        <div className="max-w-[1380px] mx-auto px-6 h-14 flex items-center justify-between gap-8">
          <button
            type="button"
            onClick={() => {
              setDoc(null);
              setError(null);
              setSelectedChangeId(null);
            }}
            className="font-display text-lg font-semibold tracking-[-0.015em] text-[#101828] whitespace-nowrap shrink-0 cursor-pointer"
          >
            Redline Ledger
          </button>

          <nav className="hidden md:flex items-center gap-6 text-sm font-medium">
            {doc ? (
              <>
                {(
                  [
                    { id: 'log', label: 'Change Log' },
                    { id: 'authors', label: 'By Author' },
                    { id: 'preview', label: 'Document Preview' },
                  ] as const
                ).map((item) => {
                  const active = activeView === item.id;
                  return (
                    <button
                      key={item.id}
                      type="button"
                      onClick={() => setActiveView(item.id)}
                      className={`py-1 whitespace-nowrap shrink-0 border-b-2 transition-colors cursor-pointer ${
                        active
                          ? 'border-[#1D2939] text-[#101828]'
                          : 'border-transparent text-[#475467] hover:text-[#101828]'
                      }`}
                    >
                      {item.label}
                    </button>
                  );
                })}
              </>
            ) : null}
          </nav>

          <div className="shrink-0">
            {doc ? (
              <button
                type="button"
                onClick={() => setExportOpen(true)}
                className="inline-flex items-center gap-2 px-4 py-2 text-xs font-medium text-white bg-[#1D2939] rounded-md hover:bg-[#344054] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Download className="w-3.5 h-3.5" />
                Export Report
              </button>
            ) : (
              <button
                type="button"
                onClick={() => headerFileInputRef.current?.click()}
                className="inline-flex items-center gap-2 px-4 py-2 text-xs font-medium text-white bg-[#1D2939] rounded-md hover:bg-[#344054] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Upload className="w-3.5 h-3.5" />
                Upload .docx
              </button>
            )}
          </div>
        </div>
      </header>

      {/* Main Content */}
      <div className="flex-1">
        {!doc ? (
          <UploadScreen
            onFileSelected={handleFileSelected}
            onLoadSample={handleLoadSample}
            isLoading={isLoading}
            error={error}
          />
        ) : (
          <main className="max-w-[1380px] mx-auto px-6 py-7 space-y-6 print-full">
            {/* Document Metadata Header */}
            <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4">
              <div className="min-w-0">
                <h1 className="font-display text-2xl sm:text-[28px] leading-tight text-[#101828] truncate">
                  {doc.metadata.title || doc.metadata.fileName}
                </h1>
                <div className="mt-1.5 flex flex-wrap items-center gap-x-2 gap-y-1 text-xs text-[#475467]">
                  <span className="font-mono text-[#344054]">{doc.metadata.fileName}</span>
                  <span aria-hidden="true">·</span>
                  <span className="tabular-nums">
                    {doc.authors.length} reviewer{doc.authors.length === 1 ? '' : 's'}
                  </span>
                  <span aria-hidden="true">·</span>
                  <span className="tabular-nums">
                    {counts.total} change{counts.total === 1 ? '' : 's'}
                  </span>
                  {doc.earliestDate && (
                    <>
                      <span aria-hidden="true">·</span>
                      <span className="font-mono tabular-nums">
                        {formatShortDate(doc.earliestDate)}
                        {doc.latestDate && doc.latestDate !== doc.earliestDate
                          ? ` – ${formatShortDate(doc.latestDate)}`
                          : ''}
                      </span>
                    </>
                  )}
                  <span aria-hidden="true">·</span>
                  <span>Scanned: {doc.metadata.partsScanned.join(', ')}</span>
                  {doc.metadata.isSample && (
                    <>
                      <span aria-hidden="true">·</span>
                      <span className="text-[#2E5AAC] font-medium">Sample document</span>
                    </>
                  )}
                </div>
              </div>

              <div className="flex items-center gap-3 shrink-0 no-print">
                <button
                  type="button"
                  onClick={() => headerFileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-[#344054] bg-white border border-[#D0D5DD] rounded-md hover:bg-[#F2F4F7] transition-colors whitespace-nowrap cursor-pointer"
                >
                  <Upload className="w-3.5 h-3.5" />
                  Open another file
                </button>
              </div>
            </div>

            {error && (
              <div
                role="alert"
                className="rounded-md border border-[#FECDCA] bg-[#FEF3F2] px-4 py-3 text-sm text-[#B42318]"
              >
                {error}
              </div>
            )}

            {/* Mobile view switcher */}
            <div className="md:hidden flex items-center gap-1 p-1 bg-[#F2F4F7] rounded-lg no-print">
              {(
                [
                  { id: 'log', label: 'Change Log' },
                  { id: 'authors', label: 'By Author' },
                  { id: 'preview', label: 'Preview' },
                ] as const
              ).map((item) => (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => setActiveView(item.id)}
                  className={`flex-1 py-1.5 text-xs font-medium rounded-md transition-colors cursor-pointer whitespace-nowrap ${
                    activeView === item.id
                      ? 'bg-white text-[#101828]'
                      : 'text-[#475467]'
                  }`}
                >
                  {item.label}
                </button>
              ))}
            </div>

            {/* Flat Hairline-Divided Summary Row */}
            <section className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-7 border border-[#E4E7EC] rounded-lg bg-white overflow-hidden divide-y sm:divide-y-0 sm:divide-x divide-[#E4E7EC]">
              {summaryItems.map((item) => {
                const isSelected = typeFilter === item.filter && activeView === 'log';
                return (
                  <button
                    key={item.label}
                    type="button"
                    onClick={() => {
                      setTypeFilter(item.filter);
                      setActiveView('log');
                    }}
                    className={`px-4 py-3.5 text-left transition-colors cursor-pointer ${
                      isSelected ? 'bg-[#F2F4F7]' : 'bg-white hover:bg-[#F9FAFB]'
                    }`}
                  >
                    <div className="text-[11px] font-medium text-[#667085] whitespace-nowrap">
                      {item.label}
                    </div>
                    <div className={`font-mono text-2xl font-medium tabular-nums mt-1 ${item.accent}`}>
                      {item.value}
                    </div>
                  </button>
                );
              })}
            </section>

            {/* Empty tracked changes notice */}
            {doc.rawChanges.length === 0 ? (
              <div className="border border-[#E4E7EC] rounded-lg bg-white px-6 py-16 text-center max-w-2xl mx-auto">
                <h2 className="font-display text-xl text-[#101828] mb-2">
                  No tracked changes found in this document
                </h2>
                <p className="text-sm text-[#475467] leading-relaxed mb-6">
                  This .docx file parsed cleanly ({doc.metadata.totalParagraphs} paragraphs), but
                  contains no insertions, deletions, moves, formatting revisions, or comments. Make
                  sure edits were saved with Track Changes enabled before exporting.
                </p>
                <div className="flex flex-wrap items-center justify-center gap-3">
                  <button
                    type="button"
                    onClick={() => headerFileInputRef.current?.click()}
                    className="px-4 py-2 text-sm font-medium text-white bg-[#1D2939] rounded-md hover:bg-[#344054] cursor-pointer"
                  >
                    Upload a different .docx
                  </button>
                  <button
                    type="button"
                    onClick={handleLoadSample}
                    className="px-4 py-2 text-sm font-medium text-[#344054] bg-white border border-[#D0D5DD] rounded-md hover:bg-[#F2F4F7] cursor-pointer"
                  >
                    Try sample contract
                  </button>
                </div>
              </div>
            ) : (
              <>
                {/* Filter & Controls Toolbar */}
                {activeView !== 'preview' && (
                  <section className="space-y-3 no-print">
                    <div className="flex flex-wrap items-center gap-3">
                      {/* Search */}
                      <div className="relative flex-1 min-w-[220px] max-w-md">
                        <Search className="w-4 h-4 text-[#667085] absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                        <input
                          type="text"
                          value={searchQuery}
                          onChange={(e) => setSearchQuery(e.target.value)}
                          placeholder="Search edits, context, section, or author…"
                          className="w-full pl-9 pr-8 py-2 text-sm text-[#101828] bg-white border border-[#D0D5DD] rounded-md focus:outline-none focus:border-[#2E5AAC]"
                        />
                        {searchQuery && (
                          <button
                            type="button"
                            onClick={() => setSearchQuery('')}
                            aria-label="Clear search"
                            className="absolute right-2.5 top-1/2 -translate-y-1/2 text-[#667085] hover:text-[#101828] cursor-pointer"
                          >
                            <X className="w-3.5 h-3.5" />
                          </button>
                        )}
                      </div>

                      {/* Author Filter */}
                      <select
                        aria-label="Filter by author"
                        value={authorFilter}
                        onChange={(e) => setAuthorFilter(e.target.value)}
                        className="px-3 py-2 text-sm text-[#101828] bg-white border border-[#D0D5DD] rounded-md focus:outline-none focus:border-[#2E5AAC]"
                      >
                        <option value="all">All authors ({doc.authors.length})</option>
                        {doc.authors.map((a) => (
                          <option key={a} value={a}>
                            {a}
                          </option>
                        ))}
                      </select>

                      {/* Sort Mode */}
                      {activeView === 'log' && (
                        <select
                          aria-label="Sort changes"
                          value={sortMode}
                          onChange={(e) => setSortMode(e.target.value as SortMode)}
                          className="px-3 py-2 text-sm text-[#101828] bg-white border border-[#D0D5DD] rounded-md focus:outline-none focus:border-[#2E5AAC]"
                        >
                          <option value="document">Order: Document order</option>
                          <option value="newest">Order: Newest first</option>
                          <option value="oldest">Order: Oldest first</option>
                          <option value="author">Order: By author</option>
                          <option value="type">Order: By change type</option>
                        </select>
                      )}

                      {/* Context Length */}
                      <select
                        aria-label="Context length"
                        value={contextLength}
                        onChange={(e) => setContextLength(e.target.value as ContextLength)}
                        className="px-3 py-2 text-sm text-[#101828] bg-white border border-[#D0D5DD] rounded-md focus:outline-none focus:border-[#2E5AAC]"
                      >
                        <option value="short">Context: Short</option>
                        <option value="medium">Context: Medium</option>
                        <option value="full">Context: Full paragraph</option>
                      </select>

                      {/* Group Replacements Toggle */}
                      <label className="inline-flex items-center gap-2 text-[13px] text-[#344054] cursor-pointer select-none ml-auto whitespace-nowrap">
                        <input
                          type="checkbox"
                          checked={groupRep}
                          onChange={(e) => {
                            setGroupRep(e.target.checked);
                            setSelectedChangeId(null);
                          }}
                          className="rounded border-[#D0D5DD] accent-[#1D2939]"
                        />
                        Group adjacent del + ins as replacements
                      </label>
                    </div>

                    {/* Segmented Type Filter Bar */}
                    <div className="flex flex-wrap items-center justify-between gap-3">
                      <div className="inline-flex flex-wrap items-center gap-1 p-1 bg-[#F2F4F7] rounded-lg">
                        {typeTabs
                          .filter((t) => t.id === 'all' || t.count > 0 || typeFilter === t.id)
                          .map((tab) => {
                            const active = typeFilter === tab.id;
                            return (
                              <button
                                key={tab.id}
                                type="button"
                                onClick={() => setTypeFilter(tab.id)}
                                className={`px-3 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                                  active
                                    ? 'bg-white text-[#101828]'
                                    : 'text-[#475467] hover:text-[#101828]'
                                }`}
                              >
                                {tab.label}
                                <span className="ml-1.5 font-mono text-[11px] text-[#667085] tabular-nums">
                                  {tab.count}
                                </span>
                              </button>
                            );
                          })}
                      </div>

                      <div className="flex items-center gap-3 text-xs text-[#667085] tabular-nums">
                        <span>
                          Showing {filteredChanges.length} of {displayChanges.length}
                        </span>
                        {hasActiveFilters && (
                          <button
                            type="button"
                            onClick={() => {
                              setSearchQuery('');
                              setAuthorFilter('all');
                              setTypeFilter('all');
                            }}
                            className="font-medium text-[#2E5AAC] hover:underline cursor-pointer"
                          >
                            Reset filters
                          </button>
                        )}
                      </div>
                    </div>
                  </section>
                )}

                {/* Active Workspace View */}
                {activeView === 'log' && (
                  <section className="border border-[#E4E7EC] rounded-lg bg-white overflow-hidden">
                    {filteredChanges.length === 0 ? (
                      <div className="px-6 py-14 text-center">
                        <p className="text-sm text-[#475467] mb-3">
                          No tracked changes match your current search or filters.
                        </p>
                        <button
                          type="button"
                          onClick={() => {
                            setSearchQuery('');
                            setAuthorFilter('all');
                            setTypeFilter('all');
                          }}
                          className="text-sm font-medium text-[#2E5AAC] hover:underline cursor-pointer"
                        >
                          Reset all filters
                        </button>
                      </div>
                    ) : (
                      <div className="overflow-x-auto">
                        <table className="w-full text-left border-collapse min-w-[900px]">
                          <thead>
                            <tr className="bg-[#F2F4F7] border-b border-[#E4E7EC] text-xs font-semibold text-[#344054]">
                              <th className="py-2.5 px-4 w-12 text-center">#</th>
                              <th className="py-2.5 px-4 w-48">Location & Section</th>
                              <th className="py-2.5 px-4 w-24">Type</th>
                              <th className="py-2.5 px-4 w-44">Author & Timestamp</th>
                              <th className="py-2.5 px-4 w-64">Exact Change</th>
                              <th className="py-2.5 px-4">Surrounding Context</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-[#E4E7EC]">
                            {filteredChanges.map((ch, idx) => {
                              const isSelected = ch.id === selectedChangeId;
                              return (
                                <tr
                                  key={ch.id}
                                  onClick={() => setSelectedChangeId(ch.id)}
                                  className={`cursor-pointer transition-colors align-top ${
                                    isSelected ? 'bg-[#EFF8FF]' : 'hover:bg-[#F9FAFB]'
                                  }`}
                                >
                                  <td className="py-3.5 px-4 text-center font-mono text-xs text-[#667085] tabular-nums">
                                    {idx + 1}
                                  </td>
                                  <td className="py-3.5 px-4">
                                    <div className="text-[13px] font-medium text-[#101828] leading-snug">
                                      {ch.sectionHeading}
                                    </div>
                                    <div className="text-[11px] font-mono text-[#667085] mt-1 tabular-nums">
                                      {[
                                        ch.partLabel,
                                        ch.tableContext,
                                        ch.paragraphNumber ? `¶${ch.paragraphNumber}` : '',
                                      ]
                                        .filter(Boolean)
                                        .join(' · ')}
                                    </div>
                                  </td>
                                  <td className="py-3.5 px-4">
                                    <ChangeTypeText type={ch.type} />
                                  </td>
                                  <td className="py-3.5 px-4">
                                    <div className="text-[13px] font-semibold text-[#101828]">
                                      {ch.author}
                                    </div>
                                    <div className="text-[11px] font-mono text-[#667085] mt-1 tabular-nums">
                                      {formatDateTime(ch.date)}
                                    </div>
                                  </td>
                                  <td className="py-3.5 px-4">
                                    <ExactChangeView change={ch} compact />
                                  </td>
                                  <td className="py-3.5 px-4">
                                    <ContextSnippetView change={ch} contextLength={contextLength} />
                                  </td>
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>
                      </div>
                    )}
                  </section>
                )}

                {activeView === 'authors' && (
                  <ByAuthorView
                    changes={filteredChanges}
                    contextLength={contextLength}
                    onSelectChange={(ch) => setSelectedChangeId(ch.id)}
                    onFilterToAuthor={(author) => {
                      setAuthorFilter(author);
                      setActiveView('log');
                    }}
                  />
                )}

                {activeView === 'preview' && (
                  <DocumentPreviewView
                    paragraphs={doc.paragraphs}
                    rawChanges={doc.rawChanges}
                    displayChanges={displayChanges}
                    onSelectChange={(ch) => setSelectedChangeId(ch.id)}
                  />
                )}
              </>
            )}
          </main>
        )}
      </div>

      {/* Subtle Footer */}
      <footer className="border-t border-[#E4E7EC] bg-white no-print mt-12">
        <div className="max-w-[1380px] mx-auto px-6 py-4 flex flex-wrap items-center justify-between gap-2 text-xs text-[#667085]">
          <span>Redline Ledger — Exact Word tracked changes auditing</span>
          <span>Local browser processing · No document uploads</span>
        </div>
      </footer>

      {/* Detail Inspector Drawer */}
      <ChangeDetailDrawer
        change={selectedChange}
        index={selectedIndex}
        total={drawerList.length}
        onClose={() => setSelectedChangeId(null)}
        onPrev={() => {
          if (selectedIndex > 0) setSelectedChangeId(drawerList[selectedIndex - 1].id);
        }}
        onNext={() => {
          if (selectedIndex >= 0 && selectedIndex < drawerList.length - 1) {
            setSelectedChangeId(drawerList[selectedIndex + 1].id);
          }
        }}
      />

      {/* Export Dialog */}
      {doc && (
        <ExportModal
          open={exportOpen}
          onClose={() => setExportOpen(false)}
          metadata={doc.metadata}
          allChanges={displayChanges}
          filteredChanges={filteredChanges}
          defaultContextLength={contextLength}
        />
      )}
    </div>
  );
}
