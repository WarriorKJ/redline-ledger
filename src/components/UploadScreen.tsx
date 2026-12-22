import { useRef, useState } from 'react';
import { ArrowRight, Download, FileText, ShieldCheck, Upload } from 'lucide-react';
import { generateSampleDocxBuffer } from '../lib/sampleDocx';
import { triggerDownload } from '../lib/reportGenerator';

interface UploadScreenProps {
  onFileSelected: (file: File) => void;
  onLoadSample: () => void;
  isLoading: boolean;
  error: string | null;
}

export function UploadScreen({
  onFileSelected,
  onLoadSample,
  isLoading,
  error,
}: UploadScreenProps) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [isDragging, setIsDragging] = useState(false);

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      onFileSelected(file);
    }
  };

  const handleDownloadSample = async (e: React.MouseEvent) => {
    e.stopPropagation();
    const { buffer, fileName } = await generateSampleDocxBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    triggerDownload(blob, fileName);
  };

  return (
    <main className="max-w-[1160px] mx-auto px-6 py-12 lg:py-16">
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-10 lg:gap-12 items-start">
        {/* Left editorial intro */}
        <div className="lg:col-span-5 space-y-6">
          <p className="text-xs font-medium text-[#475467]">Word Document Change Log Generator</p>
          <h1
            className="font-display text-[clamp(2.2rem,3.6vw,3.15rem)] leading-[1.08] tracking-[-0.02em] text-[#101828]"
            style={{ textWrap: 'balance' }}
          >
            Every tracked change, who made it, and its exact context.
          </h1>
          <p className="text-[15px] leading-[1.65] text-[#475467] max-w-[46ch]">
            Drop in a Microsoft Word (.docx) file with Track Changes turned on. Redline Ledger
            extracts each insertion, deletion, replacement, move, formatting edit, and comment, then
            builds a formatted Word report you can review and share.
          </p>

          <div className="pt-2 flex flex-wrap items-center gap-4">
            <button
              type="button"
              onClick={onLoadSample}
              disabled={isLoading}
              className="inline-flex items-center gap-2 px-4 py-2.5 text-sm font-medium text-[#101828] bg-white border border-[#D0D5DD] rounded-md hover:bg-[#F2F4F7] transition-colors cursor-pointer whitespace-nowrap disabled:opacity-60"
            >
              Try sample contract
              <ArrowRight className="w-4 h-4 text-[#475467]" />
            </button>
            <button
              type="button"
              onClick={handleDownloadSample}
              className="inline-flex items-center gap-1.5 text-[13px] font-medium text-[#2E5AAC] hover:underline cursor-pointer whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              Download sample .docx
            </button>
          </div>

          <div className="pt-6 border-t border-[#E4E7EC] flex items-start gap-2.5 text-[13px] text-[#475467]">
            <ShieldCheck className="w-4 h-4 text-[#067647] shrink-0 mt-0.5" />
            <span>
              Processed entirely inside your browser. Your document never leaves your computer or
              gets uploaded to any server.
            </span>
          </div>
        </div>

        {/* Right dropzone */}
        <div className="lg:col-span-7">
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={handleDrop}
            onClick={() => inputRef.current?.click()}
            role="button"
            tabIndex={0}
            onKeyDown={(e) => {
              if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                inputRef.current?.click();
              }
            }}
            className={`w-full rounded-lg border border-dashed transition-colors cursor-pointer px-8 py-14 flex flex-col items-center text-center focus-visible:outline-2 focus-visible:outline-[#2E5AAC] ${
              isDragging
                ? 'border-[#2E5AAC] bg-[#EFF8FF]'
                : 'border-[#D0D5DD] bg-white hover:border-[#98A2B3] hover:bg-[#FCFCFD]'
            }`}
          >
            <input
              ref={inputRef}
              type="file"
              accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
              className="hidden"
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (file) onFileSelected(file);
                e.target.value = '';
              }}
            />

            <div className="w-12 h-12 rounded-md border border-[#E4E7EC] bg-[#F8F9FA] flex items-center justify-center mb-5">
              {isLoading ? (
                <div className="w-5 h-5 border-2 border-[#D0D5DD] border-t-[#1D2939] rounded-full animate-spin" />
              ) : (
                <Upload className="w-5 h-5 text-[#1D2939]" />
              )}
            </div>

            <h2 className="text-[17px] font-semibold text-[#101828] mb-1.5">
              {isLoading ? 'Reading document revisions…' : 'Drop your Word (.docx) file here'}
            </h2>
            <p className="text-sm text-[#475467] mb-6 max-w-md">
              or click to browse from your computer. Supports body text, tables, headers, footers,
              footnotes, and comments.
            </p>

            <span className="inline-flex items-center gap-2 px-5 py-2.5 text-sm font-medium text-white bg-[#1D2939] rounded-md hover:bg-[#344054] transition-colors whitespace-nowrap">
              <FileText className="w-4 h-4" />
              Choose .docx file
            </span>

            <p className="mt-5 text-xs text-[#667085]">
              Works with Microsoft Word, Google Docs exported as .docx, and LibreOffice Writer files
            </p>
          </div>

          {error && (
            <div
              role="alert"
              className="mt-4 rounded-md border border-[#FECDCA] bg-[#FEF3F2] px-4 py-3 text-sm text-[#B42318]"
            >
              {error}
            </div>
          )}
        </div>
      </div>

      {/* Preview of what the generated report looks like */}
      <section className="mt-16 pt-10 border-t border-[#E4E7EC]">
        <div className="flex flex-col sm:flex-row sm:items-baseline sm:justify-between gap-2 mb-5">
          <h2 className="font-display text-xl text-[#101828]">What your generated report includes</h2>
          <p className="text-xs text-[#667085]">
            Export as formatted Word (.docx) · Spreadsheet (.csv) · Printable HTML
          </p>
        </div>

        <div className="border border-[#E4E7EC] rounded-lg bg-white overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse min-w-[760px]">
              <thead>
                <tr className="bg-[#F2F4F7] border-b border-[#E4E7EC] text-xs font-semibold text-[#344054]">
                  <th className="py-2.5 px-4 w-10 text-center">#</th>
                  <th className="py-2.5 px-4 w-44">Location & Section</th>
                  <th className="py-2.5 px-4 w-24">Type</th>
                  <th className="py-2.5 px-4 w-40">Author & Timestamp</th>
                  <th className="py-2.5 px-4 w-56">Exact Change</th>
                  <th className="py-2.5 px-4">Surrounding Context</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#E4E7EC] text-[13px]">
                <tr>
                  <td className="py-3.5 px-4 text-center font-mono text-xs text-[#667085] tabular-nums">
                    1
                  </td>
                  <td className="py-3.5 px-4">
                    <div className="font-medium text-[#101828]">2. Fees and Payment Terms</div>
                    <div className="text-xs text-[#667085] font-mono mt-0.5">Body · ¶6</div>
                  </td>
                  <td className="py-3.5 px-4 text-xs font-semibold text-[#101828]">Replaced</td>
                  <td className="py-3.5 px-4">
                    <div className="font-medium text-[#101828]">David Okafor</div>
                    <div className="text-xs text-[#667085] font-mono tabular-nums mt-0.5">
                      Oct 8, 2026 · 10:11
                    </div>
                  </td>
                  <td className="py-3.5 px-4 space-y-1">
                    <div>
                      <del className="redline-del">thirty (30) calendar days</del>
                    </div>
                    <div>
                      <span className="text-[#667085] mr-1">→</span>
                      <ins className="redline-ins">forty-five (45) calendar days</ins>
                    </div>
                  </td>
                  <td className="py-3.5 px-4 text-[#475467] leading-relaxed">
                    Undisputed invoices shall be payable within{' '}
                    <del className="redline-del">thirty (30) calendar days</del>
                    <ins className="redline-ins">forty-five (45) calendar days</ins> of receipt.
                  </td>
                </tr>
                <tr className="bg-[#FCFCFD]">
                  <td className="py-3.5 px-4 text-center font-mono text-xs text-[#667085] tabular-nums">
                    2
                  </td>
                  <td className="py-3.5 px-4">
                    <div className="font-medium text-[#101828]">3. Limitation of Liability</div>
                    <div className="text-xs text-[#667085] font-mono mt-0.5">Body · ¶10</div>
                  </td>
                  <td className="py-3.5 px-4 text-xs font-semibold text-[#175CD3]">Moved from</td>
                  <td className="py-3.5 px-4">
                    <div className="font-medium text-[#101828]">Claire Bennett</div>
                    <div className="text-xs text-[#667085] font-mono tabular-nums mt-0.5">
                      Oct 13, 2026 · 09:05
                    </div>
                  </td>
                  <td className="py-3.5 px-4">
                    <span className="redline-move-from">
                      Notice of any claim must be delivered in writing within ninety (90) days.
                    </span>
                  </td>
                  <td className="py-3.5 px-4 text-[#475467] leading-relaxed">
                    …liable for indirect, incidental, or consequential damages.{' '}
                    <span className="redline-move-from">
                      Notice of any claim must be delivered in writing within ninety (90) days.
                    </span>
                  </td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
      </section>
    </main>
  );
}
