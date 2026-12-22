import React, { useEffect, useRef, useState } from 'react';
import { PDFDocument, degrees, StandardFonts, rgb } from 'pdf-lib';
import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  Upload,
  ChevronLeft,
  ChevronRight,
  ZoomIn,
  ZoomOut,
  RotateCw,
  Download,
  Merge,
  Scissors,
  Search,
  Printer,
  FileText,
} from 'lucide-react';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorkerUrl;

interface IdrisiPdfProps {
  onContextChange: (summary: string) => void;
  onToast: (msg: string) => void;
  initialFile?: File | null;
}

export const IdrisiPdf: React.FC<IdrisiPdfProps> = ({ onContextChange, onToast, initialFile }) => {
  const [pdfBytes, setPdfBytes] = useState<Uint8Array | null>(null);
  const [fileName, setFileName] = useState<string>('No PDF Loaded');
  const [numPages, setNumPages] = useState(0);
  const [pageNum, setPageNum] = useState(1);
  const [zoom, setZoom] = useState(1.2);
  const [rotation, setRotation] = useState(0);
  const [searchQuery, setSearchQuery] = useState('');
  const [searchMatches, setSearchMatches] = useState<number[]>([]);
  const [extractRange, setExtractRange] = useState('1-1');
  const [extractedText, setExtractedText] = useState('');
  const [quickPdfTitle, setQuickPdfTitle] = useState('IDRISI Executive Report');
  const [quickPdfBody, setQuickPdfBody] = useState(
    'This PDF was generated locally inside IDRISI PDF.\n\nUse the toolbar above to open existing PDF files, navigate pages, search text, rotate pages, merge multiple PDFs, or split and extract page ranges.'
  );

  const canvasRef = useRef<HTMLCanvasElement>(null);
  const openRef = useRef<HTMLInputElement>(null);
  const mergeRef = useRef<HTMLInputElement>(null);
  const pdfDocRef = useRef<pdfjsLib.PDFDocumentProxy | null>(null);

  const loadPdfBuffer = async (bytes: Uint8Array, name: string) => {
    try {
      const loadingTask = pdfjsLib.getDocument({ data: bytes.slice(0) });
      const proxy = await loadingTask.promise;
      pdfDocRef.current = proxy;
      setPdfBytes(bytes);
      setFileName(name);
      setNumPages(proxy.numPages);
      setPageNum(1);
      setRotation(0);
      setExtractRange(`1-${Math.min(1, proxy.numPages)}`);
      setSearchMatches([]);

      // Extract text for search and AI context
      const pageTexts: string[] = [];
      const limit = Math.min(proxy.numPages, 12);
      for (let i = 1; i <= limit; i++) {
        const p = await proxy.getPage(i);
        const tc = await p.getTextContent();
        pageTexts.push(tc.items.map((it) => ('str' in it ? it.str : '')).join(' '));
      }
      const joined = pageTexts.join('\n\n');
      setExtractedText(joined);
      onContextChange(`PDF File: ${name} (${proxy.numPages} pages)\n\n${joined.slice(0, 12000)}`);
      onToast(`Opened ${name} (${proxy.numPages} pages)`);
    } catch {
      onToast('Could not open PDF file. Ensure it is a valid, unencrypted PDF.');
    }
  };

  useEffect(() => {
    if (initialFile) {
      initialFile.arrayBuffer().then((buf) => loadPdfBuffer(new Uint8Array(buf), initialFile.name));
    }
  }, [initialFile]);

  // Render active page to canvas
  useEffect(() => {
    const render = async () => {
      const proxy = pdfDocRef.current;
      const canvas = canvasRef.current;
      if (!proxy || !canvas || pageNum < 1 || pageNum > proxy.numPages) return;
      const page = await proxy.getPage(pageNum);
      const viewport = page.getViewport({ scale: zoom, rotation });
      const ctx = canvas.getContext('2d');
      if (!ctx) return;
      canvas.height = viewport.height;
      canvas.width = viewport.width;
      await page.render({ canvasContext: ctx, viewport, canvas }).promise;
    };
    render().catch(() => undefined);
  }, [pdfBytes, pageNum, zoom, rotation, numPages]);

  const handleOpenFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const f = e.target.files?.[0];
    if (!f) return;
    const buf = new Uint8Array(await f.arrayBuffer());
    await loadPdfBuffer(buf, f.name);
    e.target.value = '';
  };

  const handleCreateSamplePdf = async () => {
    const pdfDoc = await PDFDocument.create();
    const page = pdfDoc.addPage([595, 842]);
    const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
    const font = await pdfDoc.embedFont(StandardFonts.Helvetica);

    page.drawRectangle({ x: 0, y: 742, width: 595, height: 100, color: rgb(0.043, 0.086, 0.172) });
    page.drawText(quickPdfTitle || 'IDRISI PDF Document', { x: 48, y: 785, size: 22, font: fontBold, color: rgb(0.83, 0.686, 0.216) });
    page.drawText('IDRISI PACKAGE — Generated Locally', { x: 48, y: 760, size: 10, font, color: rgb(0.85, 0.88, 0.94) });

    const lines = quickPdfBody.split('\n');
    let y = 695;
    lines.forEach((rawLine) => {
      const wrapped = rawLine.match(/.{1,82}(\s|$)/g) || [''];
      wrapped.forEach((segment) => {
        if (y > 60) {
          page.drawText(segment.trim(), { x: 48, y, size: 11.5, font, color: rgb(0.12, 0.16, 0.23) });
          y -= 18;
        }
      });
    });

    const bytes = await pdfDoc.save();
    await loadPdfBuffer(bytes, `${quickPdfTitle.replace(/\s+/g, '_')}.pdf`);
  };

  const handleMergeFiles = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;
    try {
      const merged = await PDFDocument.create();
      if (pdfBytes) {
        const current = await PDFDocument.load(pdfBytes);
        const copied = await merged.copyPages(current, current.getPageIndices());
        copied.forEach((p) => merged.addPage(p));
      }
      for (const f of files) {
        const doc = await PDFDocument.load(new Uint8Array(await f.arrayBuffer()));
        const copied = await merged.copyPages(doc, doc.getPageIndices());
        copied.forEach((p) => merged.addPage(p));
      }
      const out = await merged.save();
      await loadPdfBuffer(out, `Merged_${fileName.replace(/\.pdf$/i, '') || 'Document'}.pdf`);
      onToast(`Merged ${files.length} file(s) into active PDF.`);
    } catch {
      onToast('Merge failed. Make sure all selected files are valid PDFs.');
    }
    e.target.value = '';
  };

  const handleExtractRange = async () => {
    if (!pdfBytes) return;
    try {
      const src = await PDFDocument.load(pdfBytes);
      const outDoc = await PDFDocument.create();
      const parts = extractRange.split(',').map((s) => s.trim());
      const indices: number[] = [];
      parts.forEach((part) => {
        if (part.includes('-')) {
          const [a, b] = part.split('-').map((n) => parseInt(n, 10));
          if (a && b) {
            for (let i = Math.max(1, a); i <= Math.min(src.getPageCount(), b); i++) indices.push(i - 1);
          }
        } else {
          const single = parseInt(part, 10);
          if (single >= 1 && single <= src.getPageCount()) indices.push(single - 1);
        }
      });
      if (!indices.length) {
        onToast('Enter a valid page range (e.g. 1-2 or 1,3).');
        return;
      }
      const copied = await outDoc.copyPages(src, indices);
      copied.forEach((p) => outDoc.addPage(p));
      const outBytes = await outDoc.save();
      downloadBytes(outBytes, `Extracted_${extractRange.replace(/,/g, '_')}_${fileName}`);
      onToast(`Extracted ${indices.length} page(s).`);
    } catch {
      onToast('Page extraction failed.');
    }
  };

  const handleDownloadRotated = async () => {
    if (!pdfBytes) return;
    const doc = await PDFDocument.load(pdfBytes);
    if (rotation !== 0) {
      doc.getPages().forEach((p) => p.setRotation(degrees((p.getRotation().angle + rotation) % 360)));
    }
    const bytes = await doc.save();
    downloadBytes(bytes, fileName.endsWith('.pdf') ? fileName : `${fileName}.pdf`);
    onToast('Downloaded PDF.');
  };

  const downloadBytes = (bytes: Uint8Array, name: string) => {
    const ab = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
    const blob = new Blob([ab], { type: 'application/pdf' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = name;
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleSearch = async () => {
    const proxy = pdfDocRef.current;
    const q = searchQuery.trim().toLowerCase();
    if (!proxy || !q) return;
    const matches: number[] = [];
    for (let i = 1; i <= proxy.numPages; i++) {
      const p = await proxy.getPage(i);
      const tc = await p.getTextContent();
      const str = tc.items.map((it) => ('str' in it ? it.str : '')).join(' ').toLowerCase();
      if (str.includes(q)) matches.push(i);
    }
    setSearchMatches(matches);
    if (matches.length) {
      setPageNum(matches[0]);
      onToast(`Found "${searchQuery}" on page(s): ${matches.join(', ')}`);
    } else {
      onToast(`No matches found for "${searchQuery}".`);
    }
  };

  return (
    <div className="h-full flex flex-col idrisi-surface">
      {/* Toolbar */}
      <div className="no-print min-h-[46px] px-3 py-1.5 border-b idrisi-border idrisi-surface-alt flex flex-wrap items-center gap-1.5 text-xs">
        <button type="button" onClick={() => openRef.current?.click()} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded idrisi-accent-bg font-semibold">
          <Upload className="w-3.5 h-3.5" /> Open PDF
        </button>
        <button type="button" onClick={() => mergeRef.current?.click()} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
          <Merge className="w-3.5 h-3.5" /> Merge PDFs
        </button>
        {pdfBytes && (
          <>
            <div className="flex items-center gap-1 px-2 border-l border-r idrisi-border">
              <button type="button" onClick={() => setPageNum((p) => Math.max(1, p - 1))} disabled={pageNum <= 1} className="p-1 rounded hover:bg-[#D4AF37]/15 disabled:opacity-35"><ChevronLeft className="w-3.5 h-3.5" /></button>
              <span className="tabular-nums font-mono px-1">{pageNum} / {numPages}</span>
              <button type="button" onClick={() => setPageNum((p) => Math.min(numPages, p + 1))} disabled={pageNum >= numPages} className="p-1 rounded hover:bg-[#D4AF37]/15 disabled:opacity-35"><ChevronRight className="w-3.5 h-3.5" /></button>
            </div>
            <button type="button" onClick={() => setZoom((z) => Math.max(0.6, Number((z - 0.15).toFixed(2))))} title="Zoom out" className="p-1.5 rounded border idrisi-border idrisi-surface"><ZoomOut className="w-3.5 h-3.5" /></button>
            <button type="button" onClick={() => setZoom((z) => Math.min(2.4, Number((z + 0.15).toFixed(2))))} title="Zoom in" className="p-1.5 rounded border idrisi-border idrisi-surface"><ZoomIn className="w-3.5 h-3.5" /></button>
            <button type="button" onClick={() => setRotation((r) => (r + 90) % 360)} title="Rotate 90°" className="inline-flex items-center gap-1 px-2 py-1.5 rounded border idrisi-border idrisi-surface"><RotateCw className="w-3.5 h-3.5" /> Rotate</button>
            <div className="flex items-center gap-1 pl-2 border-l idrisi-border">
              <input value={extractRange} onChange={(e) => setExtractRange(e.target.value)} className="w-16 px-1.5 py-1 rounded border idrisi-border idrisi-surface font-mono text-[11px]" placeholder="1-2" />
              <button type="button" onClick={handleExtractRange} className="inline-flex items-center gap-1 px-2 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]"><Scissors className="w-3.5 h-3.5" /> Extract</button>
            </div>
            <button type="button" onClick={handleDownloadRotated} className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]"><Download className="w-3.5 h-3.5" /> Export</button>
            <button type="button" onClick={() => window.print()} className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface"><Printer className="w-3.5 h-3.5" /> Print</button>
            <div className="ml-auto flex items-center gap-1">
              <input
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                onKeyDown={(e) => e.key === 'Enter' && handleSearch()}
                placeholder="Search PDF text..."
                className="w-36 px-2 py-1 rounded border idrisi-border idrisi-surface text-xs"
              />
              <button type="button" onClick={handleSearch} className="p-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]"><Search className="w-3.5 h-3.5" /></button>
            </div>
          </>
        )}
      </div>

      <input ref={openRef} type="file" accept=".pdf" className="hidden" onChange={handleOpenFile} />
      <input ref={mergeRef} type="file" accept=".pdf" multiple className="hidden" onChange={handleMergeFiles} />

      {/* Viewport */}
      <div className="flex-1 overflow-auto flex flex-col items-center p-6 bg-[#070f1d]/40">
        {!pdfBytes ? (
          <div className="w-full max-w-lg idrisi-surface border idrisi-border rounded-md p-6 space-y-4 my-auto">
            <div className="flex items-center gap-3">
              <FileText className="w-8 h-8 idrisi-accent-text" />
              <div>
                <h2 className="text-base font-semibold font-display">IDRISI PDF Studio</h2>
                <p className="text-xs idrisi-muted">Open a PDF to read, search, rotate, merge, or split pages—or create one below.</p>
              </div>
            </div>
            <div className="space-y-2">
              <input value={quickPdfTitle} onChange={(e) => setQuickPdfTitle(e.target.value)} className="w-full px-3 py-2 text-xs rounded border idrisi-border idrisi-surface-alt" placeholder="PDF Document Title" />
              <textarea value={quickPdfBody} onChange={(e) => setQuickPdfBody(e.target.value)} rows={5} className="w-full px-3 py-2 text-xs rounded border idrisi-border idrisi-surface-alt" />
            </div>
            <div className="flex gap-2.5">
              <button type="button" onClick={() => openRef.current?.click()} className="flex-1 px-4 py-2 rounded text-xs font-semibold idrisi-accent-bg">Open PDF File</button>
              <button type="button" onClick={handleCreateSamplePdf} className="flex-1 px-4 py-2 rounded text-xs font-medium border idrisi-border idrisi-surface-alt hover:border-[#D4AF37]">Create PDF Now</button>
            </div>
          </div>
        ) : (
          <div className="space-y-2 flex flex-col items-center">
            {searchMatches.length > 0 && (
              <div className="no-print text-xs idrisi-accent-text">
                Matches on page(s): {searchMatches.map((m) => (
                  <button key={m} type="button" onClick={() => setPageNum(m)} className="underline mx-1">{m}</button>
                ))}
              </div>
            )}
            <canvas ref={canvasRef} className="print-only-area shadow-2xl rounded-xs bg-white max-w-full" />
          </div>
        )}
      </div>

      {/* Status Bar */}
      <div className="no-print h-7 px-3 border-t idrisi-border idrisi-surface-alt flex items-center justify-between text-[11px] idrisi-muted tabular-nums">
        <span>{fileName} {extractedText ? `· ${extractedText.length} chars indexed` : ''}</span>
        <span>Zoom: {Math.round(zoom * 100)}% · Rotation: {rotation}°</span>
      </div>
    </div>
  );
};
