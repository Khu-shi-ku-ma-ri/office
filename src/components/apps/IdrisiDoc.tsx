import React, { useEffect, useMemo, useRef, useState } from 'react';
import DOMPurify from 'dompurify';
import mammoth from 'mammoth';
import {
  Document as DocxDocument,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  Header,
  Footer,
  PageNumber,
  AlignmentType,
} from 'docx';
import {
  Bold,
  Italic,
  Underline,
  AlignLeft,
  AlignCenter,
  AlignRight,
  AlignJustify,
  List,
  ListOrdered,
  Table,
  Image as ImageIcon,
  Search,
  Undo2,
  Redo2,
  Printer,
  Download,
  Upload,
  Save,
  Minus,
  SpellCheck,
  PanelLeft,
} from 'lucide-react';
import { DocFile } from '../../types/office';

interface IdrisiDocProps {
  doc: DocFile;
  onUpdate: (doc: DocFile) => void;
  onContextChange: (summary: string) => void;
  onRegisterInsert?: (fn: (text: string) => void) => void;
  onToast: (msg: string) => void;
}

type RibbonTab = 'File' | 'Home' | 'Insert' | 'Layout' | 'Review' | 'View';

export const IdrisiDoc: React.FC<IdrisiDocProps> = ({
  doc,
  onUpdate,
  onContextChange,
  onRegisterInsert,
  onToast,
}) => {
  const [ribbonTab, setRibbonTab] = useState<RibbonTab>('Home');
  const [zoom, setZoom] = useState(100);
  const [showNav, setShowNav] = useState(true);
  const [showRuler, setShowRuler] = useState(true);
  const [spellCheck, setSpellCheck] = useState(true);
  const [showFind, setShowFind] = useState(false);
  const [findText, setFindText] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [fontSize, setFontSize] = useState('3');
  const editorRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const imgInputRef = useRef<HTMLInputElement>(null);
  const lastDocId = useRef<string>('');

  // Load sanitized HTML into editor whenever switching doc
  useEffect(() => {
    if (editorRef.current && lastDocId.current !== doc.id) {
      editorRef.current.innerHTML = DOMPurify.sanitize(doc.html);
      lastDocId.current = doc.id;
    }
  }, [doc.id, doc.html]);

  const syncFromDom = () => {
    if (!editorRef.current) return;
    const clean = DOMPurify.sanitize(editorRef.current.innerHTML);
    onUpdate({ ...doc, html: clean, updatedAt: Date.now() });
  };

  const exec = (command: string, value?: string) => {
    editorRef.current?.focus();
    document.execCommand(command, false, value);
    syncFromDom();
  };

  // Update AI Assistant context
  useEffect(() => {
    const plain = doc.html.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
    onContextChange(`Document: ${doc.title}\n\n${plain.slice(0, 12000)}`);
  }, [doc.title, doc.html, onContextChange]);

  // Allow AI Assistant to insert generated prose into document
  useEffect(() => {
    if (!onRegisterInsert) return;
    onRegisterInsert((text: string) => {
      if (!editorRef.current) return;
      const safeParagraphs = text
        .split('\n')
        .filter((line) => line.trim())
        .map((line) => `<p>${DOMPurify.sanitize(line)}</p>`)
        .join('');
      editorRef.current.innerHTML += safeParagraphs;
      syncFromDom();
      onToast('Inserted AI content into document.');
    });
  }, [onRegisterInsert, doc, onToast]);

  const stats = useMemo(() => {
    const plain = doc.html.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
    const words = plain ? plain.split(' ').length : 0;
    const chars = plain.length;
    const pages = Math.max(1, Math.ceil(words / 360));
    return { words, chars, pages };
  }, [doc.html]);

  const outline = useMemo(() => {
    const matches: { level: number; text: string }[] = [];
    const regex = /<h([1-3])[^>]*>(.*?)<\/h\1>/gi;
    let m;
    while ((m = regex.exec(doc.html)) !== null) {
      matches.push({ level: Number(m[1]), text: m[2].replace(/<[^>]+>/g, '').trim() });
    }
    return matches;
  }, [doc.html]);

  const insertTable = () => {
    const html = `<table><thead><tr><th>Column 1</th><th>Column 2</th><th>Column 3</th></tr></thead><tbody><tr><td>Data 1</td><td>Data 2</td><td>Data 3</td></tr><tr><td>Data 4</td><td>Data 5</td><td>Data 6</td></tr></tbody></table><p><br></p>`;
    exec('insertHTML', html);
  };

  const handleInsertImage = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        exec('insertHTML', `<img src="${reader.result}" alt="${file.name.replace(/"/g, '')}" /><p><br></p>`);
        onToast(`Inserted image ${file.name}`);
      }
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  const handleFindReplace = (replaceAll = false) => {
    if (!findText || !editorRef.current) return;
    const current = editorRef.current.innerHTML;
    const escaped = findText.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(escaped, replaceAll ? 'gi' : 'i');
    if (!regex.test(current)) {
      onToast(`"${findText}" not found.`);
      return;
    }
    const updated = DOMPurify.sanitize(current.replace(regex, replaceText));
    editorRef.current.innerHTML = updated;
    syncFromDom();
    onToast(replaceAll ? `Replaced all occurrences of "${findText}"` : `Replaced "${findText}"`);
  };

  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      let cleanHtml = '';
      if (file.name.toLowerCase().endsWith('.docx')) {
        const buf = await file.arrayBuffer();
        const result = await mammoth.convertToHtml({ arrayBuffer: buf });
        cleanHtml = DOMPurify.sanitize(result.value);
      } else {
        const text = await file.text();
        cleanHtml = text
          .split('\n')
          .map((l) => `<p>${DOMPurify.sanitize(l || '<br>')}</p>`)
          .join('');
      }
      if (editorRef.current) editorRef.current.innerHTML = cleanHtml;
      lastDocId.current = doc.id;
      onUpdate({ ...doc, title: file.name, html: cleanHtml, updatedAt: Date.now() });
      onToast(`Opened ${file.name}`);
    } catch {
      onToast('Could not read file. Supported formats: DOCX, TXT.');
    }
    e.target.value = '';
  };

  const handleExportDocx = async () => {
    try {
      const parser = new DOMParser();
      const parsed = parser.parseFromString(doc.html, 'text/html');
      const children: Paragraph[] = [];

      parsed.body.childNodes.forEach((node) => {
        const tag = node.nodeName.toUpperCase();
        const text = (node.textContent || '').trim();
        if (!text) return;
        if (tag === 'H1') {
          children.push(new Paragraph({ text, heading: HeadingLevel.HEADING_1 }));
        } else if (tag === 'H2') {
          children.push(new Paragraph({ text, heading: HeadingLevel.HEADING_2 }));
        } else if (tag === 'H3') {
          children.push(new Paragraph({ text, heading: HeadingLevel.HEADING_3 }));
        } else if (tag === 'UL' || tag === 'OL') {
          node.childNodes.forEach((li) => {
            const liText = (li.textContent || '').trim();
            if (liText) {
              children.push(
                new Paragraph({
                  text: liText,
                  bullet: { level: 0 },
                })
              );
            }
          });
        } else {
          children.push(new Paragraph({ children: [new TextRun(text)] }));
        }
      });

      if (!children.length) children.push(new Paragraph({ text: '' }));

      const docxFile = new DocxDocument({
        sections: [
          {
            properties: {
              page: {
                size: {
                  orientation: doc.orientation === 'landscape' ? 'landscape' : 'portrait',
                },
              },
            },
            headers: doc.headerText
              ? {
                  default: new Header({
                    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: doc.headerText, size: 18, color: '64748B' })] })],
                  }),
                }
              : undefined,
            footers:
              doc.footerText || doc.showPageNumbers
                ? {
                    default: new Footer({
                      children: [
                        new Paragraph({
                          alignment: AlignmentType.CENTER,
                          children: [
                            new TextRun({ text: `${doc.footerText}${doc.showPageNumbers ? '  —  Page ' : ''}`, size: 18, color: '64748B' }),
                            ...(doc.showPageNumbers ? [new TextRun({ children: [PageNumber.CURRENT], size: 18, color: '64748B' })] : []),
                          ],
                        }),
                      ],
                    }),
                  }
                : undefined,
            children,
          },
        ],
      });

      const blob = await Packer.toBlob(docxFile);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${doc.title.replace(/\.(docx|txt)$/i, '')}.docx`;
      a.click();
      URL.revokeObjectURL(url);
      onToast(`Exported ${doc.title.replace(/\.(docx|txt)$/i, '')}.docx`);
    } catch {
      onToast('DOCX export failed. Please try again.');
    }
  };

  const handleExportTxt = () => {
    const plain = doc.html.replace(/<\/(p|h1|h2|h3|li|tr)>/gi, '\n').replace(/<[^>]+>/g, '');
    const blob = new Blob([plain], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${doc.title.replace(/\.(docx|txt)$/i, '')}.txt`;
    a.click();
    URL.revokeObjectURL(url);
    onToast('Exported TXT file.');
  };

  const pageWidthPx = doc.orientation === 'landscape' ? 1020 : doc.pageSize === 'Letter' ? 816 : 794;
  const paddingClass = doc.margins === 'narrow' ? 'p-8' : doc.margins === 'wide' ? 'p-16' : 'p-12';

  return (
    <div className="h-full flex flex-col idrisi-surface">
      {/* Ribbon Tabs */}
      <div className="no-print h-8 px-3 border-b idrisi-border idrisi-chrome flex items-center gap-1 text-xs">
        {(['File', 'Home', 'Insert', 'Layout', 'Review', 'View'] as RibbonTab[]).map((t) => (
          <button
            key={t}
            type="button"
            onClick={() => setRibbonTab(t)}
            className={`px-3 py-1 rounded-t text-xs font-medium transition-colors whitespace-nowrap ${
              ribbonTab === t
                ? 'idrisi-surface idrisi-accent-text border-t-2 border-[#D4AF37]'
                : 'text-slate-300 hover:text-white'
            }`}
          >
            {t}
          </button>
        ))}
        <input
          type="text"
          value={doc.title}
          onChange={(e) => onUpdate({ ...doc, title: e.target.value, updatedAt: Date.now() })}
          aria-label="Document title"
          className="ml-auto bg-transparent border border-transparent hover:border-white/20 focus:border-[#D4AF37] rounded px-2 py-0.5 text-xs text-slate-200 focus:outline-none w-56 text-right truncate"
        />
      </div>

      {/* Ribbon Toolbar */}
      <div className="no-print min-h-[46px] px-3 py-1.5 border-b idrisi-border idrisi-surface-alt flex flex-wrap items-center gap-1.5 text-xs">
        {ribbonTab === 'File' && (
          <>
            <button type="button" onClick={() => onToast('Document saved locally.')} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded idrisi-accent-bg font-semibold">
              <Save className="w-3.5 h-3.5" /> Save
            </button>
            <button type="button" onClick={() => fileInputRef.current?.click()} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <Upload className="w-3.5 h-3.5" /> Open DOCX / TXT
            </button>
            <button type="button" onClick={handleExportDocx} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <Download className="w-3.5 h-3.5" /> Export DOCX
            </button>
            <button type="button" onClick={handleExportTxt} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <Download className="w-3.5 h-3.5" /> Export TXT
            </button>
            <button type="button" onClick={() => window.print()} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <Printer className="w-3.5 h-3.5" /> Print / Export PDF
            </button>
          </>
        )}

        {ribbonTab === 'Home' && (
          <>
            <div className="flex items-center gap-0.5 pr-2 border-r idrisi-border">
              <button type="button" onClick={() => exec('undo')} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Undo"><Undo2 className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => exec('redo')} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Redo"><Redo2 className="w-3.5 h-3.5" /></button>
            </div>
            <div className="flex items-center gap-1 pr-2 border-r idrisi-border">
              <select
                value={doc.fontFamily}
                onChange={(e) => {
                  onUpdate({ ...doc, fontFamily: e.target.value, updatedAt: Date.now() });
                  exec('fontName', e.target.value);
                }}
                className="px-2 py-1 rounded border idrisi-border idrisi-surface text-xs"
              >
                <option value="DM Sans">DM Sans</option>
                <option value="Plus Jakarta Sans">Plus Jakarta Sans</option>
                <option value="Georgia">Georgia</option>
                <option value="Times New Roman">Times New Roman</option>
                <option value="IBM Plex Mono">IBM Plex Mono</option>
              </select>
              <select
                value={fontSize}
                onChange={(e) => {
                  setFontSize(e.target.value);
                  exec('fontSize', e.target.value);
                }}
                className="px-1.5 py-1 rounded border idrisi-border idrisi-surface text-xs"
              >
                <option value="2">11 pt</option>
                <option value="3">12 pt</option>
                <option value="4">14 pt</option>
                <option value="5">18 pt</option>
                <option value="6">24 pt</option>
              </select>
              <button type="button" onClick={() => exec('bold')} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Bold"><Bold className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => exec('italic')} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Italic"><Italic className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => exec('underline')} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Underline"><Underline className="w-3.5 h-3.5" /></button>
              <label className="inline-flex items-center gap-1 px-1.5 py-1 rounded border idrisi-border idrisi-surface cursor-pointer text-[11px]" title="Text Color">
                A
                <input type="color" defaultValue="#0f172a" onChange={(e) => exec('foreColor', e.target.value)} className="w-4 h-4 bg-transparent border-0 cursor-pointer" />
              </label>
            </div>
            <div className="flex items-center gap-0.5 pr-2 border-r idrisi-border">
              <button type="button" onClick={() => exec('justifyLeft')} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Align Left"><AlignLeft className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => exec('justifyCenter')} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Align Center"><AlignCenter className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => exec('justifyRight')} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Align Right"><AlignRight className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => exec('justifyFull')} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Justify"><AlignJustify className="w-3.5 h-3.5" /></button>
            </div>
            <div className="flex items-center gap-0.5 pr-2 border-r idrisi-border">
              <button type="button" onClick={() => exec('insertUnorderedList')} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Bullets"><List className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => exec('insertOrderedList')} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Numbering"><ListOrdered className="w-3.5 h-3.5" /></button>
            </div>
            <button type="button" onClick={() => exec('formatBlock', 'H1')} className="px-2 py-1 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37] text-[11px] font-semibold">H1</button>
            <button type="button" onClick={() => exec('formatBlock', 'H2')} className="px-2 py-1 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37] text-[11px] font-semibold">H2</button>
            <button type="button" onClick={() => exec('formatBlock', 'P')} className="px-2 py-1 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37] text-[11px]">Body</button>
            <button type="button" onClick={handleExportDocx} className="ml-auto inline-flex items-center gap-1 px-2.5 py-1 rounded idrisi-accent-bg font-semibold">
              <Download className="w-3.5 h-3.5" /> Export DOCX
            </button>
          </>
        )}

        {ribbonTab === 'Insert' && (
          <>
            <button type="button" onClick={insertTable} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <Table className="w-3.5 h-3.5" /> Insert Table (3×3)
            </button>
            <button type="button" onClick={() => imgInputRef.current?.click()} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <ImageIcon className="w-3.5 h-3.5" /> Insert Image
            </button>
            <button type="button" onClick={() => exec('insertHorizontalRule')} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <Minus className="w-3.5 h-3.5" /> Section Divider
            </button>
          </>
        )}

        {ribbonTab === 'Layout' && (
          <div className="flex flex-wrap items-center gap-3">
            <label className="flex items-center gap-1.5">
              Margins
              <select value={doc.margins} onChange={(e) => onUpdate({ ...doc, margins: e.target.value as DocFile['margins'], updatedAt: Date.now() })} className="px-2 py-1 rounded border idrisi-border idrisi-surface">
                <option value="normal">Normal</option>
                <option value="narrow">Narrow</option>
                <option value="wide">Wide</option>
              </select>
            </label>
            <label className="flex items-center gap-1.5">
              Orientation
              <select value={doc.orientation} onChange={(e) => onUpdate({ ...doc, orientation: e.target.value as DocFile['orientation'], updatedAt: Date.now() })} className="px-2 py-1 rounded border idrisi-border idrisi-surface">
                <option value="portrait">Portrait</option>
                <option value="landscape">Landscape</option>
              </select>
            </label>
            <label className="flex items-center gap-1.5">
              Size
              <select value={doc.pageSize} onChange={(e) => onUpdate({ ...doc, pageSize: e.target.value as DocFile['pageSize'], updatedAt: Date.now() })} className="px-2 py-1 rounded border idrisi-border idrisi-surface">
                <option value="A4">A4</option>
                <option value="Letter">Letter</option>
              </select>
            </label>
            <input
              value={doc.headerText}
              onChange={(e) => onUpdate({ ...doc, headerText: e.target.value, updatedAt: Date.now() })}
              placeholder="Header text..."
              className="px-2 py-1 rounded border idrisi-border idrisi-surface w-40"
            />
            <input
              value={doc.footerText}
              onChange={(e) => onUpdate({ ...doc, footerText: e.target.value, updatedAt: Date.now() })}
              placeholder="Footer text..."
              className="px-2 py-1 rounded border idrisi-border idrisi-surface w-40"
            />
            <label className="inline-flex items-center gap-1.5 cursor-pointer">
              <input type="checkbox" checked={doc.showPageNumbers} onChange={(e) => onUpdate({ ...doc, showPageNumbers: e.target.checked, updatedAt: Date.now() })} className="accent-[#D4AF37]" />
              Page #
            </label>
          </div>
        )}

        {ribbonTab === 'Review' && (
          <div className="flex items-center gap-2">
            <button type="button" onClick={() => setShowFind((v) => !v)} className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border ${showFind ? 'idrisi-accent-bg border-transparent font-semibold' : 'idrisi-border idrisi-surface'}`}>
              <Search className="w-3.5 h-3.5" /> Find & Replace
            </button>
            <button type="button" onClick={() => setSpellCheck((v) => !v)} className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border ${spellCheck ? 'idrisi-accent-soft idrisi-accent-text border-[#D4AF37]/40' : 'idrisi-border idrisi-surface'}`}>
              <SpellCheck className="w-3.5 h-3.5" /> Spell Check: {spellCheck ? 'On' : 'Off'}
            </button>
          </div>
        )}

        {ribbonTab === 'View' && (
          <div className="flex items-center gap-3">
            <button type="button" onClick={() => setShowNav((v) => !v)} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface">
              <PanelLeft className="w-3.5 h-3.5" /> Navigation Pane
            </button>
            <label className="inline-flex items-center gap-1.5 cursor-pointer">
              <input type="checkbox" checked={showRuler} onChange={(e) => setShowRuler(e.target.checked)} className="accent-[#D4AF37]" />
              Ruler
            </label>
            <button type="button" onClick={() => window.print()} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface">
              <Printer className="w-3.5 h-3.5" /> Print Preview
            </button>
          </div>
        )}
      </div>

      <input ref={fileInputRef} type="file" accept=".docx,.txt" className="hidden" onChange={handleImportFile} />
      <input ref={imgInputRef} type="file" accept="image/*" className="hidden" onChange={handleInsertImage} />

      {showFind && (
        <div className="no-print px-3 py-2 border-b idrisi-border idrisi-surface-alt flex flex-wrap items-center gap-2 text-xs">
          <input value={findText} onChange={(e) => setFindText(e.target.value)} placeholder="Find text..." className="px-2.5 py-1 rounded border idrisi-border idrisi-surface w-44" />
          <input value={replaceText} onChange={(e) => setReplaceText(e.target.value)} placeholder="Replace with..." className="px-2.5 py-1 rounded border idrisi-border idrisi-surface w-44" />
          <button type="button" onClick={() => handleFindReplace(false)} className="px-2.5 py-1 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">Replace</button>
          <button type="button" onClick={() => handleFindReplace(true)} className="px-2.5 py-1 rounded idrisi-accent-bg font-semibold">Replace All</button>
          <button type="button" onClick={() => setShowFind(false)} className="ml-auto idrisi-muted hover:text-white">Close</button>
        </div>
      )}

      {/* Workspace Body: Navigation Panel + Page Canvas */}
      <div className="flex-1 flex min-h-0 overflow-hidden">
        {showNav && (
          <aside className="no-print hidden md:flex w-52 shrink-0 border-r idrisi-border idrisi-surface-alt flex-col p-3 gap-2 overflow-y-auto">
            <div className="text-xs font-semibold idrisi-muted pb-1 border-b idrisi-border">Document Outline</div>
            {outline.length === 0 ? (
              <p className="text-[11px] idrisi-muted">Add H1 or H2 headings to populate navigation.</p>
            ) : (
              outline.map((item, idx) => (
                <div
                  key={idx}
                  className={`text-xs truncate py-1 rounded px-1.5 hover:bg-[#D4AF37]/10 cursor-pointer ${
                    item.level === 1 ? 'font-semibold' : item.level === 2 ? 'pl-3 idrisi-muted' : 'pl-5 idrisi-muted'
                  }`}
                >
                  {item.text}
                </div>
              ))
            )}
          </aside>
        )}

        <div className="flex-1 overflow-auto flex flex-col items-center py-6 px-4 bg-[#070f1d]/40">
          {showRuler && (
            <div
              className="no-print h-5 mb-2 rounded-sm border idrisi-border idrisi-surface-alt flex items-center justify-between px-3 text-[10px] font-mono idrisi-muted select-none shrink-0"
              style={{ width: Math.round((pageWidthPx * zoom) / 100) }}
            >
              {[0, 1, 2, 3, 4, 5, 6, 7, 8].map((n) => (
                <span key={n}>{n}&quot;</span>
              ))}
            </div>
          )}

          {/* Printable Paper Sheet */}
          <div
            className="print-only-area bg-white text-slate-900 shadow-xl rounded-xs border border-slate-300 flex flex-col justify-between shrink-0"
            style={{
              width: pageWidthPx,
              minHeight: doc.orientation === 'landscape' ? 720 : 1040,
              transform: `scale(${zoom / 100})`,
              transformOrigin: 'top center',
              fontFamily: doc.fontFamily,
            }}
          >
            <div className="px-12 pt-6 pb-2 text-[11px] text-slate-400 border-b border-slate-100 text-center min-h-[28px]">
              {doc.headerText}
            </div>

            <div
              ref={editorRef}
              contentEditable
              suppressContentEditableWarning
              spellCheck={spellCheck}
              onInput={syncFromDom}
              className={`idrisi-doc-content flex-1 ${paddingClass}`}
            />

            <div className="px-12 pb-6 pt-3 text-[11px] text-slate-400 border-t border-slate-100 flex items-center justify-between">
              <span>{doc.footerText}</span>
              {doc.showPageNumbers && <span className="tabular-nums">Page 1 of {stats.pages}</span>}
            </div>
          </div>
        </div>
      </div>

      {/* Status Bar */}
      <div className="no-print h-7 px-3 border-t idrisi-border idrisi-surface-alt flex items-center justify-between text-[11px] idrisi-muted tabular-nums">
        <div className="flex items-center gap-4">
          <span>Pages: {stats.pages}</span>
          <span>Words: {stats.words}</span>
          <span>Characters: {stats.chars}</span>
          <span>{doc.pageSize} · {doc.orientation}</span>
        </div>
        <div className="flex items-center gap-1.5">
          <span>{zoom}%</span>
          <input
            type="range"
            min={60}
            max={140}
            step={5}
            value={zoom}
            onChange={(e) => setZoom(Number(e.target.value))}
            className="w-20 accent-[#D4AF37]"
            aria-label="Document zoom"
          />
        </div>
      </div>
    </div>
  );
};
