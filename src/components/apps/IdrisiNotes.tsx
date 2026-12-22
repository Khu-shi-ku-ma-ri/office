import React, { useEffect, useMemo, useState } from 'react';
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import { Plus, Trash2, Search, Pin, Folder, Download, FileDown, Bold, List, Calendar } from 'lucide-react';
import { NoteItem } from '../../types/office';
import { formatRelativeTime, uid } from '../../lib/storage';

interface IdrisiNotesProps {
  notes: NoteItem[];
  onUpdate: (notes: NoteItem[]) => void;
  onContextChange: (summary: string) => void;
  onRegisterInsert?: (fn: (text: string) => void) => void;
  onToast: (msg: string) => void;
}

export const IdrisiNotes: React.FC<IdrisiNotesProps> = ({
  notes,
  onUpdate,
  onContextChange,
  onRegisterInsert,
  onToast,
}) => {
  const [activeId, setActiveId] = useState(notes[0]?.id || '');
  const [folderFilter, setFolderFilter] = useState<string>('All');
  const [search, setSearch] = useState('');

  const folders = useMemo(() => ['All', ...Array.from(new Set(notes.map((n) => n.folder || 'General')))], [notes]);

  const filteredNotes = useMemo(() => {
    const q = search.trim().toLowerCase();
    return notes
      .filter((n) => (folderFilter === 'All' ? true : n.folder === folderFilter))
      .filter((n) => (!q ? true : n.title.toLowerCase().includes(q) || n.content.toLowerCase().includes(q)))
      .sort((a, b) => Number(Boolean(b.pinned)) - Number(Boolean(a.pinned)) || b.updatedAt - a.updatedAt);
  }, [notes, folderFilter, search]);

  const activeNote = notes.find((n) => n.id === activeId) || filteredNotes[0] || notes[0];

  useEffect(() => {
    if (!activeNote) return;
    onContextChange(`Note: ${activeNote.title} (${activeNote.folder})\n\n${activeNote.content}`);
  }, [activeNote, onContextChange]);

  useEffect(() => {
    if (!onRegisterInsert || !activeNote) return;
    onRegisterInsert((text: string) => {
      updateActive({ content: `${activeNote.content}\n\n${text}` });
      onToast('Appended AI text to note.');
    });
  }, [onRegisterInsert, activeNote]);

  const updateActive = (patch: Partial<NoteItem>) => {
    if (!activeNote) return;
    onUpdate(notes.map((n) => (n.id === activeNote.id ? { ...n, ...patch, updatedAt: Date.now() } : n)));
  };

  const createNote = () => {
    const n: NoteItem = {
      id: uid('note'),
      title: 'Untitled Note',
      folder: folderFilter === 'All' ? 'Work' : folderFilter,
      content: '',
      updatedAt: Date.now(),
      pinned: false,
    };
    onUpdate([n, ...notes]);
    setActiveId(n.id);
  };

  const deleteNote = (id: string) => {
    const next = notes.filter((n) => n.id !== id);
    onUpdate(next);
    if (activeId === id) setActiveId(next[0]?.id || '');
    onToast('Note deleted.');
  };

  const exportTxt = () => {
    if (!activeNote) return;
    const blob = new Blob([`${activeNote.title}\n\n${activeNote.content}`], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${activeNote.title.replace(/[^a-zA-Z0-9_\- ]/g, '') || 'note'}.txt`;
    a.click();
    URL.revokeObjectURL(url);
    onToast('Exported TXT note.');
  };

  const exportPdf = async () => {
    if (!activeNote) return;
    const pdf = await PDFDocument.create();
    const page = pdf.addPage([595, 842]);
    const fontBold = await pdf.embedFont(StandardFonts.HelveticaBold);
    const font = await pdf.embedFont(StandardFonts.Helvetica);

    page.drawText(activeNote.title || 'Untitled Note', { x: 48, y: 785, size: 18, font: fontBold, color: rgb(0.05, 0.09, 0.18) });
    page.drawText(`Folder: ${activeNote.folder} · ${new Date(activeNote.updatedAt).toLocaleString()}`, {
      x: 48,
      y: 765,
      size: 9,
      font,
      color: rgb(0.4, 0.45, 0.55),
    });

    let y = 730;
    activeNote.content.split('\n').forEach((line) => {
      const chunks = line.match(/.{1,86}(\s|$)/g) || [''];
      chunks.forEach((seg) => {
        if (y > 48) {
          page.drawText(seg.trim(), { x: 48, y, size: 11, font, color: rgb(0.12, 0.15, 0.22) });
          y -= 16;
        }
      });
    });

    const bytes = await pdf.save();
    const ab = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
    const blob = new Blob([ab], { type: 'application/pdf' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${activeNote.title.replace(/[^a-zA-Z0-9_\- ]/g, '') || 'note'}.pdf`;
    a.click();
    URL.revokeObjectURL(url);
    onToast('Exported PDF note.');
  };

  return (
    <div className="h-full flex idrisi-surface">
      {/* Folders & Note List */}
      <aside className="w-72 shrink-0 border-r idrisi-border idrisi-surface-alt flex flex-col">
        <div className="p-3 border-b idrisi-border space-y-2.5">
          <div className="flex items-center justify-between">
            <span className="text-xs font-semibold font-display">IDRISI Notes</span>
            <button type="button" onClick={createNote} className="inline-flex items-center gap-1 px-2.5 py-1 rounded idrisi-accent-bg text-xs font-semibold">
              <Plus className="w-3.5 h-3.5" /> New
            </button>
          </div>
          <div className="relative">
            <Search className="w-3.5 h-3.5 idrisi-muted absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Search notes..." className="w-full pl-8 pr-2.5 py-1.5 rounded border idrisi-border idrisi-surface text-xs" />
          </div>
          <div className="flex flex-wrap gap-1">
            {folders.map((f) => (
              <button
                key={f}
                type="button"
                onClick={() => setFolderFilter(f)}
                className={`inline-flex items-center gap-1 px-2 py-0.5 rounded text-[11px] transition-colors ${
                  folderFilter === f ? 'idrisi-accent-bg font-semibold' : 'idrisi-muted hover:text-white'
                }`}
              >
                <Folder className="w-3 h-3" /> {f}
              </button>
            ))}
          </div>
        </div>

        <div className="flex-1 overflow-y-auto divide-y idrisi-border">
          {filteredNotes.map((n) => (
            <div
              key={n.id}
              onClick={() => setActiveId(n.id)}
              className={`p-3 cursor-pointer transition-colors space-y-1 ${
                activeNote?.id === n.id ? 'idrisi-accent-soft' : 'hover:bg-white/5'
              }`}
            >
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-semibold truncate">{n.title || 'Untitled Note'}</span>
                {n.pinned && <Pin className="w-3 h-3 idrisi-accent-text shrink-0" />}
              </div>
              <p className="text-[11px] idrisi-muted line-clamp-2">{n.content || 'Empty note...'}</p>
              <div className="text-[10px] idrisi-muted tabular-nums">
                {n.folder} · {formatRelativeTime(n.updatedAt)}
              </div>
            </div>
          ))}
        </div>
      </aside>

      {/* Editor */}
      <main className="flex-1 flex flex-col min-w-0">
        {activeNote ? (
          <>
            <div className="min-h-[46px] px-4 py-1.5 border-b idrisi-border idrisi-surface-alt flex flex-wrap items-center gap-2 text-xs">
              <button type="button" onClick={() => updateActive({ pinned: !activeNote.pinned })} className={`inline-flex items-center gap-1 px-2 py-1 rounded border ${activeNote.pinned ? 'border-[#D4AF37] idrisi-accent-text' : 'idrisi-border idrisi-surface'}`}>
                <Pin className="w-3.5 h-3.5" /> {activeNote.pinned ? 'Pinned' : 'Pin'}
              </button>
              <input
                value={activeNote.folder}
                onChange={(e) => updateActive({ folder: e.target.value })}
                aria-label="Note folder"
                className="w-28 px-2 py-1 rounded border idrisi-border idrisi-surface text-xs"
                placeholder="Folder"
              />
              <button type="button" onClick={() => updateActive({ content: `${activeNote.content}\n- ` })} className="p-1.5 rounded border idrisi-border idrisi-surface" title="Insert bullet"><List className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => updateActive({ content: `${activeNote.content}\n## ` })} className="p-1.5 rounded border idrisi-border idrisi-surface" title="Insert section"><Bold className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => updateActive({ content: `${activeNote.content}\n[${new Date().toLocaleString()}] ` })} className="p-1.5 rounded border idrisi-border idrisi-surface" title="Insert timestamp"><Calendar className="w-3.5 h-3.5" /></button>
              <div className="ml-auto flex items-center gap-1.5">
                <button type="button" onClick={exportTxt} className="inline-flex items-center gap-1 px-2.5 py-1 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]"><Download className="w-3.5 h-3.5" /> TXT</button>
                <button type="button" onClick={exportPdf} className="inline-flex items-center gap-1 px-2.5 py-1 rounded idrisi-accent-bg font-semibold"><FileDown className="w-3.5 h-3.5" /> PDF</button>
                <button type="button" onClick={() => deleteNote(activeNote.id)} title="Delete note" className="p-1.5 rounded hover:text-red-400"><Trash2 className="w-3.5 h-3.5" /></button>
              </div>
            </div>

            <div className="flex-1 flex flex-col p-6 max-w-4xl w-full mx-auto gap-3 overflow-y-auto">
              <input
                value={activeNote.title}
                onChange={(e) => updateActive({ title: e.target.value })}
                placeholder="Note title..."
                className="text-2xl font-bold font-display bg-transparent focus:outline-none border-b border-transparent focus:border-[#D4AF37] pb-2"
              />
              <textarea
                value={activeNote.content}
                onChange={(e) => updateActive({ content: e.target.value })}
                placeholder="Start writing your note..."
                className="flex-1 min-h-[380px] resize-none bg-transparent text-sm leading-relaxed focus:outline-none"
              />
            </div>

            <div className="h-7 px-4 border-t idrisi-border idrisi-surface-alt flex items-center justify-between text-[11px] idrisi-muted tabular-nums">
              <span>AutoSaved · {formatRelativeTime(activeNote.updatedAt)}</span>
              <span>{activeNote.content.trim() ? activeNote.content.trim().split(/\s+/).length : 0} words</span>
            </div>
          </>
        ) : (
          <div className="flex-1 flex items-center justify-center p-6 text-center">
            <div className="space-y-2">
              <p className="text-sm font-medium">No note selected</p>
              <button type="button" onClick={createNote} className="px-4 py-2 rounded idrisi-accent-bg text-xs font-semibold">Create First Note</button>
            </div>
          </div>
        )}
      </main>
    </div>
  );
};
