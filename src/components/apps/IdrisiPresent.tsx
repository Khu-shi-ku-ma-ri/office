import React, { useEffect, useRef, useState } from 'react';
import PptxGenJS from 'pptxgenjs';
import JSZip from 'jszip';
import {
  Plus,
  Copy,
  Trash2,
  Play,
  Download,
  Upload,
  Type,
  Square,
  Circle,
  Image as ImageIcon,
  ChevronLeft,
  ChevronRight,
  ArrowUp,
  ArrowDown,
  X,
  Printer,
  StickyNote,
} from 'lucide-react';
import { PresentationFile, SlideData, SlideElement } from '../../types/office';
import { uid } from '../../lib/storage';

interface IdrisiPresentProps {
  deck: PresentationFile;
  onUpdate: (deck: PresentationFile) => void;
  onContextChange: (summary: string) => void;
  onRegisterDeckBuilder?: (
    fn: (generated: {
      deckTitle: string;
      slides: Array<{ title: string; subtitle: string; bullets: string[]; notes: string; layout: string }>;
    }) => void
  ) => void;
  onToast: (msg: string) => void;
}

const DECK_THEMES: Record<
  PresentationFile['theme'],
  { label: string; bg: string; title: string; body: string; card: string; accent: string }
> = {
  'navy-gold': { label: 'Navy & Gold', bg: '#0B162C', title: '#FFFFFF', body: '#E2E8F0', card: '#162644', accent: '#D4AF37' },
  'executive-light': { label: 'Executive Light', bg: '#F8FAFC', title: '#0F172A', body: '#334155', card: '#E2E8F0', accent: '#B45309' },
  'slate-blue': { label: 'Slate Cobalt', bg: '#0F1E3A', title: '#F0F9FF', body: '#BAE6FD', card: '#1E3A66', accent: '#38BDF8' },
  'crimson-ivory': { label: 'Crimson & Ivory', bg: '#2B0E17', title: '#FFF8F1', body: '#FDE6D2', card: '#421623', accent: '#F59E0B' },
};

type RibbonTab = 'File' | 'Home' | 'Insert' | 'Design' | 'Transitions' | 'View';

export const IdrisiPresent: React.FC<IdrisiPresentProps> = ({
  deck,
  onUpdate,
  onContextChange,
  onRegisterDeckBuilder,
  onToast,
}) => {
  const [ribbonTab, setRibbonTab] = useState<RibbonTab>('Home');
  const [activeIdx, setActiveIdx] = useState(0);
  const [selectedElId, setSelectedElId] = useState<string | null>(null);
  const [showNotes, setShowNotes] = useState(true);
  const [slideshow, setSlideshow] = useState(false);
  const importRef = useRef<HTMLInputElement>(null);
  const imgRef = useRef<HTMLInputElement>(null);

  const safeIdx = Math.min(activeIdx, Math.max(0, deck.slides.length - 1));
  const activeSlide = deck.slides[safeIdx];
  const selectedEl = activeSlide?.elements.find((e) => e.id === selectedElId) || null;
  const themeColors = DECK_THEMES[deck.theme] || DECK_THEMES['navy-gold'];

  // Register AI Slide Deck builder callback
  useEffect(() => {
    if (!onRegisterDeckBuilder) return;
    onRegisterDeckBuilder((generated) => {
      const builtSlides: SlideData[] = (generated.slides || []).map((s, idx) => {
        const isTitle = s.layout === 'title' || idx === 0;
        const elements: SlideElement[] = isTitle
          ? [
              { id: uid('el'), type: 'rect', x: 6, y: 16, w: 14, h: 1.8, content: '', fill: themeColors.accent },
              { id: uid('el'), type: 'heading', x: 6, y: 26, w: 86, h: 24, content: s.title, color: themeColors.title, fontSize: 40, bold: true, align: 'left', animation: 'rise' },
              { id: uid('el'), type: 'text', x: 6, y: 56, w: 76, h: 16, content: s.subtitle || '', color: themeColors.accent, fontSize: 19, align: 'left', animation: 'fade' },
            ]
          : [
              { id: uid('el'), type: 'heading', x: 6, y: 10, w: 86, h: 12, content: s.title, color: themeColors.title, fontSize: 30, bold: true, align: 'left', animation: 'fade' },
              { id: uid('el'), type: 'text', x: 6, y: 26, w: 86, h: 58, content: (s.bullets || []).map((b) => `• ${b}`).join('\n\n'), color: themeColors.body, fontSize: 18, align: 'left', animation: 'rise' },
            ];
        return {
          id: uid('sl'),
          layout: isTitle ? 'title' : 'content',
          background: themeColors.bg,
          transition: 'fade',
          notes: s.notes || '',
          elements,
        };
      });
      if (builtSlides.length) {
        onUpdate({
          ...deck,
          title: `${generated.deckTitle || 'AI Generated Deck'}.pptx`,
          slides: builtSlides,
          updatedAt: Date.now(),
        });
        setActiveIdx(0);
        setSelectedElId(null);
      }
    });
  }, [onRegisterDeckBuilder, deck, onUpdate, themeColors]);

  // Context for AI Assistant
  useEffect(() => {
    const summary = deck.slides
      .map((s, i) => `Slide ${i + 1}: ${s.elements.map((e) => e.content).filter(Boolean).join(' | ')}`)
      .join('\n');
    onContextChange(`Presentation: ${deck.title}\n${summary}`);
  }, [deck, onContextChange]);

  // Keyboard slideshow controls (F5, Arrows, Esc)
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'F5') {
        e.preventDefault();
        setSlideshow(true);
      } else if (slideshow) {
        if (e.key === 'Escape') setSlideshow(false);
        if (e.key === 'ArrowRight' || e.key === ' ') setActiveIdx((i) => Math.min(deck.slides.length - 1, i + 1));
        if (e.key === 'ArrowLeft') setActiveIdx((i) => Math.max(0, i - 1));
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [slideshow, deck.slides.length]);

  const updateSlide = (updater: (s: SlideData) => SlideData) => {
    onUpdate({
      ...deck,
      updatedAt: Date.now(),
      slides: deck.slides.map((s, i) => (i === safeIdx ? updater(s) : s)),
    });
  };

  const updateElement = (elId: string, patch: Partial<SlideElement>) => {
    updateSlide((s) => ({
      ...s,
      elements: s.elements.map((el) => (el.id === elId ? { ...el, ...patch } : el)),
    }));
  };

  const addSlide = (layout: SlideData['layout'] = 'content') => {
    const elements: SlideElement[] =
      layout === 'title'
        ? [
            { id: uid('el'), type: 'heading', x: 8, y: 30, w: 84, h: 18, content: 'Slide Title', color: themeColors.title, fontSize: 40, bold: true, align: 'center' },
            { id: uid('el'), type: 'text', x: 14, y: 54, w: 72, h: 14, content: 'Subtitle goes here', color: themeColors.accent, fontSize: 18, align: 'center' },
          ]
        : layout === 'two-column'
        ? [
            { id: uid('el'), type: 'heading', x: 6, y: 10, w: 86, h: 12, content: 'Two-Column Comparison', color: themeColors.title, fontSize: 28, bold: true, align: 'left' },
            { id: uid('el'), type: 'rect', x: 6, y: 26, w: 41, h: 56, content: 'Column 1\n\nKey highlights and metrics.', fill: themeColors.card, color: themeColors.body, fontSize: 16, align: 'left' },
            { id: uid('el'), type: 'rect', x: 52, y: 26, w: 41, h: 56, content: 'Column 2\n\nSupporting evidence and next steps.', fill: themeColors.card, color: themeColors.body, fontSize: 16, align: 'left' },
          ]
        : layout === 'blank'
        ? []
        : [
            { id: uid('el'), type: 'heading', x: 6, y: 10, w: 86, h: 12, content: 'New Slide Heading', color: themeColors.title, fontSize: 30, bold: true, align: 'left' },
            { id: uid('el'), type: 'text', x: 6, y: 28, w: 86, h: 54, content: '• Key point one\n\n• Key point two\n\n• Key point three', color: themeColors.body, fontSize: 18, align: 'left' },
          ];
    const next: SlideData = { id: uid('sl'), layout, background: themeColors.bg, transition: 'fade', notes: '', elements };
    const updatedSlides = [...deck.slides];
    updatedSlides.splice(safeIdx + 1, 0, next);
    onUpdate({ ...deck, slides: updatedSlides, updatedAt: Date.now() });
    setActiveIdx(safeIdx + 1);
    setSelectedElId(null);
  };

  const duplicateSlide = () => {
    const clone: SlideData = {
      ...activeSlide,
      id: uid('sl'),
      elements: activeSlide.elements.map((el) => ({ ...el, id: uid('el') })),
    };
    const updated = [...deck.slides];
    updated.splice(safeIdx + 1, 0, clone);
    onUpdate({ ...deck, slides: updated, updatedAt: Date.now() });
    setActiveIdx(safeIdx + 1);
  };

  const deleteSlide = () => {
    if (deck.slides.length <= 1) {
      onToast('A presentation needs at least one slide.');
      return;
    }
    const updated = deck.slides.filter((_, i) => i !== safeIdx);
    onUpdate({ ...deck, slides: updated, updatedAt: Date.now() });
    setActiveIdx(Math.max(0, safeIdx - 1));
    setSelectedElId(null);
  };

  const moveSlide = (dir: -1 | 1) => {
    const target = safeIdx + dir;
    if (target < 0 || target >= deck.slides.length) return;
    const arr = [...deck.slides];
    [arr[safeIdx], arr[target]] = [arr[target], arr[safeIdx]];
    onUpdate({ ...deck, slides: arr, updatedAt: Date.now() });
    setActiveIdx(target);
  };

  const addElement = (type: SlideElement['type'], content?: string) => {
    const el: SlideElement = {
      id: uid('el'),
      type,
      x: type === 'heading' ? 10 : 25,
      y: type === 'heading' ? 14 : 34,
      w: type === 'circle' ? 18 : type === 'heading' ? 76 : 36,
      h: type === 'circle' ? 30 : type === 'heading' ? 14 : 22,
      content: content ?? (type === 'heading' ? 'Heading Text' : type === 'text' ? 'Double-click or edit text in properties' : ''),
      fill: type === 'rect' || type === 'circle' ? themeColors.card : undefined,
      color: themeColors.title,
      fontSize: type === 'heading' ? 30 : 16,
      bold: type === 'heading',
      align: type === 'rect' || type === 'circle' ? 'center' : 'left',
    };
    updateSlide((s) => ({ ...s, elements: [...s.elements, el] }));
    setSelectedElId(el.id);
  };

  const handleInsertImage = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        addElement('image', reader.result);
        onToast(`Inserted ${file.name}`);
      }
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  const applyTheme = (themeId: PresentationFile['theme']) => {
    const c = DECK_THEMES[themeId];
    onUpdate({
      ...deck,
      theme: themeId,
      updatedAt: Date.now(),
      slides: deck.slides.map((s) => ({
        ...s,
        background: c.bg,
        elements: s.elements.map((el) => ({
          ...el,
          color: el.type === 'heading' ? c.title : el.color,
          fill: el.type === 'rect' && el.h > 5 ? c.card : el.type === 'rect' ? c.accent : el.fill,
        })),
      })),
    });
  };

  // Real PPTX export via pptxgenjs
  const exportPptx = async () => {
    try {
      const pptx = new PptxGenJS();
      pptx.title = deck.title.replace(/\.pptx$/i, '');
      pptx.layout = 'LAYOUT_16x9';
      deck.slides.forEach((s) => {
        const slide = pptx.addSlide();
        slide.background = { color: s.background.replace('#', '') };
        if (s.notes) slide.addNotes(s.notes);
        s.elements.forEach((el) => {
          const x = (el.x / 100) * 10;
          const y = (el.y / 100) * 5.625;
          const w = (el.w / 100) * 10;
          const h = (el.h / 100) * 5.625;
          if (el.type === 'image' && el.content.startsWith('data:')) {
            slide.addImage({ data: el.content, x, y, w, h });
          } else if (el.type === 'rect') {
            slide.addShape(pptx.ShapeType.rect, {
              x,
              y,
              w,
              h,
              fill: { color: (el.fill || '#162644').replace('#', '') },
              line: { color: themeColors.accent.replace('#', ''), width: 0.75 },
            });
            if (el.content) {
              slide.addText(el.content, {
                x,
                y,
                w,
                h,
                color: (el.color || '#FFFFFF').replace('#', ''),
                fontSize: el.fontSize || 14,
                align: el.align || 'center',
                valign: 'middle',
                bold: el.bold,
              });
            }
          } else if (el.type === 'circle') {
            slide.addShape(pptx.ShapeType.ellipse, {
              x,
              y,
              w,
              h,
              fill: { color: (el.fill || themeColors.accent).replace('#', '') },
            });
          } else {
            slide.addText(el.content, {
              x,
              y,
              w,
              h,
              color: (el.color || '#FFFFFF').replace('#', ''),
              fontSize: el.fontSize ? Math.round(el.fontSize * 0.75) : 16,
              bold: el.bold,
              align: el.align || 'left',
              valign: 'top',
            });
          }
        });
      });
      await pptx.writeFile({ fileName: `${deck.title.replace(/\.pptx$/i, '')}.pptx` });
      onToast(`Exported ${deck.title.replace(/\.pptx$/i, '')}.pptx`);
    } catch {
      onToast('PPTX export failed. Please try again.');
    }
  };

  // Real PPTX import via JSZip XML parsing
  const handleImportPptx = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const zip = await JSZip.loadAsync(await file.arrayBuffer());
      const slideFiles = Object.keys(zip.files)
        .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
        .sort((a, b) => {
          const na = Number(a.match(/\d+/)?.[0] || 0);
          const nb = Number(b.match(/\d+/)?.[0] || 0);
          return na - nb;
        });

      const importedSlides: SlideData[] = [];
      for (const path of slideFiles) {
        const xml = await zip.files[path].async('string');
        const texts = Array.from(xml.matchAll(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g)).map((m) => m[1].trim()).filter(Boolean);
        const title = texts[0] || 'Imported Slide';
        const body = texts.slice(1).join('\n');
        importedSlides.push({
          id: uid('sl'),
          layout: 'content',
          background: themeColors.bg,
          transition: 'fade',
          notes: '',
          elements: [
            { id: uid('el'), type: 'heading', x: 6, y: 12, w: 86, h: 14, content: title, color: themeColors.title, fontSize: 30, bold: true, align: 'left' },
            ...(body
              ? [{ id: uid('el'), type: 'text' as const, x: 6, y: 30, w: 86, h: 56, content: body, color: themeColors.body, fontSize: 16, align: 'left' as const }]
              : []),
          ],
        });
      }

      if (importedSlides.length) {
        onUpdate({ ...deck, title: file.name, slides: importedSlides, updatedAt: Date.now() });
        setActiveIdx(0);
        onToast(`Imported ${importedSlides.length} slides from ${file.name}`);
      } else {
        onToast('No readable slides found in that PPTX file.');
      }
    } catch {
      onToast('Could not read PPTX file.');
    }
    e.target.value = '';
  };

  if (slideshow && activeSlide) {
    return (
      <div className="fixed inset-0 z-[100] bg-black flex flex-col items-center justify-center">
        <div
          className="relative w-full max-w-[1280px] aspect-video shadow-2xl overflow-hidden transition-all duration-300"
          style={{ backgroundColor: activeSlide.background }}
          onClick={() => setActiveIdx((i) => (i + 1 < deck.slides.length ? i + 1 : i))}
        >
          {activeSlide.elements.map((el) => (
            <div
              key={el.id}
              className={`absolute whitespace-pre-wrap break-words flex ${el.type === 'rect' ? 'items-center justify-center p-4 rounded-sm border border-[#D4AF37]/30' : 'items-start'}`}
              style={{
                left: `${el.x}%`,
                top: `${el.y}%`,
                width: `${el.w}%`,
                height: `${el.h}%`,
                backgroundColor: el.type === 'rect' || el.type === 'circle' ? el.fill : undefined,
                borderRadius: el.type === 'circle' ? '9999px' : undefined,
                color: el.color,
                fontSize: el.fontSize ? `${el.fontSize * 1.15}px` : undefined,
                fontWeight: el.bold ? 700 : 400,
                textAlign: el.align || 'left',
              }}
            >
              {el.type === 'image' ? (
                <img src={el.content} alt="Slide visual" className="w-full h-full object-contain" />
              ) : (
                <div className="w-full">{el.content}</div>
              )}
            </div>
          ))}
        </div>
        <div className="mt-4 flex items-center gap-4 text-xs text-slate-300">
          <button type="button" onClick={() => setActiveIdx((i) => Math.max(0, i - 1))} className="p-2 rounded bg-white/10 hover:bg-white/20"><ChevronLeft className="w-4 h-4" /></button>
          <span className="tabular-nums">Slide {safeIdx + 1} / {deck.slides.length}</span>
          <button type="button" onClick={() => setActiveIdx((i) => Math.min(deck.slides.length - 1, i + 1))} className="p-2 rounded bg-white/10 hover:bg-white/20"><ChevronRight className="w-4 h-4" /></button>
          <button type="button" onClick={() => setSlideshow(false)} className="inline-flex items-center gap-1 px-3 py-1.5 rounded bg-white/15 hover:bg-white/25"><X className="w-3.5 h-3.5" /> Exit</button>
        </div>
      </div>
    );
  }

  return (
    <div className="h-full flex flex-col idrisi-surface">
      {/* Ribbon Tabs */}
      <div className="no-print h-8 px-3 border-b idrisi-border idrisi-chrome flex items-center gap-1 text-xs">
        {(['File', 'Home', 'Insert', 'Design', 'Transitions', 'View'] as RibbonTab[]).map((t) => (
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
          value={deck.title}
          onChange={(e) => onUpdate({ ...deck, title: e.target.value, updatedAt: Date.now() })}
          aria-label="Presentation title"
          className="ml-auto bg-transparent border border-transparent hover:border-white/20 focus:border-[#D4AF37] rounded px-2 py-0.5 text-xs text-slate-200 focus:outline-none w-56 text-right truncate"
        />
      </div>

      {/* Ribbon Toolbar */}
      <div className="no-print min-h-[46px] px-3 py-1.5 border-b idrisi-border idrisi-surface-alt flex flex-wrap items-center gap-1.5 text-xs">
        {ribbonTab === 'File' && (
          <>
            <button type="button" onClick={() => importRef.current?.click()} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]"><Upload className="w-3.5 h-3.5" /> Import PPTX</button>
            <button type="button" onClick={exportPptx} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded idrisi-accent-bg font-semibold"><Download className="w-3.5 h-3.5" /> Export PPTX</button>
            <button type="button" onClick={() => window.print()} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]"><Printer className="w-3.5 h-3.5" /> Export PDF / Print</button>
          </>
        )}
        {ribbonTab === 'Home' && (
          <>
            <button type="button" onClick={() => addSlide('content')} className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded idrisi-accent-bg font-semibold"><Plus className="w-3.5 h-3.5" /> New Slide</button>
            <button type="button" onClick={() => addSlide('title')} className="px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">Title Layout</button>
            <button type="button" onClick={() => addSlide('two-column')} className="px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">Two-Column</button>
            <button type="button" onClick={duplicateSlide} className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]"><Copy className="w-3.5 h-3.5" /> Duplicate</button>
            <button type="button" onClick={deleteSlide} className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:text-red-400"><Trash2 className="w-3.5 h-3.5" /> Delete</button>
            <button type="button" onClick={() => setSlideshow(true)} className="ml-auto inline-flex items-center gap-1.5 px-3 py-1.5 rounded bg-emerald-600 hover:bg-emerald-500 text-white font-semibold"><Play className="w-3.5 h-3.5" /> Present (F5)</button>
          </>
        )}
        {ribbonTab === 'Insert' && (
          <>
            <button type="button" onClick={() => addElement('heading')} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]"><Type className="w-3.5 h-3.5" /> Heading</button>
            <button type="button" onClick={() => addElement('text')} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]"><Type className="w-3.5 h-3.5" /> Text Box</button>
            <button type="button" onClick={() => addElement('rect')} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]"><Square className="w-3.5 h-3.5" /> Rectangle</button>
            <button type="button" onClick={() => addElement('circle')} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]"><Circle className="w-3.5 h-3.5" /> Circle</button>
            <button type="button" onClick={() => imgRef.current?.click()} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]"><ImageIcon className="w-3.5 h-3.5" /> Image</button>
          </>
        )}
        {ribbonTab === 'Design' && (
          <div className="flex flex-wrap items-center gap-2">
            {(Object.keys(DECK_THEMES) as PresentationFile['theme'][]).map((tid) => (
              <button
                key={tid}
                type="button"
                onClick={() => applyTheme(tid)}
                className={`inline-flex items-center gap-2 px-2.5 py-1.5 rounded border ${deck.theme === tid ? 'border-[#D4AF37] idrisi-accent-soft font-semibold' : 'idrisi-border idrisi-surface'}`}
              >
                <span className="w-3.5 h-3.5 rounded-sm border border-white/30" style={{ backgroundColor: DECK_THEMES[tid].bg }} />
                {DECK_THEMES[tid].label}
              </button>
            ))}
          </div>
        )}
        {ribbonTab === 'Transitions' && (
          <div className="flex items-center gap-2">
            {(['none', 'fade', 'slide', 'zoom'] as SlideData['transition'][]).map((tr) => (
              <button
                key={tr}
                type="button"
                onClick={() => updateSlide((s) => ({ ...s, transition: tr }))}
                className={`px-3 py-1.5 rounded border capitalize ${activeSlide?.transition === tr ? 'idrisi-accent-bg border-transparent font-semibold' : 'idrisi-border idrisi-surface'}`}
              >
                {tr}
              </button>
            ))}
          </div>
        )}
        {ribbonTab === 'View' && (
          <div className="flex items-center gap-2">
            <button type="button" onClick={() => setShowNotes((v) => !v)} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface"><StickyNote className="w-3.5 h-3.5" /> Toggle Notes</button>
            <button type="button" onClick={() => setSlideshow(true)} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded idrisi-accent-bg font-semibold"><Play className="w-3.5 h-3.5" /> Start Slideshow</button>
          </div>
        )}
      </div>

      <input ref={importRef} type="file" accept=".pptx" className="hidden" onChange={handleImportPptx} />
      <input ref={imgRef} type="file" accept="image/*" className="hidden" onChange={handleInsertImage} />

      {/* Main 3-Pane Workspace */}
      <div className="flex-1 flex min-h-0 overflow-hidden">
        {/* Slide Thumbnails */}
        <aside className="no-print w-44 shrink-0 border-r idrisi-border idrisi-surface-alt overflow-y-auto p-2.5 space-y-2.5">
          {deck.slides.map((s, idx) => (
            <div key={s.id} className="space-y-1">
              <div className="flex items-center justify-between text-[10px] idrisi-muted px-0.5 tabular-nums">
                <span>{idx + 1}</span>
                {idx === safeIdx && (
                  <div className="flex gap-1">
                    <button type="button" onClick={() => moveSlide(-1)} disabled={idx === 0} className="hover:text-white disabled:opacity-30"><ArrowUp className="w-3 h-3" /></button>
                    <button type="button" onClick={() => moveSlide(1)} disabled={idx === deck.slides.length - 1} className="hover:text-white disabled:opacity-30"><ArrowDown className="w-3 h-3" /></button>
                  </div>
                )}
              </div>
              <button
                type="button"
                onClick={() => {
                  setActiveIdx(idx);
                  setSelectedElId(null);
                }}
                className={`w-full aspect-video rounded border-2 relative overflow-hidden text-left transition-colors ${
                  idx === safeIdx ? 'border-[#D4AF37]' : 'border-transparent hover:border-slate-500'
                }`}
                style={{ backgroundColor: s.background }}
              >
                <div className="p-2 text-[8px] font-semibold text-white/90 truncate">
                  {s.elements.find((e) => e.type === 'heading')?.content || `Slide ${idx + 1}`}
                </div>
              </button>
            </div>
          ))}
        </aside>

        {/* Center Canvas + Speaker Notes */}
        <main className="flex-1 flex flex-col min-w-0 overflow-hidden">
          <div className="flex-1 overflow-auto flex items-center justify-center p-6 bg-[#070f1d]/40">
            {activeSlide && (
              <div
                className="print-only-area relative w-full max-w-[920px] aspect-video shadow-2xl rounded-xs border border-white/10 overflow-hidden"
                style={{ backgroundColor: activeSlide.background }}
                onClick={() => setSelectedElId(null)}
              >
                {activeSlide.elements.map((el) => {
                  const isSel = el.id === selectedElId;
                  return (
                    <div
                      key={el.id}
                      onClick={(e) => {
                        e.stopPropagation();
                        setSelectedElId(el.id);
                      }}
                      className={`absolute cursor-pointer whitespace-pre-wrap break-words flex ${
                        el.type === 'rect' ? 'items-center justify-center p-3 rounded-sm border border-[#D4AF37]/30' : 'items-start p-1'
                      } ${isSel ? 'ring-2 ring-[#D4AF37]' : 'hover:ring-1 hover:ring-white/30'}`}
                      style={{
                        left: `${el.x}%`,
                        top: `${el.y}%`,
                        width: `${el.w}%`,
                        height: `${el.h}%`,
                        backgroundColor: el.type === 'rect' || el.type === 'circle' ? el.fill : undefined,
                        borderRadius: el.type === 'circle' ? '9999px' : undefined,
                        color: el.color,
                        fontSize: el.fontSize ? `${el.fontSize * 0.85}px` : undefined,
                        fontWeight: el.bold ? 700 : 400,
                        textAlign: el.align || 'left',
                      }}
                    >
                      {el.type === 'image' ? (
                        <img src={el.content} alt="Slide element" className="w-full h-full object-contain pointer-events-none" />
                      ) : (
                        <div className="w-full leading-snug">{el.content}</div>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
          </div>

          {showNotes && activeSlide && (
            <div className="no-print h-24 shrink-0 border-t idrisi-border idrisi-surface-alt px-4 py-2 flex flex-col gap-1">
              <label className="text-[11px] font-semibold idrisi-muted">Speaker Notes — Slide {safeIdx + 1}</label>
              <textarea
                value={activeSlide.notes}
                onChange={(e) => updateSlide((s) => ({ ...s, notes: e.target.value }))}
                placeholder="Click to add presenter notes..."
                className="flex-1 resize-none bg-transparent text-xs focus:outline-none"
              />
            </div>
          )}
        </main>

        {/* Right Properties Inspector */}
        <aside className="no-print hidden lg:flex w-64 shrink-0 border-l idrisi-border idrisi-surface-alt p-3.5 flex-col gap-3 overflow-y-auto text-xs">
          <div className="font-semibold font-display pb-2 border-b idrisi-border">
            {selectedEl ? 'Element Properties' : 'Slide Properties'}
          </div>
          {!selectedEl && activeSlide && (
            <>
              <label className="space-y-1">
                <span className="idrisi-muted block">Background Color</span>
                <input
                  type="color"
                  value={activeSlide.background}
                  onChange={(e) => updateSlide((s) => ({ ...s, background: e.target.value }))}
                  className="w-full h-8 rounded cursor-pointer border idrisi-border bg-transparent"
                />
              </label>
              <label className="space-y-1">
                <span className="idrisi-muted block">Transition</span>
                <select
                  value={activeSlide.transition}
                  onChange={(e) => updateSlide((s) => ({ ...s, transition: e.target.value as SlideData['transition'] }))}
                  className="w-full px-2 py-1.5 rounded border idrisi-border idrisi-surface"
                >
                  <option value="none">None</option>
                  <option value="fade">Fade</option>
                  <option value="slide">Slide</option>
                  <option value="zoom">Zoom</option>
                </select>
              </label>
              <p className="text-[11px] idrisi-muted leading-relaxed pt-2">
                Click any heading, text box, shape, or image on the slide to edit its copy, colors, font size, or position.
              </p>
            </>
          )}

          {selectedEl && (
            <>
              {selectedEl.type !== 'image' && (
                <label className="space-y-1">
                  <span className="idrisi-muted block">Content</span>
                  <textarea
                    rows={4}
                    value={selectedEl.content}
                    onChange={(e) => updateElement(selectedEl.id, { content: e.target.value })}
                    className="w-full px-2 py-1.5 rounded border idrisi-border idrisi-surface text-xs"
                  />
                </label>
              )}
              <div className="grid grid-cols-2 gap-2">
                <label className="space-y-1">
                  <span className="idrisi-muted block">X (%)</span>
                  <input type="number" value={selectedEl.x} onChange={(e) => updateElement(selectedEl.id, { x: Number(e.target.value) })} className="w-full px-2 py-1 rounded border idrisi-border idrisi-surface tabular-nums" />
                </label>
                <label className="space-y-1">
                  <span className="idrisi-muted block">Y (%)</span>
                  <input type="number" value={selectedEl.y} onChange={(e) => updateElement(selectedEl.id, { y: Number(e.target.value) })} className="w-full px-2 py-1 rounded border idrisi-border idrisi-surface tabular-nums" />
                </label>
                <label className="space-y-1">
                  <span className="idrisi-muted block">Width (%)</span>
                  <input type="number" value={selectedEl.w} onChange={(e) => updateElement(selectedEl.id, { w: Number(e.target.value) })} className="w-full px-2 py-1 rounded border idrisi-border idrisi-surface tabular-nums" />
                </label>
                <label className="space-y-1">
                  <span className="idrisi-muted block">Height (%)</span>
                  <input type="number" value={selectedEl.h} onChange={(e) => updateElement(selectedEl.id, { h: Number(e.target.value) })} className="w-full px-2 py-1 rounded border idrisi-border idrisi-surface tabular-nums" />
                </label>
              </div>
              {selectedEl.type !== 'image' && (
                <div className="grid grid-cols-2 gap-2">
                  <label className="space-y-1">
                    <span className="idrisi-muted block">Font Size</span>
                    <input type="number" min={10} max={72} value={selectedEl.fontSize || 16} onChange={(e) => updateElement(selectedEl.id, { fontSize: Number(e.target.value) })} className="w-full px-2 py-1 rounded border idrisi-border idrisi-surface tabular-nums" />
                  </label>
                  <label className="space-y-1">
                    <span className="idrisi-muted block">Text Color</span>
                    <input type="color" value={selectedEl.color || '#ffffff'} onChange={(e) => updateElement(selectedEl.id, { color: e.target.value })} className="w-full h-7 rounded cursor-pointer border idrisi-border bg-transparent" />
                  </label>
                </div>
              )}
              {(selectedEl.type === 'rect' || selectedEl.type === 'circle') && (
                <label className="space-y-1">
                  <span className="idrisi-muted block">Shape Fill</span>
                  <input type="color" value={selectedEl.fill || '#162644'} onChange={(e) => updateElement(selectedEl.id, { fill: e.target.value })} className="w-full h-7 rounded cursor-pointer border idrisi-border bg-transparent" />
                </label>
              )}
              <button
                type="button"
                onClick={() => {
                  updateSlide((s) => ({ ...s, elements: s.elements.filter((el) => el.id !== selectedEl.id) }));
                  setSelectedElId(null);
                }}
                className="mt-2 inline-flex items-center justify-center gap-1.5 px-3 py-1.5 rounded border border-red-500/40 text-red-400 hover:bg-red-500/10"
              >
                <Trash2 className="w-3.5 h-3.5" /> Remove Element
              </button>
            </>
          )}
        </aside>
      </div>

      {/* Status Bar */}
      <div className="no-print h-7 px-3 border-t idrisi-border idrisi-surface-alt flex items-center justify-between text-[11px] idrisi-muted tabular-nums">
        <span>Slide {safeIdx + 1} of {deck.slides.length} · Theme: {themeColors.label}</span>
        <span>Transition: {activeSlide?.transition || 'none'}</span>
      </div>
    </div>
  );
};
