import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import mammoth from 'mammoth';
import DOMPurify from 'dompurify';
import JSZip from 'jszip';
import {
  Home,
  Settings,
  Bot,
  Sun,
  Moon,
  Minus,
  Maximize2,
  Minimize2,
  X,
  LayoutGrid,
  Save,
  Download,
} from 'lucide-react';
import {
  AppId,
  DatabaseFile,
  DocFile,
  NoteItem,
  OpenWindow,
  PresentationFile,
  RecentFileEntry,
  SlideData,
  SuiteSettings,
  WorkbookFile,
} from './types/office';
import { SuiteStorage, uid } from './lib/storage';
import {
  SAMPLE_DATABASE,
  SAMPLE_DOC,
  SAMPLE_NOTES,
  SAMPLE_PRESENTATION,
  SAMPLE_WORKBOOK,
} from './lib/sampleData';
import { APP_META, AppBrandIcon, IdrisiLogoMark } from './components/BrandIcons';
import { HomeDashboard } from './components/HomeDashboard';
import { AIAssistantPanel } from './components/AIAssistantPanel';
import { SettingsModal } from './components/SettingsModal';
import { IdrisiSheet } from './components/apps/IdrisiSheet';
import { IdrisiDoc } from './components/apps/IdrisiDoc';
import { IdrisiPresent } from './components/apps/IdrisiPresent';
import { IdrisiData } from './components/apps/IdrisiData';
import { IdrisiPdf } from './components/apps/IdrisiPdf';
import { IdrisiNotes } from './components/apps/IdrisiNotes';

interface BeforeInstallPromptEvent extends Event {
  prompt: () => Promise<void>;
  userChoice: Promise<{ outcome: 'accepted' | 'dismissed' }>;
}

export default function App() {
  const [settings, setSettings] = useState<SuiteSettings>(() => SuiteStorage.loadSettings());

  // Core persisted collections (seeded with rich executive samples on first launch)
  const [workbooks, setWorkbooks] = useState<WorkbookFile[]>(() => {
    const saved = SuiteStorage.loadWorkbooks();
    return saved.length ? saved : [SAMPLE_WORKBOOK];
  });
  const [docs, setDocs] = useState<DocFile[]>(() => {
    const saved = SuiteStorage.loadDocs();
    return saved.length ? saved : [SAMPLE_DOC];
  });
  const [presentations, setPresentations] = useState<PresentationFile[]>(() => {
    const saved = SuiteStorage.loadPresentations();
    return saved.length ? saved : [SAMPLE_PRESENTATION];
  });
  const [databases, setDatabases] = useState<DatabaseFile[]>(() => {
    const saved = SuiteStorage.loadDatabases();
    return saved.length ? saved : [SAMPLE_DATABASE];
  });
  const [notes, setNotes] = useState<NoteItem[]>(() => {
    const saved = SuiteStorage.loadNotes();
    return saved.length ? saved : SAMPLE_NOTES;
  });

  // Multi-window workspace state
  const [openWindows, setOpenWindows] = useState<OpenWindow[]>([]);
  const [activeView, setActiveView] = useState<'home' | string>('home'); // 'home' or windowId
  const [multiWindowMode, setMultiWindowMode] = useState(false);
  const [topZ, setTopZ] = useState(10);
  const [pendingPdfFile, setPendingPdfFile] = useState<File | null>(null);

  // Panels & modals
  const [aiOpen, setAiOpen] = useState(false);
  const [aiContext, setAiContext] = useState('');
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [settingsTab, setSettingsTab] = useState<'theme' | 'storage' | 'desktop' | 'help' | 'about'>('theme');
  const [toast, setToast] = useState<string | null>(null);

  // Dynamic AI insert hooks per active window
  const aiInsertRef = useRef<((text: string) => void) | undefined>(undefined);
  const deckBuilderRef = useRef<
    | ((deck: {
        deckTitle: string;
        slides: Array<{ title: string; subtitle: string; bullets: string[]; notes: string; layout: string }>;
      }) => void)
    | undefined
  >(undefined);

  // PWA install prompt
  const [deferredPrompt, setDeferredPrompt] = useState<BeforeInstallPromptEvent | null>(null);

  useEffect(() => {
    const handler = (e: Event) => {
      e.preventDefault();
      setDeferredPrompt(e as BeforeInstallPromptEvent);
    };
    window.addEventListener('beforeinstallprompt', handler);
    return () => window.removeEventListener('beforeinstallprompt', handler);
  }, []);

  const handleInstallPwa = async () => {
    if (!deferredPrompt) return;
    await deferredPrompt.prompt();
    const { outcome } = await deferredPrompt.userChoice;
    if (outcome === 'accepted') setDeferredPrompt(null);
  };

  const showToast = useCallback((msg: string) => {
    setToast(msg);
  }, []);

  useEffect(() => {
    if (!toast) return;
    const t = setTimeout(() => setToast(null), 2800);
    return () => clearTimeout(t);
  }, [toast]);

  // Apply theme & custom accent color to <html>
  useEffect(() => {
    const root = document.documentElement;
    if (settings.theme === 'light') {
      root.classList.remove('dark');
      root.removeAttribute('data-theme');
    } else if (settings.theme === 'dark') {
      root.classList.add('dark');
      root.removeAttribute('data-theme');
    } else {
      root.classList.add('dark');
      root.setAttribute('data-theme', settings.theme);
    }
    root.style.setProperty('--idrisi-accent', settings.accentColor);
    root.style.setProperty(
      '--idrisi-font-ui',
      settings.uiFont === 'System'
        ? 'system-ui, -apple-system, sans-serif'
        : `'${settings.uiFont}', system-ui, sans-serif`
    );
    SuiteStorage.saveSettings(settings);
  }, [settings]);

  // AutoSave collections whenever changed
  useEffect(() => {
    if (settings.autoSaveEnabled) SuiteStorage.saveWorkbooks(workbooks);
  }, [workbooks, settings.autoSaveEnabled]);
  useEffect(() => {
    if (settings.autoSaveEnabled) SuiteStorage.saveDocs(docs);
  }, [docs, settings.autoSaveEnabled]);
  useEffect(() => {
    if (settings.autoSaveEnabled) SuiteStorage.savePresentations(presentations);
  }, [presentations, settings.autoSaveEnabled]);
  useEffect(() => {
    if (settings.autoSaveEnabled) SuiteStorage.saveDatabases(databases);
  }, [databases, settings.autoSaveEnabled]);
  useEffect(() => {
    if (settings.autoSaveEnabled) SuiteStorage.saveNotes(notes);
  }, [notes, settings.autoSaveEnabled]);

  const manualSaveAll = useCallback(() => {
    SuiteStorage.saveWorkbooks(workbooks);
    SuiteStorage.saveDocs(docs);
    SuiteStorage.savePresentations(presentations);
    SuiteStorage.saveDatabases(databases);
    SuiteStorage.saveNotes(notes);
    showToast('All open files saved locally.');
  }, [workbooks, docs, presentations, databases, notes, showToast]);

  // Global Ctrl+S shortcut
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        manualSaveAll();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [manualSaveAll]);

  // Launch or focus an application window
  const launchApp = useCallback(
    (app: Exclude<AppId, 'home'>, fileId?: string) => {
      let targetFileId = fileId;
      let targetTitle = APP_META[app].name;

      if (app === 'sheet') {
        const wb = workbooks.find((w) => w.id === fileId) || workbooks[0];
        targetFileId = wb.id;
        targetTitle = wb.title;
      } else if (app === 'doc') {
        const d = docs.find((x) => x.id === fileId) || docs[0];
        targetFileId = d.id;
        targetTitle = d.title;
      } else if (app === 'present') {
        const p = presentations.find((x) => x.id === fileId) || presentations[0];
        targetFileId = p.id;
        targetTitle = p.title;
      } else if (app === 'data') {
        const db = databases.find((x) => x.id === fileId) || databases[0];
        targetFileId = db.id;
        targetTitle = db.title;
      } else if (app === 'notes') {
        targetFileId = 'notes_workspace';
        targetTitle = 'IDRISI Notes';
      } else if (app === 'pdf') {
        targetFileId = 'pdf_workspace';
        targetTitle = 'IDRISI PDF';
      }

      const existing = openWindows.find((w) => w.app === app && w.fileId === targetFileId);
      if (existing) {
        setOpenWindows((prev) =>
          prev.map((w) => (w.windowId === existing.windowId ? { ...w, minimized: false, zIndex: topZ + 1 } : w))
        );
        setTopZ((z) => z + 1);
        setActiveView(existing.windowId);
        return;
      }

      const win: OpenWindow = {
        windowId: uid('win'),
        app,
        fileId: targetFileId || uid('file'),
        title: targetTitle,
        minimized: false,
        maximized: false,
        x: 24 + (openWindows.length % 4) * 32,
        y: 20 + (openWindows.length % 4) * 24,
        w: 960,
        h: 620,
        zIndex: topZ + 1,
      };
      setTopZ((z) => z + 1);
      setOpenWindows((prev) => [...prev, win]);
      setActiveView(win.windowId);
    },
    [workbooks, docs, presentations, databases, openWindows, topZ]
  );

  // Create brand new document/file
  const createNewFile = (app: Exclude<AppId, 'home'>) => {
    const now = Date.now();
    if (app === 'sheet') {
      const shId = uid('sh');
      const wb: WorkbookFile = {
        id: uid('wb'),
        title: `Untitled Workbook ${workbooks.length + 1}.xlsx`,
        app: 'sheet',
        updatedAt: now,
        activeSheetId: shId,
        sheets: [{ id: shId, name: 'Sheet1', cells: {}, styles: {}, merges: [], colWidths: {}, condRules: [] }],
      };
      setWorkbooks((prev) => [wb, ...prev]);
      setTimeout(() => launchApp('sheet', wb.id), 0);
    } else if (app === 'doc') {
      const doc: DocFile = {
        id: uid('doc'),
        title: `Untitled Document ${docs.length + 1}.docx`,
        app: 'doc',
        updatedAt: now,
        html: '<h1>Untitled Document</h1><p>Start typing here...</p>',
        pageSize: 'A4',
        orientation: 'portrait',
        margins: 'normal',
        headerText: '',
        footerText: 'IDRISI PACKAGE',
        showPageNumbers: true,
        fontFamily: 'DM Sans',
      };
      setDocs((prev) => [doc, ...prev]);
      setTimeout(() => launchApp('doc', doc.id), 0);
    } else if (app === 'present') {
      const pres: PresentationFile = {
        id: uid('pres'),
        title: `Untitled Presentation ${presentations.length + 1}.pptx`,
        app: 'present',
        updatedAt: now,
        theme: 'navy-gold',
        slides: [
          {
            id: uid('sl'),
            layout: 'title',
            background: '#0B162C',
            transition: 'fade',
            notes: '',
            elements: [
              { id: uid('el'), type: 'heading', x: 8, y: 30, w: 84, h: 18, content: 'Presentation Title', color: '#FFFFFF', fontSize: 42, bold: true, align: 'center' },
              { id: uid('el'), type: 'text', x: 14, y: 54, w: 72, h: 12, content: 'Subtitle · Created with IDRISI PRESENT', color: '#D4AF37', fontSize: 18, align: 'center' },
            ],
          },
        ],
      };
      setPresentations((prev) => [pres, ...prev]);
      setTimeout(() => launchApp('present', pres.id), 0);
    } else if (app === 'data') {
      const db: DatabaseFile = {
        id: uid('db'),
        title: `Database ${databases.length + 1}.sqlite`,
        app: 'data',
        updatedAt: now,
        tables: [
          {
            id: uid('tbl'),
            name: 'records',
            columns: [
              { name: 'id', type: 'INTEGER', primaryKey: true },
              { name: 'title', type: 'TEXT' },
              { name: 'category', type: 'TEXT' },
              { name: 'amount', type: 'REAL' },
            ],
            rows: [{ id: 1, title: 'Sample Entry', category: 'General', amount: 0 }],
          },
        ],
      };
      setDatabases((prev) => [db, ...prev]);
      setTimeout(() => launchApp('data', db.id), 0);
    } else if (app === 'notes') {
      const note: NoteItem = {
        id: uid('note'),
        title: 'New Quick Note',
        folder: 'Work',
        content: '',
        updatedAt: now,
      };
      setNotes((prev) => [note, ...prev]);
      launchApp('notes');
    } else if (app === 'pdf') {
      launchApp('pdf');
    }
  };

  // Global file opener from Home Dashboard
  const handleImportAnyFile = async (file: File) => {
    const ext = file.name.split('.').pop()?.toLowerCase() || '';
    try {
      if (['xlsx', 'xls', 'csv', 'ods'].includes(ext)) {
        const wbRaw = XLSX.read(await file.arrayBuffer(), { type: 'array', cellFormula: true });
        const sheets = wbRaw.SheetNames.map((name) => {
          const ws = wbRaw.Sheets[name];
          const cells: Record<string, string> = {};
          Object.keys(ws).forEach((k) => {
            if (k.startsWith('!')) return;
            const c = ws[k];
            if (c.f) cells[k] = `=${c.f}`;
            else if (c.v !== undefined && c.v !== null) cells[k] = String(c.v);
          });
          return { id: uid('sh'), name, cells, styles: {}, merges: [], colWidths: {}, condRules: [] };
        });
        const newWb: WorkbookFile = {
          id: uid('wb'),
          title: file.name,
          app: 'sheet',
          updatedAt: Date.now(),
          sheets,
          activeSheetId: sheets[0]?.id || '',
        };
        setWorkbooks((prev) => [newWb, ...prev]);
        setTimeout(() => launchApp('sheet', newWb.id), 0);
        showToast(`Opened ${file.name} in IDRISI SHEET`);
      } else if (ext === 'docx' || ext === 'txt') {
        let html = '';
        if (ext === 'docx') {
          const res = await mammoth.convertToHtml({ arrayBuffer: await file.arrayBuffer() });
          html = DOMPurify.sanitize(res.value);
        } else {
          const txt = await file.text();
          html = txt.split('\n').map((l) => `<p>${DOMPurify.sanitize(l || '<br>')}</p>`).join('');
        }
        const newDoc: DocFile = {
          id: uid('doc'),
          title: file.name,
          app: 'doc',
          updatedAt: Date.now(),
          html,
          pageSize: 'A4',
          orientation: 'portrait',
          margins: 'normal',
          headerText: '',
          footerText: 'IDRISI PACKAGE',
          showPageNumbers: true,
          fontFamily: 'DM Sans',
        };
        setDocs((prev) => [newDoc, ...prev]);
        setTimeout(() => launchApp('doc', newDoc.id), 0);
        showToast(`Opened ${file.name} in IDRISI DOC`);
      } else if (ext === 'pptx') {
        const zip = await JSZip.loadAsync(await file.arrayBuffer());
        const slideFiles = Object.keys(zip.files).filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k)).sort();
        const slides: SlideData[] = [];
        for (const path of slideFiles) {
          const xml = await zip.files[path].async('string');
          const texts = Array.from(xml.matchAll(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g)).map((m) => m[1].trim()).filter(Boolean);
          slides.push({
            id: uid('sl'),
            layout: 'content',
            background: '#0B162C',
            transition: 'fade',
            notes: '',
            elements: [
              { id: uid('el'), type: 'heading', x: 6, y: 12, w: 86, h: 14, content: texts[0] || 'Slide', color: '#FFFFFF', fontSize: 30, bold: true, align: 'left' },
              { id: uid('el'), type: 'text', x: 6, y: 30, w: 86, h: 55, content: texts.slice(1).join('\n'), color: '#E2E8F0', fontSize: 16, align: 'left' },
            ],
          });
        }
        const newPres: PresentationFile = {
          id: uid('pres'),
          title: file.name,
          app: 'present',
          updatedAt: Date.now(),
          theme: 'navy-gold',
          slides: slides.length ? slides : SAMPLE_PRESENTATION.slides,
        };
        setPresentations((prev) => [newPres, ...prev]);
        setTimeout(() => launchApp('present', newPres.id), 0);
        showToast(`Opened ${file.name} in IDRISI PRESENT`);
      } else if (ext === 'pdf') {
        setPendingPdfFile(file);
        launchApp('pdf');
      } else if (ext === 'json') {
        SuiteStorage.importFullBackup(await file.text());
        refreshFromStorage();
        showToast('Restored IDRISI PACKAGE backup.');
      } else {
        showToast(`Unsupported file format ".${ext}"`);
      }
    } catch {
      showToast(`Failed to open "${file.name}".`);
    }
  };

  const refreshFromStorage = () => {
    setSettings(SuiteStorage.loadSettings());
    setWorkbooks(SuiteStorage.loadWorkbooks());
    setDocs(SuiteStorage.loadDocs());
    setPresentations(SuiteStorage.loadPresentations());
    setDatabases(SuiteStorage.loadDatabases());
    setNotes(SuiteStorage.loadNotes());
  };

  const closeWindow = (windowId: string) => {
    const next = openWindows.filter((w) => w.windowId !== windowId);
    setOpenWindows(next);
    if (activeView === windowId) {
      setActiveView(next.length ? next[next.length - 1].windowId : 'home');
    }
  };

  const tileWindowsSideBySide = () => {
    if (!openWindows.length) return;
    setMultiWindowMode(true);
    showToast('Arranged open windows side by side.');
  };

  const recents: RecentFileEntry[] = useMemo(() => {
    return [
      ...workbooks.map((w) => ({ id: w.id, title: w.title, app: 'sheet' as const, updatedAt: w.updatedAt, subtitle: `${w.sheets.length} sheet(s)` })),
      ...docs.map((d) => ({ id: d.id, title: d.title, app: 'doc' as const, updatedAt: d.updatedAt, subtitle: `${d.pageSize} · ${d.orientation}` })),
      ...presentations.map((p) => ({ id: p.id, title: p.title, app: 'present' as const, updatedAt: p.updatedAt, subtitle: `${p.slides.length} slides` })),
      ...databases.map((db) => ({ id: db.id, title: db.title, app: 'data' as const, updatedAt: db.updatedAt, subtitle: `${db.tables.length} tables` })),
      ...notes.slice(0, 3).map((n) => ({ id: n.id, title: n.title, app: 'notes' as const, updatedAt: n.updatedAt, subtitle: n.folder })),
    ];
  }, [workbooks, docs, presentations, databases, notes]);

  const handleDeleteRecent = (entry: RecentFileEntry) => {
    if (entry.app === 'sheet' && workbooks.length > 1) setWorkbooks((prev) => prev.filter((x) => x.id !== entry.id));
    else if (entry.app === 'doc' && docs.length > 1) setDocs((prev) => prev.filter((x) => x.id !== entry.id));
    else if (entry.app === 'present' && presentations.length > 1) setPresentations((prev) => prev.filter((x) => x.id !== entry.id));
    else if (entry.app === 'data' && databases.length > 1) setDatabases((prev) => prev.filter((x) => x.id !== entry.id));
    else if (entry.app === 'notes') setNotes((prev) => prev.filter((x) => x.id !== entry.id));
    else {
      showToast('Keep at least one starter file in each application.');
      return;
    }
    setOpenWindows((prev) => prev.filter((w) => w.fileId !== entry.id));
    showToast(`Deleted ${entry.title}`);
  };

  const activeWindowObj = openWindows.find((w) => w.windowId === activeView);
  const activeAppId: AppId = activeView === 'home' ? 'home' : activeWindowObj?.app || 'home';

  const renderAppContent = (win: OpenWindow) => {
    if (win.app === 'sheet') {
      const wb = workbooks.find((x) => x.id === win.fileId) || workbooks[0];
      if (!wb) return null;
      return (
        <IdrisiSheet
          workbook={wb}
          onUpdate={(next) => {
            setWorkbooks((prev) => prev.map((x) => (x.id === next.id ? next : x)));
            setOpenWindows((prev) => prev.map((w) => (w.windowId === win.windowId ? { ...w, title: next.title } : w)));
          }}
          onContextChange={setAiContext}
          onRegisterInsert={(fn) => {
            if (activeView === win.windowId) aiInsertRef.current = fn;
          }}
          onToast={showToast}
        />
      );
    }
    if (win.app === 'doc') {
      const doc = docs.find((x) => x.id === win.fileId) || docs[0];
      if (!doc) return null;
      return (
        <IdrisiDoc
          doc={doc}
          onUpdate={(next) => {
            setDocs((prev) => prev.map((x) => (x.id === next.id ? next : x)));
            setOpenWindows((prev) => prev.map((w) => (w.windowId === win.windowId ? { ...w, title: next.title } : w)));
          }}
          onContextChange={setAiContext}
          onRegisterInsert={(fn) => {
            if (activeView === win.windowId) aiInsertRef.current = fn;
          }}
          onToast={showToast}
        />
      );
    }
    if (win.app === 'present') {
      const deck = presentations.find((x) => x.id === win.fileId) || presentations[0];
      if (!deck) return null;
      return (
        <IdrisiPresent
          deck={deck}
          onUpdate={(next) => {
            setPresentations((prev) => prev.map((x) => (x.id === next.id ? next : x)));
            setOpenWindows((prev) => prev.map((w) => (w.windowId === win.windowId ? { ...w, title: next.title } : w)));
          }}
          onContextChange={setAiContext}
          onRegisterDeckBuilder={(fn) => {
            if (activeView === win.windowId) deckBuilderRef.current = fn;
          }}
          onToast={showToast}
        />
      );
    }
    if (win.app === 'data') {
      const db = databases.find((x) => x.id === win.fileId) || databases[0];
      if (!db) return null;
      return (
        <IdrisiData
          db={db}
          onUpdate={(next) => {
            setDatabases((prev) => prev.map((x) => (x.id === next.id ? next : x)));
          }}
          onContextChange={setAiContext}
          onToast={showToast}
        />
      );
    }
    if (win.app === 'pdf') {
      return <IdrisiPdf onContextChange={setAiContext} onToast={showToast} initialFile={pendingPdfFile} />;
    }
    return (
      <IdrisiNotes
        notes={notes}
        onUpdate={setNotes}
        onContextChange={setAiContext}
        onRegisterInsert={(fn) => {
          if (activeView === win.windowId) aiInsertRef.current = fn;
        }}
        onToast={showToast}
      />
    );
  };

  return (
    <div className="h-screen w-screen flex flex-col overflow-hidden">
      {/* Top Desktop Title Bar (3-zone Fluent chrome) */}
      <header className="no-print h-11 px-3 idrisi-chrome border-b idrisi-border flex items-center justify-between gap-4 shrink-0 text-white z-40">
        {/* Left: Brand & Quick Access */}
        <div className="flex items-center gap-3 min-w-0">
          <button
            type="button"
            onClick={() => setActiveView('home')}
            className="flex items-center gap-2 shrink-0 hover:opacity-90 transition-opacity"
          >
            <IdrisiLogoMark className="w-6 h-6" />
            <span className="text-sm font-bold font-display tracking-wide whitespace-nowrap text-white">
              IDRISI PACKAGE
            </span>
          </button>

          <div className="h-4 w-px bg-white/15 shrink-0 hidden sm:block" />

          <button
            type="button"
            onClick={manualSaveAll}
            title="Save All (Ctrl+S)"
            className="hidden sm:inline-flex items-center gap-1 px-2 py-1 rounded text-xs text-slate-300 hover:text-white hover:bg-white/10 whitespace-nowrap"
          >
            <Save className="w-3.5 h-3.5" />
            Save
          </button>

          {openWindows.length > 1 && (
            <button
              type="button"
              onClick={() => (multiWindowMode ? setMultiWindowMode(false) : tileWindowsSideBySide())}
              title="Arrange windows side-by-side"
              className={`hidden md:inline-flex items-center gap-1 px-2 py-1 rounded text-xs whitespace-nowrap transition-colors ${
                multiWindowMode ? 'bg-[#D4AF37]/25 text-[#F5E0A3]' : 'text-slate-300 hover:text-white hover:bg-white/10'
              }`}
            >
              <LayoutGrid className="w-3.5 h-3.5" />
              {multiWindowMode ? 'Single View' : 'Split View'}
            </button>
          )}
        </div>

        {/* Center: Open Document Window Tabs */}
        <div className="flex-1 flex items-center gap-1 overflow-x-auto min-w-0 justify-start px-2">
          {openWindows.map((win) => (
            <div
              key={win.windowId}
              onClick={() => {
                setActiveView(win.windowId);
                setOpenWindows((prev) =>
                  prev.map((w) => (w.windowId === win.windowId ? { ...w, minimized: false, zIndex: topZ + 1 } : w))
                );
                setTopZ((z) => z + 1);
              }}
              className={`group flex items-center gap-1.5 px-2.5 py-1 rounded text-xs cursor-pointer max-w-[190px] transition-colors shrink-0 ${
                activeView === win.windowId
                  ? 'bg-white/15 text-white border border-[#D4AF37]/50'
                  : 'text-slate-300 hover:bg-white/10 hover:text-white border border-transparent'
              }`}
            >
              <AppBrandIcon app={win.app} size={15} className="shrink-0" />
              <span className="truncate">{win.title}</span>
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  closeWindow(win.windowId);
                }}
                aria-label={`Close ${win.title}`}
                className="opacity-60 hover:opacity-100 hover:text-red-300"
              >
                <X className="w-3 h-3" />
              </button>
            </div>
          ))}
        </div>

        {/* Right: Utilities */}
        <div className="flex items-center gap-1.5 shrink-0">
          {deferredPrompt && (
            <button
              type="button"
              onClick={handleInstallPwa}
              className="hidden sm:inline-flex items-center gap-1 px-2.5 py-1 rounded text-xs font-medium bg-white/10 hover:bg-white/20 text-[#F5E0A3] whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              Install
            </button>
          )}
          <button
            type="button"
            onClick={() => setSettings((s) => ({ ...s, theme: s.theme === 'light' ? 'dark' : 'light' }))}
            title="Toggle Light / Dark Theme"
            className="p-1.5 rounded text-slate-300 hover:text-white hover:bg-white/10"
          >
            {settings.theme === 'light' ? <Moon className="w-4 h-4" /> : <Sun className="w-4 h-4" />}
          </button>
          <button
            type="button"
            onClick={() => {
              setSettingsTab('theme');
              setSettingsOpen(true);
            }}
            title="Theme Studio & Settings"
            className="p-1.5 rounded text-slate-300 hover:text-white hover:bg-white/10"
          >
            <Settings className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => setAiOpen((v) => !v)}
            className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded text-xs font-semibold transition-colors whitespace-nowrap ${
              aiOpen ? 'idrisi-accent-bg' : 'bg-[#D4AF37]/20 text-[#F5E0A3] hover:bg-[#D4AF37]/30'
            }`}
          >
            <Bot className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">Assistant</span>
          </button>
        </div>
      </header>

      {/* Main Shell: App Rail + Workspace Viewport + AI Assistant */}
      <div className="flex-1 flex min-h-0 overflow-hidden">
        {/* Left Microsoft 365-Style App Launcher Rail */}
        <nav
          aria-label="IDRISI Applications"
          className="no-print w-14 shrink-0 idrisi-chrome border-r idrisi-border flex flex-col items-center py-2.5 gap-1.5"
        >
          <button
            type="button"
            onClick={() => setActiveView('home')}
            title="IDRISI Home"
            className={`w-10 h-10 rounded flex items-center justify-center transition-colors ${
              activeView === 'home'
                ? 'bg-[#D4AF37]/20 text-[#F5E0A3] ring-1 ring-[#D4AF37]/50'
                : 'text-slate-300 hover:bg-white/10 hover:text-white'
            }`}
          >
            <Home className="w-5 h-5" />
          </button>

          <div className="w-7 h-px bg-white/10 my-1" />

          {(['sheet', 'doc', 'present', 'data', 'pdf', 'notes'] as Exclude<AppId, 'home'>[]).map((appId) => {
            const isActive = activeWindowObj?.app === appId && activeView !== 'home';
            return (
              <button
                key={appId}
                type="button"
                onClick={() => launchApp(appId)}
                title={APP_META[appId].name}
                className={`w-10 h-10 rounded flex items-center justify-center transition-all ${
                  isActive ? 'bg-white/15 ring-1 ring-[#D4AF37]/70 scale-105' : 'opacity-85 hover:opacity-100 hover:bg-white/10'
                }`}
              >
                <AppBrandIcon app={appId} size={26} />
              </button>
            );
          })}

          <div className="mt-auto">
            <button
              type="button"
              onClick={() => {
                setSettingsTab('theme');
                setSettingsOpen(true);
              }}
              title="Settings & Theme Studio"
              className="w-10 h-10 rounded flex items-center justify-center text-slate-300 hover:text-white hover:bg-white/10"
            >
              <Settings className="w-4 h-4" />
            </button>
          </div>
        </nav>

        {/* Active Content Area */}
        <main className="flex-1 min-w-0 h-full overflow-hidden relative">
          {activeView === 'home' || openWindows.length === 0 ? (
            <HomeDashboard
              recents={recents}
              onLaunchApp={launchApp}
              onCreateNew={createNewFile}
              onDeleteRecent={handleDeleteRecent}
              onImportAnyFile={handleImportAnyFile}
              onOpenSettings={(tab = 'theme') => {
                setSettingsTab(tab);
                setSettingsOpen(true);
              }}
              onToggleAi={() => setAiOpen((v) => !v)}
              canInstallPwa={Boolean(deferredPrompt)}
              onInstallPwa={handleInstallPwa}
            />
          ) : multiWindowMode && openWindows.filter((w) => !w.minimized).length > 1 ? (
            <div className="h-full grid grid-cols-1 xl:grid-cols-2 gap-2 p-2 overflow-hidden">
              {openWindows
                .filter((w) => !w.minimized)
                .map((win) => (
                  <section
                    key={win.windowId}
                    onClick={() => setActiveView(win.windowId)}
                    className={`flex flex-col rounded border overflow-hidden min-h-0 ${
                      activeView === win.windowId ? 'border-[#D4AF37]' : 'idrisi-border'
                    }`}
                  >
                    <div className="no-print h-8 px-2.5 idrisi-chrome flex items-center justify-between text-xs text-white shrink-0">
                      <div className="flex items-center gap-2 min-w-0">
                        <AppBrandIcon app={win.app} size={16} />
                        <span className="truncate font-medium">{win.title}</span>
                      </div>
                      <div className="flex items-center gap-1 shrink-0">
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            setOpenWindows((prev) =>
                              prev.map((w) => (w.windowId === win.windowId ? { ...w, minimized: true } : w))
                            );
                          }}
                          title="Minimize window"
                          className="p-1 hover:bg-white/10 rounded"
                        >
                          <Minus className="w-3 h-3" />
                        </button>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            setMultiWindowMode(false);
                            setActiveView(win.windowId);
                          }}
                          title="Maximize window"
                          className="p-1 hover:bg-white/10 rounded"
                        >
                          <Maximize2 className="w-3 h-3" />
                        </button>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            closeWindow(win.windowId);
                          }}
                          title="Close window"
                          className="p-1 hover:bg-red-500/40 rounded"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </div>
                    </div>
                    <div className="flex-1 min-h-0 overflow-hidden">{renderAppContent(win)}</div>
                  </section>
                ))}
            </div>
          ) : (
            <div className="h-full flex flex-col">
              {openWindows.length > 0 && activeWindowObj && (
                <div className="h-full flex flex-col min-h-0">
                  {multiWindowMode && (
                    <div className="no-print px-3 py-1 idrisi-surface-alt border-b idrisi-border flex items-center justify-end text-xs">
                      <button
                        type="button"
                        onClick={() => setMultiWindowMode(false)}
                        className="inline-flex items-center gap-1 idrisi-accent-text hover:underline"
                      >
                        <Minimize2 className="w-3 h-3" /> Exit Split View
                      </button>
                    </div>
                  )}
                  <div className="flex-1 min-h-0">{renderAppContent(activeWindowObj)}</div>
                </div>
              )}
            </div>
          )}
        </main>

        {/* Integrated IDRISI AI Assistant Panel */}
        <AIAssistantPanel
          open={aiOpen}
          onClose={() => setAiOpen(false)}
          activeApp={activeAppId}
          activeContext={aiContext}
          onInsertText={
            activeAppId === 'sheet' || activeAppId === 'doc' || activeAppId === 'notes'
              ? (text) => aiInsertRef.current?.(text)
              : undefined
          }
          onGenerateSlides={
            activeAppId === 'present'
              ? (deck) => deckBuilderRef.current?.(deck)
              : undefined
          }
        />
      </div>

      {/* Modals */}
      <SettingsModal
        open={settingsOpen}
        initialTab={settingsTab}
        settings={settings}
        onChange={setSettings}
        onClose={() => setSettingsOpen(false)}
        onRestored={refreshFromStorage}
        onInstallPwa={handleInstallPwa}
        canInstallPwa={Boolean(deferredPrompt)}
      />

      {/* Non-intrusive Toast */}
      {toast && (
        <div
          role="status"
          className="no-print fixed bottom-10 left-1/2 -translate-x-1/2 z-[90] px-4 py-2 rounded border border-[#D4AF37]/50 idrisi-chrome text-white text-xs font-medium shadow-xl"
        >
          {toast}
        </div>
      )}
    </div>
  );
}
