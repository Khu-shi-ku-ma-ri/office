import {
  DatabaseFile,
  DocFile,
  NoteItem,
  PdfFileRecord,
  PresentationFile,
  SuiteSettings,
  WorkbookFile,
} from '../types/office';

const STORAGE_KEYS = {
  settings: 'idrisi_settings_v1',
  workbooks: 'idrisi_workbooks_v1',
  docs: 'idrisi_docs_v1',
  presentations: 'idrisi_presentations_v1',
  databases: 'idrisi_databases_v1',
  pdfs: 'idrisi_pdfs_v1',
  notes: 'idrisi_notes_v1',
};

export const DEFAULT_SETTINGS: SuiteSettings = {
  theme: 'dark',
  accentColor: '#D4AF37',
  uiFont: 'DM Sans',
  language: 'English',
  autoSaveEnabled: true,
  autoSaveIntervalSec: 15,
  defaultLocation: 'Local Suite Vault (Browser Storage)',
  autoBackup: true,
  showRibbonLabels: true,
};

function readJson<T>(key: string, fallback: T): T {
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return fallback;
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

function writeJson<T>(key: string, value: T): boolean {
  try {
    localStorage.setItem(key, JSON.stringify(value));
    return true;
  } catch {
    return false;
  }
}

export const SuiteStorage = {
  loadSettings: () => ({ ...DEFAULT_SETTINGS, ...readJson<Partial<SuiteSettings>>(STORAGE_KEYS.settings, {}) }),
  saveSettings: (s: SuiteSettings) => writeJson(STORAGE_KEYS.settings, s),

  loadWorkbooks: () => readJson<WorkbookFile[]>(STORAGE_KEYS.workbooks, []),
  saveWorkbooks: (w: WorkbookFile[]) => writeJson(STORAGE_KEYS.workbooks, w),

  loadDocs: () => readJson<DocFile[]>(STORAGE_KEYS.docs, []),
  saveDocs: (d: DocFile[]) => writeJson(STORAGE_KEYS.docs, d),

  loadPresentations: () => readJson<PresentationFile[]>(STORAGE_KEYS.presentations, []),
  savePresentations: (p: PresentationFile[]) => writeJson(STORAGE_KEYS.presentations, p),

  loadDatabases: () => readJson<DatabaseFile[]>(STORAGE_KEYS.databases, []),
  saveDatabases: (d: DatabaseFile[]) => writeJson(STORAGE_KEYS.databases, d),

  loadPdfs: () => readJson<PdfFileRecord[]>(STORAGE_KEYS.pdfs, []),
  savePdfs: (p: PdfFileRecord[]) => writeJson(STORAGE_KEYS.pdfs, p),

  loadNotes: () => readJson<NoteItem[]>(STORAGE_KEYS.notes, []),
  saveNotes: (n: NoteItem[]) => writeJson(STORAGE_KEYS.notes, n),

  exportFullBackup: () => {
    const payload = {
      suite: 'IDRISI PACKAGE',
      exportedAt: new Date().toISOString(),
      settings: SuiteStorage.loadSettings(),
      workbooks: SuiteStorage.loadWorkbooks(),
      docs: SuiteStorage.loadDocs(),
      presentations: SuiteStorage.loadPresentations(),
      databases: SuiteStorage.loadDatabases(),
      notes: SuiteStorage.loadNotes(),
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `IDRISI_PACKAGE_Backup_${new Date().toISOString().slice(0, 10)}.json`;
    a.click();
    URL.revokeObjectURL(url);
  },

  importFullBackup: (rawJson: string) => {
    const data = JSON.parse(rawJson);
    if (!data || typeof data !== 'object' || data.suite !== 'IDRISI PACKAGE') {
      throw new Error('Invalid IDRISI PACKAGE backup file.');
    }
    if (data.settings) SuiteStorage.saveSettings({ ...DEFAULT_SETTINGS, ...data.settings });
    if (Array.isArray(data.workbooks)) SuiteStorage.saveWorkbooks(data.workbooks);
    if (Array.isArray(data.docs)) SuiteStorage.saveDocs(data.docs);
    if (Array.isArray(data.presentations)) SuiteStorage.savePresentations(data.presentations);
    if (Array.isArray(data.databases)) SuiteStorage.saveDatabases(data.databases);
    if (Array.isArray(data.notes)) SuiteStorage.saveNotes(data.notes);
  },
};

export function formatRelativeTime(ts: number): string {
  const diff = Math.max(0, Date.now() - ts);
  const mins = Math.floor(diff / 60000);
  if (mins < 1) return 'Just now';
  if (mins < 60) return `${mins}m ago`;
  const hrs = Math.floor(mins / 60);
  if (hrs < 24) return `${hrs}h ago`;
  const days = Math.floor(hrs / 24);
  if (days < 7) return `${days}d ago`;
  return new Date(ts).toLocaleDateString();
}

export function uid(prefix: string): string {
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`;
}
