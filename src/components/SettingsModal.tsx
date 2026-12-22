import React, { useEffect, useRef, useState } from 'react';
import { X, Download, Upload, Monitor, HelpCircle, Palette, ShieldCheck, Info } from 'lucide-react';
import { SuiteSettings, ThemeMode } from '../types/office';
import { SuiteStorage } from '../lib/storage';
import { IdrisiLogoMark } from './BrandIcons';

interface SettingsModalProps {
  open: boolean;
  initialTab?: 'theme' | 'storage' | 'desktop' | 'help' | 'about';
  settings: SuiteSettings;
  onChange: (next: SuiteSettings) => void;
  onClose: () => void;
  onRestored: () => void;
  onInstallPwa?: () => void;
  canInstallPwa?: boolean;
}

const ACCENT_PRESETS = ['#D4AF37', '#C59B27', '#3B82F6', '#10B981', '#F97316', '#E11D48'];

export const SettingsModal: React.FC<SettingsModalProps> = ({
  open,
  initialTab = 'theme',
  settings,
  onChange,
  onClose,
  onRestored,
  onInstallPwa,
  canInstallPwa,
}) => {
  const [tab, setTab] = useState<'theme' | 'storage' | 'desktop' | 'help' | 'about'>(initialTab);
  const [notice, setNotice] = useState<string | null>(null);
  const restoreRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (open) {
      setTab(initialTab);
      setNotice(null);
    }
  }, [open, initialTab]);

  if (!open) return null;

  const update = <K extends keyof SuiteSettings>(key: K, val: SuiteSettings[K]) => {
    onChange({ ...settings, [key]: val });
  };

  const handleRestoreFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const raw = await file.text();
      SuiteStorage.importFullBackup(raw);
      setNotice('Backup restored successfully. Workspace refreshed.');
      onRestored();
    } catch (err) {
      setNotice(err instanceof Error ? err.message : 'Failed to restore backup file.');
    }
    e.target.value = '';
  };

  const themes: { id: ThemeMode; label: string; swatch: string; desc: string }[] = [
    { id: 'dark', label: 'Dark Navy & Gold', swatch: '#0B162C', desc: 'Signature executive suite look' },
    { id: 'light', label: 'Light Daylight', swatch: '#EEF1F6', desc: 'Bright high-contrast workspace' },
    { id: 'blue', label: 'Royal Cobalt', swatch: '#0F2242', desc: 'Deep maritime blue accent' },
    { id: 'gold', label: 'Obsidian Gold', swatch: '#1B1711', desc: 'Warm dark espresso & brass' },
  ];

  const downloadDesktopKitFile = (filename: string, content: string) => {
    const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.click();
    URL.revokeObjectURL(url);
  };

  const pyLauncherCode = `"""IDRISI PACKAGE — Windows Desktop Launcher (PySide6 + SQLite)"""
import sys
import os
from pathlib import Path
from PySide6.QtWidgets import QApplication, QMainWindow
from PySide6.QtCore import QUrl
from PySide6.QtWebEngineWidgets import QWebEngineView

APP_TITLE = "IDRISI PACKAGE — Your Complete Office Productivity Suite"

class IdrisiWindow(QMainWindow):
    def __init__(self, url: str):
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        self.resize(1440, 900)
        view = QWebEngineView(self)
        view.load(QUrl(url))
        self.setCentralWidget(view)

if __name__ == "__main__":
    app = QApplication(sys.argv)
    dist_index = Path(__file__).parent.parent / "dist" / "index.html"
    target = os.environ.get("IDRISI_URL", dist_index.as_uri() if dist_index.exists() else "http://localhost:3000")
    win = IdrisiWindow(target)
    win.show()
    sys.exit(app.exec())
`;

  const requirementsTxt = `PySide6>=6.7.0
openpyxl>=3.1.2
python-docx>=1.1.0
python-pptx>=0.6.23
pypdf>=4.2.0
pyinstaller>=6.6.0
`;

  const innoSetupScript = `; Inno Setup Script for IDRISI PACKAGE Windows Installer
[Setup]
AppName=IDRISI PACKAGE
AppVersion=1.0.0
AppPublisher=IDRISI
DefaultDirName={autopf}\\IDRISI PACKAGE
DefaultGroupName=IDRISI PACKAGE
OutputBaseFilename=IDRISI_PACKAGE_Setup
Compression=lzma
SolidCompression=yes

[Files]
Source: "dist\\IDRISI PACKAGE.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\\IDRISI PACKAGE"; Filename: "{app}\\IDRISI PACKAGE.exe"
Name: "{autodesktop}\\IDRISI PACKAGE"; Filename: "{app}\\IDRISI PACKAGE.exe"
`;

  return (
    <div className="fixed inset-0 z-50 bg-black/60 flex items-center justify-center p-4" role="dialog" aria-modal="true" aria-label="IDRISI Settings and Theme Studio">
      <div className="w-full max-w-3xl h-[600px] max-h-[90vh] idrisi-surface border idrisi-border rounded-lg shadow-2xl flex overflow-hidden">
        {/* Sidebar */}
        <nav className="w-52 shrink-0 idrisi-chrome border-r idrisi-border p-3 flex flex-col gap-1 text-slate-200">
          <div className="flex items-center gap-2.5 px-2.5 py-2 mb-2">
            <IdrisiLogoMark className="w-6 h-6 shrink-0" />
            <span className="text-sm font-semibold font-display text-white">Theme Studio</span>
          </div>
          {[
            { id: 'theme', label: 'Appearance', icon: Palette },
            { id: 'storage', label: 'AutoSave & Backup', icon: ShieldCheck },
            { id: 'desktop', label: 'Desktop & PWA', icon: Monitor },
            { id: 'help', label: 'Help & Shortcuts', icon: HelpCircle },
            { id: 'about', label: 'About IDRISI', icon: Info },
          ].map(({ id, label, icon: Icon }) => (
            <button
              key={id}
              type="button"
              onClick={() => {
                setTab(id as typeof tab);
                setNotice(null);
              }}
              className={`flex items-center gap-2.5 px-3 py-2 rounded text-xs font-medium text-left transition-colors whitespace-nowrap ${
                tab === id
                  ? 'bg-[#D4AF37]/20 text-[#F5E0A3]'
                  : 'text-slate-300 hover:bg-white/10 hover:text-white'
              }`}
            >
              <Icon className="w-4 h-4 shrink-0" />
              {label}
            </button>
          ))}
        </nav>

        {/* Body */}
        <div className="flex-1 flex flex-col min-w-0">
          <div className="h-12 px-5 border-b idrisi-border flex items-center justify-between">
            <h2 className="text-base font-semibold font-display">
              {tab === 'theme' && 'Appearance & Theme Studio'}
              {tab === 'storage' && 'AutoSave, Storage & Backup'}
              {tab === 'desktop' && 'Desktop Installer & Web Deployment'}
              {tab === 'help' && 'Help, Support & Keyboard Shortcuts'}
              {tab === 'about' && 'About IDRISI PACKAGE'}
            </h2>
            <button type="button" onClick={onClose} className="p-1.5 rounded hover:bg-white/10 transition-colors" aria-label="Close Settings">
              <X className="w-4 h-4" />
            </button>
          </div>

          <div className="flex-1 overflow-y-auto p-5 space-y-5 text-sm">
            {notice && (
              <div className="px-3.5 py-2 rounded border border-[#D4AF37]/40 idrisi-accent-soft text-xs font-medium">
                {notice}
              </div>
            )}

            {tab === 'theme' && (
              <>
                <div className="space-y-2.5">
                  <label className="block text-xs font-semibold idrisi-muted">Color Theme</label>
                  <div className="grid grid-cols-2 gap-3">
                    {themes.map((t) => (
                      <button
                        key={t.id}
                        type="button"
                        onClick={() => update('theme', t.id)}
                        className={`p-3 rounded border text-left transition-colors ${
                          settings.theme === t.id
                            ? 'border-[#D4AF37] idrisi-accent-soft'
                            : 'idrisi-border idrisi-surface-alt hover:border-[#D4AF37]/50'
                        }`}
                      >
                        <div className="flex items-center gap-2.5 mb-1">
                          <span
                            className="w-4 h-4 rounded border border-white/30 shrink-0"
                            style={{ backgroundColor: t.swatch }}
                          />
                          <span className="text-xs font-semibold">{t.label}</span>
                        </div>
                        <p className="text-[11px] idrisi-muted">{t.desc}</p>
                      </button>
                    ))}
                  </div>
                </div>

                <div className="space-y-2.5">
                  <label className="block text-xs font-semibold idrisi-muted">Custom Accent Color</label>
                  <div className="flex items-center gap-2.5 flex-wrap">
                    {ACCENT_PRESETS.map((hex) => (
                      <button
                        key={hex}
                        type="button"
                        onClick={() => update('accentColor', hex)}
                        aria-label={`Set accent color ${hex}`}
                        className={`w-7 h-7 rounded border-2 transition-transform ${
                          settings.accentColor.toLowerCase() === hex.toLowerCase()
                            ? 'border-white scale-110'
                            : 'border-transparent'
                        }`}
                        style={{ backgroundColor: hex }}
                      />
                    ))}
                    <input
                      type="color"
                      value={settings.accentColor}
                      onChange={(e) => update('accentColor', e.target.value)}
                      className="w-8 h-7 rounded cursor-pointer border idrisi-border bg-transparent"
                      title="Pick custom accent color"
                    />
                  </div>
                </div>

                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1.5">
                    <label className="block text-xs font-semibold idrisi-muted">Interface Font</label>
                    <select
                      value={settings.uiFont}
                      onChange={(e) => update('uiFont', e.target.value as SuiteSettings['uiFont'])}
                      className="w-full px-3 py-2 text-xs rounded border idrisi-border idrisi-surface-alt"
                    >
                      <option value="DM Sans">DM Sans (Default)</option>
                      <option value="Plus Jakarta Sans">Plus Jakarta Sans</option>
                      <option value="System">System UI</option>
                    </select>
                  </div>
                  <div className="space-y-1.5">
                    <label className="block text-xs font-semibold idrisi-muted">Language</label>
                    <select
                      value={settings.language}
                      onChange={(e) => update('language', e.target.value as SuiteSettings['language'])}
                      className="w-full px-3 py-2 text-xs rounded border idrisi-border idrisi-surface-alt"
                    >
                      <option value="English">English</option>
                      <option value="Arabic">العربية (Arabic)</option>
                      <option value="French">Français</option>
                      <option value="Spanish">Español</option>
                      <option value="Hindi">हिन्दी</option>
                    </select>
                  </div>
                </div>

                <label className="flex items-center justify-between pt-2 border-t idrisi-border cursor-pointer">
                  <div>
                    <div className="text-xs font-semibold">Show text labels in Ribbon toolbar</div>
                    <div className="text-[11px] idrisi-muted">Keep command captions visible under toolbar icons</div>
                  </div>
                  <input
                    type="checkbox"
                    checked={settings.showRibbonLabels}
                    onChange={(e) => update('showRibbonLabels', e.target.checked)}
                    className="accent-[#D4AF37] w-4 h-4"
                  />
                </label>
              </>
            )}

            {tab === 'storage' && (
              <>
                <div className="space-y-3">
                  <label className="flex items-center justify-between cursor-pointer">
                    <div>
                      <div className="text-xs font-semibold">Enable AutoSave</div>
                      <div className="text-[11px] idrisi-muted">Automatically persist edits across all six applications</div>
                    </div>
                    <input
                      type="checkbox"
                      checked={settings.autoSaveEnabled}
                      onChange={(e) => update('autoSaveEnabled', e.target.checked)}
                      className="accent-[#D4AF37] w-4 h-4"
                    />
                  </label>

                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-1.5">
                      <label className="block text-xs font-semibold idrisi-muted">AutoSave Interval (seconds)</label>
                      <input
                        type="number"
                        min={5}
                        max={300}
                        value={settings.autoSaveIntervalSec}
                        onChange={(e) => update('autoSaveIntervalSec', Math.max(5, Number(e.target.value) || 15))}
                        className="w-full px-3 py-2 text-xs rounded border idrisi-border idrisi-surface-alt tabular-nums"
                      />
                    </div>
                    <div className="space-y-1.5">
                      <label className="block text-xs font-semibold idrisi-muted">Default Storage Location</label>
                      <input
                        type="text"
                        value={settings.defaultLocation}
                        onChange={(e) => update('defaultLocation', e.target.value)}
                        className="w-full px-3 py-2 text-xs rounded border idrisi-border idrisi-surface-alt"
                      />
                    </div>
                  </div>
                </div>

                <div className="pt-4 border-t idrisi-border space-y-3">
                  <h3 className="text-xs font-semibold">Suite Backup & Restore</h3>
                  <p className="text-xs idrisi-muted">
                    Download a full snapshot containing all spreadsheets, documents, presentations, databases, notes, and theme preferences.
                  </p>
                  <div className="flex flex-wrap gap-2.5">
                    <button
                      type="button"
                      onClick={() => {
                        SuiteStorage.exportFullBackup();
                        setNotice('Full suite backup downloaded.');
                      }}
                      className="inline-flex items-center gap-2 px-3.5 py-2 rounded text-xs font-semibold idrisi-accent-bg"
                    >
                      <Download className="w-3.5 h-3.5" />
                      Download Backup (.json)
                    </button>
                    <button
                      type="button"
                      onClick={() => restoreRef.current?.click()}
                      className="inline-flex items-center gap-2 px-3.5 py-2 rounded text-xs font-medium border idrisi-border idrisi-surface-alt hover:border-[#D4AF37]/60"
                    >
                      <Upload className="w-3.5 h-3.5" />
                      Restore from Backup
                    </button>
                    <input
                      ref={restoreRef}
                      type="file"
                      accept=".json"
                      onChange={handleRestoreFile}
                      className="hidden"
                    />
                  </div>
                </div>
              </>
            )}

            {tab === 'desktop' && (
              <div className="space-y-4">
                {canInstallPwa && onInstallPwa && (
                  <div className="p-3.5 rounded border border-[#D4AF37]/40 idrisi-accent-soft flex items-center justify-between gap-3">
                    <div>
                      <div className="text-xs font-semibold">Install IDRISI PACKAGE as a Standalone App</div>
                      <div className="text-[11px] idrisi-muted">Runs directly from your desktop or dock with offline caching.</div>
                    </div>
                    <button
                      type="button"
                      onClick={onInstallPwa}
                      className="px-3.5 py-2 text-xs font-semibold rounded idrisi-accent-bg whitespace-nowrap shrink-0"
                    >
                      Install App
                    </button>
                  </div>
                )}

                <div className="space-y-2">
                  <h3 className="text-xs font-semibold">Windows Desktop Packaging Kit</h3>
                  <p className="text-xs idrisi-muted leading-relaxed">
                    Download ready-to-build PySide6 desktop wrapper, Python requirements, and Inno Setup installer scripts for Windows 10/11 EXE packaging.
                  </p>
                  <div className="flex flex-wrap gap-2">
                    <button
                      type="button"
                      onClick={() => downloadDesktopKitFile('main.py', pyLauncherCode)}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded text-xs border idrisi-border idrisi-surface-alt hover:border-[#D4AF37]"
                    >
                      <Download className="w-3.5 h-3.5" />
                      desktop/main.py
                    </button>
                    <button
                      type="button"
                      onClick={() => downloadDesktopKitFile('requirements.txt', requirementsTxt)}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded text-xs border idrisi-border idrisi-surface-alt hover:border-[#D4AF37]"
                    >
                      <Download className="w-3.5 h-3.5" />
                      backend/requirements.txt
                    </button>
                    <button
                      type="button"
                      onClick={() => downloadDesktopKitFile('idrisi_installer.iss', innoSetupScript)}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded text-xs border idrisi-border idrisi-surface-alt hover:border-[#D4AF37]"
                    >
                      <Download className="w-3.5 h-3.5" />
                      idrisi_installer.iss
                    </button>
                  </div>
                </div>

                <div className="p-3.5 rounded border idrisi-border idrisi-surface-alt space-y-1.5">
                  <div className="text-xs font-semibold">Netlify Frontend & Build Commands</div>
                  <pre className="text-[11px] font-mono idrisi-muted overflow-x-auto leading-relaxed">
{`# Web Build (Netlify static publish directory: dist/)
npm run build

# Windows EXE Build (PyInstaller)
pyinstaller --windowed --onefile --name "IDRISI PACKAGE" desktop/main.py

# Note: AI Assistant endpoints (/api/ai/*) require a Node/Express
# server or serverless function environment with GEMINI_API_KEY set.`}
                  </pre>
                </div>
              </div>
            )}

            {tab === 'help' && (
              <div className="space-y-4">
                <div>
                  <h3 className="text-xs font-semibold mb-2">Keyboard Shortcuts</h3>
                  <div className="divide-y idrisi-border border idrisi-border rounded overflow-hidden">
                    {[
                      ['Ctrl + S', 'Save active file to local suite storage'],
                      ['Ctrl + Z / Ctrl + Y', 'Undo / Redo edit in Sheet or Doc'],
                      ['Ctrl + P', 'Print or export active view to PDF'],
                      ['Ctrl + B / I / U', 'Bold, Italic, or Underline text'],
                      ['F5', 'Launch fullscreen slideshow in IDRISI PRESENT'],
                      ['Esc', 'Exit slideshow or close open dialog'],
                    ].map(([keys, desc]) => (
                      <div key={keys} className="px-3 py-2 flex items-center justify-between text-xs idrisi-surface-alt">
                        <span className="font-mono font-medium idrisi-accent-text">{keys}</span>
                        <span className="idrisi-muted">{desc}</span>
                      </div>
                    ))}
                  </div>
                </div>
                <div className="space-y-1.5">
                  <h3 className="text-xs font-semibold">File Format Compatibility</h3>
                  <p className="text-xs idrisi-muted leading-relaxed">
                    IDRISI SHEET reads and writes XLSX, XLS, CSV, and ODS. IDRISI DOC opens and exports DOCX, TXT, and PDF. IDRISI PRESENT imports text/notes from PPTX and exports formatted PPTX and PDF. IDRISI DATA manages multi-table records with CSV, XLSX, and SQLite SQL export. IDRISI PDF views, searches, rotates, merges, splits, and extracts PDF pages directly in your workspace.
                  </p>
                </div>
              </div>
            )}

            {tab === 'about' && (
              <div className="space-y-4 text-center py-4">
                <div className="flex justify-center">
                  <IdrisiLogoMark className="w-16 h-16" />
                </div>
                <div>
                  <h3 className="text-2xl font-bold font-display tracking-tight">IDRISI PACKAGE</h3>
                  <p className="text-sm idrisi-accent-text mt-1">Your Complete Office Productivity Suite</p>
                </div>
                <p className="text-xs idrisi-muted max-w-md mx-auto leading-relaxed">
                  Built by IDRISI for unified desktop and web productivity. Includes Sheet, Doc, Present, Data, PDF, Notes, Theme Studio, multi-window workspace management, and an integrated AI Assistant.
                </p>
                <div className="text-xs idrisi-muted pt-3 border-t idrisi-border">
                  XLSX · CSV · ODS · DOCX · PPTX · PDF · SQLite SQL · TXT
                </div>
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
