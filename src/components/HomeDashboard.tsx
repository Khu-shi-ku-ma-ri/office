import React, { useMemo, useRef, useState } from 'react';
import {
  FilePlus2,
  FolderOpen,
  Search,
  Settings,
  Download,
  Clock,
  Trash2,
  Bot,
  ChevronRight,
} from 'lucide-react';
import { AppId, RecentFileEntry } from '../types/office';
import { APP_META, AppBrandIcon, IdrisiLogoMark } from './BrandIcons';
import { formatRelativeTime } from '../lib/storage';

interface HomeDashboardProps {
  recents: RecentFileEntry[];
  onLaunchApp: (app: Exclude<AppId, 'home'>, fileId?: string) => void;
  onCreateNew: (app: Exclude<AppId, 'home'>) => void;
  onDeleteRecent: (entry: RecentFileEntry) => void;
  onImportAnyFile: (file: File) => void;
  onOpenSettings: (tab?: 'theme' | 'storage' | 'desktop' | 'help' | 'about') => void;
  onToggleAi: () => void;
  canInstallPwa?: boolean;
  onInstallPwa?: () => void;
}

const APP_ORDER: Exclude<AppId, 'home'>[] = ['sheet', 'doc', 'present', 'data', 'pdf', 'notes'];

export const HomeDashboard: React.FC<HomeDashboardProps> = ({
  recents,
  onLaunchApp,
  onCreateNew,
  onDeleteRecent,
  onImportAnyFile,
  onOpenSettings,
  onToggleAi,
  canInstallPwa,
  onInstallPwa,
}) => {
  const [searchQuery, setSearchQuery] = useState('');
  const [appFilter, setAppFilter] = useState<'all' | Exclude<AppId, 'home'>>('all');
  const fileRef = useRef<HTMLInputElement>(null);

  const filteredRecents = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return recents
      .filter((r) => (appFilter === 'all' ? true : r.app === appFilter))
      .filter((r) => (!q ? true : r.title.toLowerCase().includes(q) || APP_META[r.app].name.toLowerCase().includes(q)))
      .sort((a, b) => b.updatedAt - a.updatedAt);
  }, [recents, searchQuery, appFilter]);

  const greeting = useMemo(() => {
    const hour = new Date().getHours();
    if (hour < 12) return 'Good morning';
    if (hour < 18) return 'Good afternoon';
    return 'Good evening';
  }, []);

  return (
    <div className="h-full overflow-y-auto px-6 lg:px-10 py-7 max-w-[1380px] mx-auto space-y-8">
      {/* Welcome Banner + Quick Actions */}
      <section className="flex flex-col lg:flex-row lg:items-center justify-between gap-6 pb-6 border-b idrisi-border">
        <div className="flex items-start gap-4">
          <IdrisiLogoMark className="w-12 h-12 shrink-0 mt-0.5" />
          <div className="space-y-1">
            <h1 className="text-2xl lg:text-3xl font-bold font-display tracking-tight" style={{ textWrap: 'balance' }}>
              {greeting} — IDRISI PACKAGE
            </h1>
            <p className="text-sm idrisi-muted">
              Your Complete Office Productivity Suite. Launch an application, resume a recent file, or import XLSX, DOCX, PPTX, CSV, and PDF files.
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          <button
            type="button"
            onClick={() => fileRef.current?.click()}
            className="inline-flex items-center gap-2 px-4 py-2 rounded text-xs font-semibold idrisi-accent-bg whitespace-nowrap shrink-0 transition-colors"
          >
            <FolderOpen className="w-4 h-4" />
            Open File
          </button>
          <button
            type="button"
            onClick={onToggleAi}
            className="inline-flex items-center gap-2 px-3.5 py-2 rounded text-xs font-medium border idrisi-border idrisi-surface hover:border-[#D4AF37]/60 whitespace-nowrap shrink-0 transition-colors"
          >
            <Bot className="w-4 h-4 idrisi-accent-text" />
            IDRISI Assistant
          </button>
          {canInstallPwa && onInstallPwa && (
            <button
              type="button"
              onClick={onInstallPwa}
              className="inline-flex items-center gap-2 px-3.5 py-2 rounded text-xs font-medium border idrisi-border idrisi-surface hover:border-[#D4AF37]/60 whitespace-nowrap shrink-0 transition-colors"
            >
              <Download className="w-4 h-4" />
              Install App
            </button>
          )}
          <input
            ref={fileRef}
            type="file"
            accept=".xlsx,.xls,.csv,.ods,.docx,.txt,.pptx,.pdf,.json"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) onImportAnyFile(f);
              e.target.value = '';
            }}
          />
        </div>
      </section>

      {/* Quick Create Row */}
      <section className="space-y-3">
        <div className="flex items-center justify-between">
          <h2 className="text-sm font-semibold font-display">Quick Create</h2>
          <button
            type="button"
            onClick={() => onOpenSettings('theme')}
            className="inline-flex items-center gap-1.5 text-xs idrisi-muted hover:idrisi-accent-text transition-colors"
          >
            <Settings className="w-3.5 h-3.5" />
            Theme Studio
          </button>
        </div>
        <div className="flex flex-wrap gap-2.5">
          {[
            { app: 'doc' as const, label: 'New Document' },
            { app: 'sheet' as const, label: 'New Spreadsheet' },
            { app: 'present' as const, label: 'New Presentation' },
            { app: 'data' as const, label: 'New Database' },
            { app: 'notes' as const, label: 'New Note' },
            { app: 'pdf' as const, label: 'Open PDF Workspace' },
          ].map((item) => (
            <button
              key={item.app}
              type="button"
              onClick={() => onCreateNew(item.app)}
              className="inline-flex items-center gap-2 px-3.5 py-2 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]/70 text-xs font-medium transition-colors whitespace-nowrap"
            >
              <FilePlus2 className="w-3.5 h-3.5 idrisi-accent-text" />
              {item.label}
            </button>
          ))}
        </div>
      </section>

      {/* All Applications Grid */}
      <section className="space-y-3">
        <h2 className="text-sm font-semibold font-display">All Applications</h2>
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
          {APP_ORDER.map((appId) => {
            const meta = APP_META[appId];
            return (
              <div
                key={appId}
                className="group idrisi-surface border idrisi-border hover:border-[#D4AF37]/70 rounded-md p-4 flex flex-col justify-between gap-4 transition-colors"
              >
                <div className="flex items-start gap-3.5">
                  <AppBrandIcon app={appId} size={42} className="shrink-0" />
                  <div className="min-w-0">
                    <h3 className="text-sm font-semibold font-display tracking-tight">{meta.name}</h3>
                    <p className="text-xs idrisi-muted mt-0.5">{meta.role}</p>
                    <p className="text-[11px] idrisi-muted mt-1.5 opacity-80">{meta.formats}</p>
                  </div>
                </div>
                <div className="flex items-center justify-between pt-3 border-t idrisi-border">
                  <button
                    type="button"
                    onClick={() => onCreateNew(appId)}
                    className="text-xs font-medium idrisi-muted hover:text-[#D4AF37] transition-colors whitespace-nowrap"
                  >
                    Create New
                  </button>
                  <button
                    type="button"
                    onClick={() => onLaunchApp(appId)}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded text-xs font-semibold idrisi-accent-soft idrisi-accent-text hover:opacity-90 transition-opacity whitespace-nowrap"
                  >
                    Launch
                    <ChevronRight className="w-3.5 h-3.5" />
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      </section>

      {/* Recent Files */}
      <section className="space-y-3 pb-8">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="flex items-center gap-2">
            <Clock className="w-4 h-4 idrisi-accent-text" />
            <h2 className="text-sm font-semibold font-display">Recent Files & Projects</h2>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <div className="relative">
              <Search className="w-3.5 h-3.5 idrisi-muted absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Search recent files..."
                className="pl-8 pr-3 py-1.5 text-xs rounded border idrisi-border idrisi-surface focus:outline-none focus:ring-1 focus:ring-[#D4AF37] w-52"
              />
            </div>
            <div className="flex items-center gap-1 p-0.5 rounded border idrisi-border idrisi-surface-alt">
              {(['all', 'sheet', 'doc', 'present', 'data', 'notes'] as const).map((f) => (
                <button
                  key={f}
                  type="button"
                  onClick={() => setAppFilter(f)}
                  className={`px-2.5 py-1 rounded text-[11px] font-medium transition-colors whitespace-nowrap ${
                    appFilter === f
                      ? 'idrisi-accent-bg'
                      : 'idrisi-muted hover:text-white'
                  }`}
                >
                  {f === 'all' ? 'All' : APP_META[f].shortName}
                </button>
              ))}
            </div>
          </div>
        </div>

        <div className="border idrisi-border rounded-md overflow-hidden idrisi-surface">
          {filteredRecents.length === 0 ? (
            <div className="py-10 px-4 text-center space-y-2">
              <p className="text-sm font-medium">No matching files found</p>
              <p className="text-xs idrisi-muted">Create a new document or adjust your search filter.</p>
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="border-b idrisi-border idrisi-surface-alt idrisi-muted">
                    <th className="py-2.5 px-4 font-semibold">Name</th>
                    <th className="py-2.5 px-4 font-semibold">Application</th>
                    <th className="py-2.5 px-4 font-semibold">Details</th>
                    <th className="py-2.5 px-4 font-semibold text-right">Modified</th>
                    <th className="py-2.5 px-4 font-semibold text-right w-20">Actions</th>
                  </tr>
                </thead>
                <tbody className="divide-y idrisi-border">
                  {filteredRecents.map((item) => (
                    <tr
                      key={`${item.app}_${item.id}`}
                      className="hover:bg-[#D4AF37]/5 transition-colors cursor-pointer"
                      onClick={() => onLaunchApp(item.app, item.id)}
                    >
                      <td className="py-2.5 px-4 font-medium flex items-center gap-2.5">
                        <AppBrandIcon app={item.app} size={22} className="shrink-0" />
                        <span className="truncate max-w-xs lg:max-w-md">{item.title}</span>
                      </td>
                      <td className="py-2.5 px-4 idrisi-muted whitespace-nowrap">{APP_META[item.app].name}</td>
                      <td className="py-2.5 px-4 idrisi-muted whitespace-nowrap">{item.subtitle || 'Local file'}</td>
                      <td className="py-2.5 px-4 idrisi-muted text-right tabular-nums whitespace-nowrap">
                        {formatRelativeTime(item.updatedAt)}
                      </td>
                      <td className="py-2.5 px-4 text-right" onClick={(e) => e.stopPropagation()}>
                        <button
                          type="button"
                          onClick={() => onDeleteRecent(item)}
                          title={`Delete ${item.title}`}
                          className="p-1 rounded idrisi-muted hover:text-red-400 transition-colors"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      </section>

      {/* Quiet Suite Footer Links */}
      <footer className="pt-4 pb-6 border-t idrisi-border flex flex-wrap items-center justify-between gap-4 text-xs idrisi-muted">
        <span>IDRISI PACKAGE · Your Complete Office Productivity Suite</span>
        <div className="flex items-center gap-5">
          <button type="button" onClick={() => onOpenSettings('desktop')} className="hover:idrisi-accent-text transition-colors">
            Desktop & Installer
          </button>
          <button type="button" onClick={() => onOpenSettings('help')} className="hover:idrisi-accent-text transition-colors">
            Help & Support
          </button>
          <button type="button" onClick={() => onOpenSettings('about')} className="hover:idrisi-accent-text transition-colors">
            About IDRISI
          </button>
        </div>
      </footer>
    </div>
  );
};
