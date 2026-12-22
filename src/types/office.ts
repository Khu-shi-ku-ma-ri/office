export type AppId = 'home' | 'sheet' | 'doc' | 'present' | 'data' | 'pdf' | 'notes';

export type ThemeMode = 'dark' | 'light' | 'blue' | 'gold';

export interface SuiteSettings {
  theme: ThemeMode;
  accentColor: string;
  uiFont: 'DM Sans' | 'Plus Jakarta Sans' | 'System';
  language: 'English' | 'Arabic' | 'French' | 'Spanish' | 'Hindi';
  autoSaveEnabled: boolean;
  autoSaveIntervalSec: number;
  defaultLocation: string;
  autoBackup: boolean;
  showRibbonLabels: boolean;
}

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  bg?: string;
  align?: 'left' | 'center' | 'right';
  fontSize?: number;
  fontFamily?: string;
  border?: 'none' | 'all' | 'bottom' | 'outer';
  format?: 'general' | 'number' | 'currency' | 'percent' | 'date';
}

export interface MergedRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export interface ConditionalRule {
  id: string;
  range: string; // e.g., B2:B10
  operator: '>' | '<' | '=' | 'contains';
  value: string;
  bg: string;
  color: string;
}

export interface SheetTabData {
  id: string;
  name: string;
  cells: Record<string, string>; // key: "A1" -> raw value or formula
  styles: Record<string, CellStyle>;
  merges: MergedRange[];
  colWidths: Record<number, number>;
  condRules: ConditionalRule[];
  chartConfig?: {
    type: 'bar' | 'line' | 'pie' | 'area';
    title: string;
    labelCol: string;
    valueCols: string[];
    startRow: number;
    endRow: number;
    visible: boolean;
  };
}

export interface WorkbookFile {
  id: string;
  title: string;
  app: 'sheet';
  updatedAt: number;
  sheets: SheetTabData[];
  activeSheetId: string;
}

export interface DocFile {
  id: string;
  title: string;
  app: 'doc';
  updatedAt: number;
  html: string;
  pageSize: 'A4' | 'Letter';
  orientation: 'portrait' | 'landscape';
  margins: 'normal' | 'narrow' | 'wide';
  headerText: string;
  footerText: string;
  showPageNumbers: boolean;
  fontFamily: string;
}

export interface SlideElement {
  id: string;
  type: 'text' | 'heading' | 'rect' | 'circle' | 'line' | 'image';
  x: number; // % of canvas width (0-100)
  y: number; // % of canvas height (0-100)
  w: number; // %
  h: number; // %
  content: string;
  fill?: string;
  color?: string;
  fontSize?: number;
  bold?: boolean;
  align?: 'left' | 'center' | 'right';
  animation?: 'none' | 'fade' | 'rise' | 'zoom';
}

export interface SlideData {
  id: string;
  layout: 'title' | 'content' | 'two-column' | 'section' | 'blank';
  background: string;
  transition: 'none' | 'fade' | 'slide' | 'zoom';
  notes: string;
  elements: SlideElement[];
}

export interface PresentationFile {
  id: string;
  title: string;
  app: 'present';
  updatedAt: number;
  theme: 'navy-gold' | 'executive-light' | 'slate-blue' | 'crimson-ivory';
  slides: SlideData[];
}

export interface DataColumn {
  name: string;
  type: 'TEXT' | 'INTEGER' | 'REAL' | 'DATE' | 'BOOLEAN';
  primaryKey?: boolean;
}

export interface DataTable {
  id: string;
  name: string;
  columns: DataColumn[];
  rows: Record<string, string | number | boolean>[];
}

export interface DatabaseFile {
  id: string;
  title: string;
  app: 'data';
  updatedAt: number;
  tables: DataTable[];
}

export interface PdfFileRecord {
  id: string;
  title: string;
  app: 'pdf';
  updatedAt: number;
  sizeBytes: number;
  pageCount: number;
  base64?: string;
}

export interface NoteItem {
  id: string;
  title: string;
  folder: string;
  content: string;
  updatedAt: number;
  pinned?: boolean;
}

export interface RecentFileEntry {
  id: string;
  title: string;
  app: Exclude<AppId, 'home'>;
  updatedAt: number;
  subtitle?: string;
}

export interface OpenWindow {
  windowId: string;
  app: Exclude<AppId, 'home'>;
  fileId: string;
  title: string;
  minimized: boolean;
  maximized: boolean;
  x: number;
  y: number;
  w: number;
  h: number;
  zIndex: number;
}
