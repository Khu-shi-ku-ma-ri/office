import React, { useMemo, useRef, useState, useCallback, useEffect } from 'react';
import * as XLSX from 'xlsx';
import {
  ResponsiveContainer,
  BarChart,
  Bar,
  LineChart,
  Line,
  AreaChart,
  Area,
  PieChart,
  Pie,
  Cell,
  XAxis,
  YAxis,
  Tooltip,
  CartesianGrid,
  Legend,
} from 'recharts';
import {
  Bold,
  Italic,
  Underline,
  AlignLeft,
  AlignCenter,
  AlignRight,
  Undo2,
  Redo2,
  Plus,
  Trash2,
  Download,
  Upload,
  Printer,
  BarChart3,
  ArrowUpAZ,
  ArrowDownZA,
  Filter,
  Merge,
  Save,
  DollarSign,
  Percent,
  Hash,
  Calendar,
  FunctionSquare,
  Sparkles,
  Copy,
  Scissors,
  ClipboardPaste,
} from 'lucide-react';
import { CellStyle, ConditionalRule, SheetTabData, WorkbookFile } from '../../types/office';
import {
  colIndexToLetter,
  evaluateSheetCell,
  expandRange,
  formatCellValue,
  makeCellKey,
  parseCellRef,
} from '../../lib/formulaEngine';
import { uid } from '../../lib/storage';

interface IdrisiSheetProps {
  workbook: WorkbookFile;
  onUpdate: (wb: WorkbookFile) => void;
  onContextChange: (summary: string) => void;
  onRegisterInsert?: (fn: (text: string) => void) => void;
  onToast: (msg: string) => void;
}

const ROWS = 30;
const COLS = 12;
const CHART_COLORS = ['#D4AF37', '#3B82F6', '#10B981', '#F97316', '#A78BFA'];

type RibbonTab = 'File' | 'Home' | 'Insert' | 'Formulas' | 'Data' | 'View';

export const IdrisiSheet: React.FC<IdrisiSheetProps> = ({
  workbook,
  onUpdate,
  onContextChange,
  onRegisterInsert,
  onToast,
}) => {
  const [ribbonTab, setRibbonTab] = useState<RibbonTab>('Home');
  const [selectedCell, setSelectedCell] = useState('A1');
  const [selEnd, setSelEnd] = useState<string | null>(null);
  const [editingCell, setEditingCell] = useState<string | null>(null);
  const [draftValue, setDraftValue] = useState('');
  const [zoom, setZoom] = useState(100);
  const [filterQuery, setFilterQuery] = useState('');
  const [showFilterBar, setShowFilterBar] = useState(false);
  const [showGridlines, setShowGridlines] = useState(true);
  const [clipboard, setClipboard] = useState<{ value: string; style?: CellStyle } | null>(null);
  const [history, setHistory] = useState<WorkbookFile[]>([]);
  const [future, setFuture] = useState<WorkbookFile[]>([]);
  const [renamingSheetId, setRenamingSheetId] = useState<string | null>(null);
  const [renameDraft, setRenameDraft] = useState('');
  const [condOperator, setCondOperator] = useState<ConditionalRule['operator']>('>');
  const [condVal, setCondVal] = useState('100000');
  const [condBg, setCondBg] = useState('rgba(22, 163, 74, 0.22)');
  const importRef = useRef<HTMLInputElement>(null);

  const activeSheet = useMemo(
    () => workbook.sheets.find((s) => s.id === workbook.activeSheetId) || workbook.sheets[0],
    [workbook]
  );

  const commitWorkbook = useCallback(
    (next: WorkbookFile, pushHistory = true) => {
      if (pushHistory) {
        setHistory((h) => [...h.slice(-24), workbook]);
        setFuture([]);
      }
      onUpdate({ ...next, updatedAt: Date.now() });
    },
    [workbook, onUpdate]
  );

  const updateActiveSheet = useCallback(
    (updater: (sheet: SheetTabData) => SheetTabData, pushHistory = true) => {
      const nextSheets = workbook.sheets.map((s) => (s.id === activeSheet.id ? updater(s) : s));
      commitWorkbook({ ...workbook, sheets: nextSheets }, pushHistory);
    },
    [workbook, activeSheet, commitWorkbook]
  );

  const undo = () => {
    if (!history.length) return;
    const prev = history[history.length - 1];
    setHistory((h) => h.slice(0, -1));
    setFuture((f) => [workbook, ...f.slice(0, 24)]);
    onUpdate(prev);
  };

  const redo = () => {
    if (!future.length) return;
    const next = future[0];
    setFuture((f) => f.slice(1));
    setHistory((h) => [...h, workbook]);
    onUpdate(next);
  };

  const setCellValue = useCallback(
    (key: string, val: string) => {
      updateActiveSheet((sh) => {
        const nextCells = { ...sh.cells };
        if (val === '') delete nextCells[key];
        else nextCells[key] = val;
        return { ...sh, cells: nextCells };
      });
    },
    [updateActiveSheet]
  );

  // Sync context for AI Assistant
  useEffect(() => {
    const lines: string[] = [`Workbook: ${workbook.title}`, `Sheet: ${activeSheet.name}`, `Selected Cell: ${selectedCell}`];
    const maxSampleRows = 16;
    for (let r = 0; r < maxSampleRows; r++) {
      const rowVals: string[] = [];
      let hasData = false;
      for (let c = 0; c < 8; c++) {
        const k = makeCellKey(r, c);
        const raw = activeSheet.cells[k];
        if (raw !== undefined && raw !== '') hasData = true;
        const ev = raw ? String(evaluateSheetCell(k, activeSheet, workbook.sheets)) : '';
        rowVals.push(ev);
      }
      if (hasData) lines.push(`Row ${r + 1}: ${rowVals.join(' | ')}`);
    }
    onContextChange(lines.join('\n'));
  }, [workbook, activeSheet, selectedCell, onContextChange]);

  // Allow AI Assistant to insert formula/text into selected cell
  useEffect(() => {
    if (!onRegisterInsert) return;
    onRegisterInsert((text: string) => {
      const formulaMatch = text.match(/=[A-Z]+\([^)\n]+\)/i);
      const val = formulaMatch ? formulaMatch[0] : text.split('\n')[0].slice(0, 120);
      setCellValue(selectedCell, val);
      onToast(`Inserted into ${selectedCell}`);
    });
  }, [onRegisterInsert, selectedCell, setCellValue, onToast]);

  const activeStyle: CellStyle = activeSheet.styles[selectedCell] || {};
  const activeRaw = activeSheet.cells[selectedCell] ?? '';

  const getSelectedKeys = (): string[] => {
    if (!selEnd) return [selectedCell];
    const pts = expandRange(`${selectedCell}:${selEnd}`);
    return pts.map((p) => makeCellKey(p.row, p.col));
  };

  const applyStyle = (patch: Partial<CellStyle>) => {
    const keys = getSelectedKeys();
    updateActiveSheet((sh) => {
      const nextStyles = { ...sh.styles };
      keys.forEach((k) => {
        nextStyles[k] = { ...nextStyles[k], ...patch };
      });
      return { ...sh, styles: nextStyles };
    });
  };

  const handleSortCol = (dir: 'asc' | 'desc') => {
    const parsed = parseCellRef(selectedCell);
    if (!parsed) return;
    const colIdx = parsed.col;
    // Sort rows 2..ROWS while keeping Row 1 header
    const rowsData: { cells: Record<number, string>; styles: Record<number, CellStyle>; hasData: boolean }[] = [];
    for (let r = 1; r < ROWS; r++) {
      const rowCells: Record<number, string> = {};
      const rowStyles: Record<number, CellStyle> = {};
      let hasData = false;
      for (let c = 0; c < COLS; c++) {
        const k = makeCellKey(r, c);
        if (activeSheet.cells[k] !== undefined && activeSheet.cells[k] !== '') {
          hasData = true;
          rowCells[c] = activeSheet.cells[k];
        }
        if (activeSheet.styles[k]) rowStyles[c] = activeSheet.styles[k];
      }
      if (hasData) rowsData.push({ cells: rowCells, styles: rowStyles, hasData });
    }

    rowsData.sort((a, b) => {
      const av = a.cells[colIdx] ?? '';
      const bv = b.cells[colIdx] ?? '';
      const an = Number(String(av).replace(/[$,%\s,]/g, ''));
      const bn = Number(String(bv).replace(/[$,%\s,]/g, ''));
      if (!Number.isNaN(an) && !Number.isNaN(bn) && av !== '' && bv !== '') {
        return dir === 'asc' ? an - bn : bn - an;
      }
      return dir === 'asc' ? String(av).localeCompare(String(bv)) : String(bv).localeCompare(String(av));
    });

    updateActiveSheet((sh) => {
      const nextCells: Record<string, string> = {};
      const nextStyles: Record<string, CellStyle> = {};
      // Preserve row 1
      for (let c = 0; c < COLS; c++) {
        const k = makeCellKey(0, c);
        if (sh.cells[k] !== undefined) nextCells[k] = sh.cells[k];
        if (sh.styles[k]) nextStyles[k] = sh.styles[k];
      }
      rowsData.forEach((rowObj, idx) => {
        const r = idx + 1;
        Object.entries(rowObj.cells).forEach(([c, v]) => {
          nextCells[makeCellKey(r, Number(c))] = v;
        });
        Object.entries(rowObj.styles).forEach(([c, st]) => {
          nextStyles[makeCellKey(r, Number(c))] = st;
        });
      });
      return { ...sh, cells: nextCells, styles: nextStyles };
    });
    onToast(`Sorted column ${colIndexToLetter(colIdx)} ${dir === 'asc' ? 'A→Z' : 'Z→A'}`);
  };

  const handleToggleMerge = () => {
    if (!selEnd) {
      onToast('Shift-click a second cell to select a range before merging.');
      return;
    }
    const p1 = parseCellRef(selectedCell);
    const p2 = parseCellRef(selEnd);
    if (!p1 || !p2) return;
    const range = {
      startRow: Math.min(p1.row, p2.row),
      startCol: Math.min(p1.col, p2.col),
      endRow: Math.max(p1.row, p2.row),
      endCol: Math.max(p1.col, p2.col),
    };
    updateActiveSheet((sh) => {
      const existsIdx = sh.merges.findIndex(
        (m) => m.startRow === range.startRow && m.startCol === range.startCol && m.endRow === range.endRow && m.endCol === range.endCol
      );
      if (existsIdx >= 0) {
        return { ...sh, merges: sh.merges.filter((_, i) => i !== existsIdx) };
      }
      return { ...sh, merges: [...sh.merges, range] };
    });
    onToast('Updated merged cell range');
  };

  const handleAddConditionalRule = () => {
    const range = selEnd ? `${selectedCell}:${selEnd}` : `${selectedCell}:${selectedCell}`;
    const rule: ConditionalRule = {
      id: uid('cr'),
      range,
      operator: condOperator,
      value: condVal,
      bg: condBg,
      color: condBg.includes('22, 163') ? '#15803d' : condBg.includes('220, 38') ? '#b91c1c' : '#b45309',
    };
    updateActiveSheet((sh) => ({ ...sh, condRules: [...sh.condRules, rule] }));
    onToast(`Added conditional highlight for ${range}`);
  };

  const handleQuickFormula = (fn: string) => {
    const parsed = parseCellRef(selectedCell);
    if (!parsed) return;
    const colL = colIndexToLetter(parsed.col);
    const endRow = Math.max(1, parsed.row);
    const formula =
      fn === 'IF'
        ? `=IF(${colL}2>0,"Positive","Check")`
        : fn === 'VLOOKUP'
        ? `=VLOOKUP(A2,A2:E10,2,FALSE)`
        : fn === 'XLOOKUP'
        ? `=XLOOKUP(A2,A2:A10,F2:F10,"Not Found")`
        : `=${fn}(${colL}2:${colL}${Math.max(2, endRow)})`;
    setEditingCell(selectedCell);
    setDraftValue(formula);
  };

  // Real SheetJS Export (XLSX, CSV, ODS)
  const exportWorkbook = (format: 'xlsx' | 'csv' | 'ods') => {
    try {
      const wb = XLSX.utils.book_new();
      workbook.sheets.forEach((sh) => {
        const aoa: (string | number | boolean)[][] = [];
        let maxR = 0;
        let maxC = 0;
        Object.keys(sh.cells).forEach((k) => {
          const p = parseCellRef(k);
          if (p) {
            maxR = Math.max(maxR, p.row);
            maxC = Math.max(maxC, p.col);
          }
        });
        for (let r = 0; r <= Math.max(maxR, 0); r++) {
          const rowArr: (string | number | boolean)[] = [];
          for (let c = 0; c <= Math.max(maxC, 0); c++) {
            const k = makeCellKey(r, c);
            const raw = sh.cells[k] ?? '';
            if (typeof raw === 'string' && raw.startsWith('=')) {
              rowArr.push(evaluateSheetCell(k, sh, workbook.sheets));
            } else {
              rowArr.push(raw);
            }
          }
          aoa.push(rowArr);
        }
        const ws = XLSX.utils.aoa_to_sheet(aoa);
        // Preserve formulas inside XLSX export
        if (format === 'xlsx') {
          Object.entries(sh.cells).forEach(([k, v]) => {
            if (typeof v === 'string' && v.startsWith('=')) {
              ws[k] = ws[k] || {};
              ws[k].f = v.slice(1);
            }
          });
        }
        XLSX.utils.book_append_sheet(wb, ws, sh.name.slice(0, 31));
      });
      const baseName = workbook.title.replace(/\.(xlsx|xls|csv|ods)$/i, '');
      XLSX.writeFile(wb, `${baseName}.${format}`, { bookType: format });
      onToast(`Exported ${baseName}.${format}`);
    } catch {
      onToast('Export failed. Please verify sheet contents.');
    }
  };

  // Real SheetJS Import (XLSX, XLS, CSV, ODS)
  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array', cellFormula: true });
      const newSheets: SheetTabData[] = wb.SheetNames.map((name) => {
        const ws = wb.Sheets[name];
        const cells: Record<string, string> = {};
        Object.keys(ws).forEach((key) => {
          if (key.startsWith('!')) return;
          const cellObj = ws[key];
          if (cellObj.f) {
            cells[key] = `=${cellObj.f}`;
          } else if (cellObj.v !== undefined && cellObj.v !== null) {
            cells[key] = String(cellObj.v);
          }
        });
        return {
          id: uid('sh'),
          name,
          cells,
          styles: {},
          merges: [],
          colWidths: {},
          condRules: [],
        };
      });
      if (newSheets.length) {
        commitWorkbook({
          ...workbook,
          title: file.name,
          sheets: newSheets,
          activeSheetId: newSheets[0].id,
        });
        onToast(`Imported ${file.name} (${newSheets.length} sheet${newSheets.length > 1 ? 's' : ''})`);
      }
    } catch {
      onToast('Unable to read spreadsheet file. Supported formats: XLSX, XLS, CSV, ODS.');
    }
    e.target.value = '';
  };

  // Build chart data from activeSheet chartConfig
  const chartData = useMemo(() => {
    const cfg = activeSheet.chartConfig;
    if (!cfg || !cfg.visible) return [];
    const data: Record<string, string | number>[] = [];
    for (let r = cfg.startRow; r <= cfg.endRow; r++) {
      const label = String(evaluateSheetCell(`${cfg.labelCol}${r}`, activeSheet, workbook.sheets) || `Row ${r}`);
      const rowObj: Record<string, string | number> = { name: label };
      cfg.valueCols.forEach((colL) => {
        const header = String(evaluateSheetCell(`${colL}1`, activeSheet, workbook.sheets) || colL);
        const val = evaluateSheetCell(`${colL}${r}`, activeSheet, workbook.sheets);
        rowObj[header] = Number(val) || 0;
      });
      data.push(rowObj);
    }
    return data;
  }, [activeSheet, workbook.sheets]);

  const chartSeriesKeys = useMemo(() => {
    const cfg = activeSheet.chartConfig;
    if (!cfg) return [];
    return cfg.valueCols.map((colL) => String(evaluateSheetCell(`${colL}1`, activeSheet, workbook.sheets) || colL));
  }, [activeSheet, workbook.sheets]);

  // Evaluate conditional formatting for a cell
  const getConditionalStyle = (row: number, col: number, displayVal: string): React.CSSProperties => {
    for (const rule of activeSheet.condRules) {
      const cells = expandRange(rule.range);
      if (!cells.some((p) => p.row === row && p.col === col)) continue;
      const numVal = Number(displayVal.replace(/[$,%\s,]/g, ''));
      const ruleNum = Number(rule.value);
      let matched = false;
      if (rule.operator === 'contains') matched = displayVal.toLowerCase().includes(rule.value.toLowerCase());
      else if (rule.operator === '=') matched = displayVal.toLowerCase() === rule.value.toLowerCase() || (!Number.isNaN(numVal) && numVal === ruleNum);
      else if (rule.operator === '>') matched = !Number.isNaN(numVal) && numVal > ruleNum;
      else if (rule.operator === '<') matched = !Number.isNaN(numVal) && numVal < ruleNum;
      if (matched) return { backgroundColor: rule.bg, color: rule.color, fontWeight: 600 };
    }
    return {};
  };

  // Selection summary metrics
  const selectionStats = useMemo(() => {
    const keys = getSelectedKeys();
    const nums = keys
      .map((k) => evaluateSheetCell(k, activeSheet, workbook.sheets))
      .map((v) => (typeof v === 'number' ? v : Number(String(v).replace(/[$,%\s,]/g, ''))))
      .filter((n) => Number.isFinite(n));
    if (!nums.length) return null;
    const sum = nums.reduce((a, b) => a + b, 0);
    return { count: nums.length, sum, avg: sum / nums.length };
  }, [selectedCell, selEnd, activeSheet, workbook.sheets]);

  const startEdit = (key: string, initial?: string) => {
    setSelectedCell(key);
    setEditingCell(key);
    setDraftValue(initial !== undefined ? initial : activeSheet.cells[key] ?? '');
  };

  const commitEdit = () => {
    if (!editingCell) return;
    setCellValue(editingCell, draftValue);
    setEditingCell(null);
  };

  const addSheetTab = () => {
    const nextNum = workbook.sheets.length + 1;
    const newSh: SheetTabData = {
      id: uid('sh'),
      name: `Sheet${nextNum}`,
      cells: {},
      styles: {},
      merges: [],
      colWidths: {},
      condRules: [],
    };
    commitWorkbook({ ...workbook, sheets: [...workbook.sheets, newSh], activeSheetId: newSh.id });
  };

  const deleteSheetTab = (id: string) => {
    if (workbook.sheets.length <= 1) {
      onToast('A workbook must contain at least one worksheet.');
      return;
    }
    const nextSheets = workbook.sheets.filter((s) => s.id !== id);
    commitWorkbook({
      ...workbook,
      sheets: nextSheets,
      activeSheetId: workbook.activeSheetId === id ? nextSheets[0].id : workbook.activeSheetId,
    });
  };

  const handleCopy = () => {
    setClipboard({ value: activeSheet.cells[selectedCell] ?? '', style: activeSheet.styles[selectedCell] });
    onToast(`Copied ${selectedCell}`);
  };
  const handleCut = () => {
    setClipboard({ value: activeSheet.cells[selectedCell] ?? '', style: activeSheet.styles[selectedCell] });
    setCellValue(selectedCell, '');
    onToast(`Cut ${selectedCell}`);
  };
  const handlePaste = () => {
    if (!clipboard) return;
    updateActiveSheet((sh) => ({
      ...sh,
      cells: { ...sh.cells, [selectedCell]: clipboard.value },
      styles: clipboard.style ? { ...sh.styles, [selectedCell]: clipboard.style } : sh.styles,
    }));
  };

  return (
    <div className="h-full flex flex-col idrisi-surface select-none">
      {/* Ribbon Tabs */}
      <div className="no-print h-8 px-3 border-b idrisi-border idrisi-chrome flex items-center gap-1 text-xs">
        {(['File', 'Home', 'Insert', 'Formulas', 'Data', 'View'] as RibbonTab[]).map((t) => (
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
        <div className="ml-auto flex items-center gap-2">
          <input
            type="text"
            value={workbook.title}
            onChange={(e) => commitWorkbook({ ...workbook, title: e.target.value }, false)}
            aria-label="Workbook title"
            className="bg-transparent border border-transparent hover:border-white/20 focus:border-[#D4AF37] rounded px-2 py-0.5 text-xs text-slate-200 focus:outline-none w-52 text-right truncate"
          />
        </div>
      </div>

      {/* Ribbon Toolbar */}
      <div className="no-print min-h-[46px] px-3 py-1.5 border-b idrisi-border idrisi-surface-alt flex flex-wrap items-center gap-1.5 text-xs">
        {ribbonTab === 'File' && (
          <>
            <button type="button" onClick={() => onToast('Workbook saved locally.')} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded idrisi-accent-bg font-semibold">
              <Save className="w-3.5 h-3.5" /> Save
            </button>
            <button type="button" onClick={() => importRef.current?.click()} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <Upload className="w-3.5 h-3.5" /> Import XLSX / CSV / ODS
            </button>
            <button type="button" onClick={() => exportWorkbook('xlsx')} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <Download className="w-3.5 h-3.5" /> Export XLSX
            </button>
            <button type="button" onClick={() => exportWorkbook('csv')} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <Download className="w-3.5 h-3.5" /> Export CSV
            </button>
            <button type="button" onClick={() => exportWorkbook('ods')} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <Download className="w-3.5 h-3.5" /> Export ODS
            </button>
            <button type="button" onClick={() => window.print()} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <Printer className="w-3.5 h-3.5" /> Print / PDF
            </button>
          </>
        )}

        {ribbonTab === 'Home' && (
          <>
            <div className="flex items-center gap-0.5 pr-2 border-r idrisi-border">
              <button type="button" onClick={undo} disabled={!history.length} title="Undo" className="p-1.5 rounded hover:bg-[#D4AF37]/15 disabled:opacity-35"><Undo2 className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={redo} disabled={!future.length} title="Redo" className="p-1.5 rounded hover:bg-[#D4AF37]/15 disabled:opacity-35"><Redo2 className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={handleCopy} title="Copy" className="p-1.5 rounded hover:bg-[#D4AF37]/15"><Copy className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={handleCut} title="Cut" className="p-1.5 rounded hover:bg-[#D4AF37]/15"><Scissors className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={handlePaste} title="Paste" className="p-1.5 rounded hover:bg-[#D4AF37]/15"><ClipboardPaste className="w-3.5 h-3.5" /></button>
            </div>
            <div className="flex items-center gap-1 pr-2 border-r idrisi-border">
              <select
                value={activeStyle.fontSize || 12}
                onChange={(e) => applyStyle({ fontSize: Number(e.target.value) })}
                className="px-1.5 py-1 rounded border idrisi-border idrisi-surface text-xs"
              >
                {[10, 11, 12, 13, 14, 16, 18].map((sz) => (
                  <option key={sz} value={sz}>{sz}px</option>
                ))}
              </select>
              <button type="button" onClick={() => applyStyle({ bold: !activeStyle.bold })} className={`p-1.5 rounded ${activeStyle.bold ? 'idrisi-accent-bg' : 'hover:bg-[#D4AF37]/15'}`} title="Bold"><Bold className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => applyStyle({ italic: !activeStyle.italic })} className={`p-1.5 rounded ${activeStyle.italic ? 'idrisi-accent-bg' : 'hover:bg-[#D4AF37]/15'}`} title="Italic"><Italic className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => applyStyle({ underline: !activeStyle.underline })} className={`p-1.5 rounded ${activeStyle.underline ? 'idrisi-accent-bg' : 'hover:bg-[#D4AF37]/15'}`} title="Underline"><Underline className="w-3.5 h-3.5" /></button>
              <label className="inline-flex items-center gap-1 px-1.5 py-1 rounded border idrisi-border idrisi-surface cursor-pointer text-[11px]" title="Text Color">
                A
                <input type="color" value={activeStyle.color || '#f1f5f9'} onChange={(e) => applyStyle({ color: e.target.value })} className="w-4 h-4 bg-transparent border-0 cursor-pointer" />
              </label>
              <label className="inline-flex items-center gap-1 px-1.5 py-1 rounded border idrisi-border idrisi-surface cursor-pointer text-[11px]" title="Fill Color">
                Bg
                <input type="color" value={activeStyle.bg || '#101d35'} onChange={(e) => applyStyle({ bg: e.target.value })} className="w-4 h-4 bg-transparent border-0 cursor-pointer" />
              </label>
            </div>
            <div className="flex items-center gap-0.5 pr-2 border-r idrisi-border">
              <button type="button" onClick={() => applyStyle({ align: 'left' })} className={`p-1.5 rounded ${activeStyle.align === 'left' ? 'idrisi-accent-bg' : 'hover:bg-[#D4AF37]/15'}`} title="Align Left"><AlignLeft className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => applyStyle({ align: 'center' })} className={`p-1.5 rounded ${activeStyle.align === 'center' ? 'idrisi-accent-bg' : 'hover:bg-[#D4AF37]/15'}`} title="Align Center"><AlignCenter className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => applyStyle({ align: 'right' })} className={`p-1.5 rounded ${activeStyle.align === 'right' ? 'idrisi-accent-bg' : 'hover:bg-[#D4AF37]/15'}`} title="Align Right"><AlignRight className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={handleToggleMerge} className="inline-flex items-center gap-1 px-2 py-1 rounded hover:bg-[#D4AF37]/15" title="Merge or unmerge selected range">
                <Merge className="w-3.5 h-3.5" /> Merge
              </button>
            </div>
            <div className="flex items-center gap-1 pr-2 border-r idrisi-border">
              <button type="button" onClick={() => applyStyle({ format: 'currency' })} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Currency format"><DollarSign className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => applyStyle({ format: 'percent' })} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Percent format"><Percent className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => applyStyle({ format: 'number' })} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Number format"><Hash className="w-3.5 h-3.5" /></button>
              <button type="button" onClick={() => applyStyle({ format: 'date' })} className="p-1.5 rounded hover:bg-[#D4AF37]/15" title="Date format"><Calendar className="w-3.5 h-3.5" /></button>
              <select
                value={activeStyle.border || 'none'}
                onChange={(e) => applyStyle({ border: e.target.value as CellStyle['border'] })}
                className="px-1.5 py-1 rounded border idrisi-border idrisi-surface text-xs"
                title="Cell Border"
              >
                <option value="none">No Border</option>
                <option value="all">All Borders</option>
                <option value="bottom">Bottom Border</option>
                <option value="outer">Outer Box</option>
              </select>
            </div>
            <button type="button" onClick={() => importRef.current?.click()} className="inline-flex items-center gap-1 px-2 py-1 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <Upload className="w-3.5 h-3.5" /> Open XLSX
            </button>
            <button type="button" onClick={() => exportWorkbook('xlsx')} className="inline-flex items-center gap-1 px-2 py-1 rounded idrisi-accent-bg font-semibold">
              <Download className="w-3.5 h-3.5" /> Export XLSX
            </button>
          </>
        )}

        {ribbonTab === 'Insert' && (
          <>
            {(['bar', 'line', 'area', 'pie'] as const).map((type) => (
              <button
                key={type}
                type="button"
                onClick={() =>
                  updateActiveSheet((sh) => ({
                    ...sh,
                    chartConfig: {
                      type,
                      title: sh.chartConfig?.title || `${sh.name} ${type.toUpperCase()} Chart`,
                      labelCol: 'A',
                      valueCols: ['B', 'C', 'D', 'E'],
                      startRow: 2,
                      endRow: 6,
                      visible: true,
                    },
                  }))
                }
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37] capitalize"
              >
                <BarChart3 className="w-3.5 h-3.5 idrisi-accent-text" />
                {type} Chart
              </button>
            ))}
            {activeSheet.chartConfig?.visible && (
              <button
                type="button"
                onClick={() => updateActiveSheet((sh) => ({ ...sh, chartConfig: sh.chartConfig ? { ...sh.chartConfig, visible: false } : undefined }))}
                className="px-2.5 py-1.5 rounded text-red-400 hover:bg-red-500/10"
              >
                Hide Chart
              </button>
            )}
          </>
        )}

        {ribbonTab === 'Formulas' && (
          <div className="flex flex-wrap items-center gap-1.5">
            <FunctionSquare className="w-4 h-4 idrisi-accent-text mr-1" />
            {['SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN', 'IF', 'VLOOKUP', 'XLOOKUP'].map((fn) => (
              <button
                key={fn}
                type="button"
                onClick={() => handleQuickFormula(fn)}
                className="px-2.5 py-1 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37] font-mono text-[11px] font-medium"
              >
                ={fn}()
              </button>
            ))}
          </div>
        )}

        {ribbonTab === 'Data' && (
          <div className="flex flex-wrap items-center gap-2">
            <button type="button" onClick={() => handleSortCol('asc')} className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <ArrowUpAZ className="w-3.5 h-3.5" /> Sort A→Z
            </button>
            <button type="button" onClick={() => handleSortCol('desc')} className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
              <ArrowDownZA className="w-3.5 h-3.5" /> Sort Z→A
            </button>
            <button
              type="button"
              onClick={() => setShowFilterBar((v) => !v)}
              className={`inline-flex items-center gap-1 px-2.5 py-1.5 rounded border ${showFilterBar ? 'idrisi-accent-bg border-transparent font-semibold' : 'idrisi-border idrisi-surface'}`}
            >
              <Filter className="w-3.5 h-3.5" /> Filter Rows
            </button>
            <div className="flex items-center gap-1.5 pl-2 border-l idrisi-border">
              <Sparkles className="w-3.5 h-3.5 idrisi-accent-text" />
              <span className="text-[11px] idrisi-muted">If {selectedCell}</span>
              <select value={condOperator} onChange={(e) => setCondOperator(e.target.value as ConditionalRule['operator'])} className="px-1.5 py-1 rounded border idrisi-border idrisi-surface text-[11px]">
                <option value=">">&gt;</option>
                <option value="<">&lt;</option>
                <option value="=">=</option>
                <option value="contains">contains</option>
              </select>
              <input value={condVal} onChange={(e) => setCondVal(e.target.value)} className="w-20 px-1.5 py-1 rounded border idrisi-border idrisi-surface text-[11px]" />
              <select value={condBg} onChange={(e) => setCondBg(e.target.value)} className="px-1.5 py-1 rounded border idrisi-border idrisi-surface text-[11px]">
                <option value="rgba(22, 163, 74, 0.22)">Green</option>
                <option value="rgba(217, 119, 6, 0.24)">Amber</option>
                <option value="rgba(220, 38, 38, 0.22)">Red</option>
              </select>
              <button type="button" onClick={handleAddConditionalRule} className="px-2 py-1 rounded idrisi-accent-bg text-[11px] font-semibold">
                Highlight
              </button>
            </div>
          </div>
        )}

        {ribbonTab === 'View' && (
          <div className="flex items-center gap-3">
            <label className="inline-flex items-center gap-1.5 cursor-pointer">
              <input type="checkbox" checked={showGridlines} onChange={(e) => setShowGridlines(e.target.checked)} className="accent-[#D4AF37]" />
              Gridlines
            </label>
            <button type="button" onClick={() => window.print()} className="inline-flex items-center gap-1 px-2.5 py-1 rounded border idrisi-border idrisi-surface">
              <Printer className="w-3.5 h-3.5" /> Print Preview
            </button>
          </div>
        )}
      </div>

      <input ref={importRef} type="file" accept=".xlsx,.xls,.csv,.ods" className="hidden" onChange={handleImportFile} />

      {/* Formula Bar & Name Box */}
      <div className="no-print h-9 px-2.5 border-b idrisi-border idrisi-surface flex items-center gap-2 text-xs">
        <div className="w-16 h-6 px-2 rounded border idrisi-border idrisi-surface-alt flex items-center justify-center font-mono font-semibold idrisi-accent-text tabular-nums">
          {selEnd ? `${selectedCell}:${selEnd}` : selectedCell}
        </div>
        <span className="font-mono font-bold idrisi-muted px-1">fx</span>
        <input
          type="text"
          value={editingCell === selectedCell ? draftValue : activeRaw}
          onFocus={() => {
            setEditingCell(selectedCell);
            setDraftValue(activeRaw);
          }}
          onChange={(e) => setDraftValue(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              commitEdit();
              const p = parseCellRef(selectedCell);
              if (p && p.row + 1 < ROWS) setSelectedCell(makeCellKey(p.row + 1, p.col));
            } else if (e.key === 'Escape') {
              setEditingCell(null);
            }
          }}
          placeholder="Enter value or formula (e.g. =SUM(B2:E2), =XLOOKUP(...))"
          className="flex-1 min-w-0 h-6 px-2.5 rounded border idrisi-border idrisi-surface font-mono text-xs focus:outline-none focus:ring-1 focus:ring-[#D4AF37] select-text"
        />
      </div>

      {showFilterBar && (
        <div className="no-print px-3 py-1.5 border-b idrisi-border idrisi-surface-alt flex items-center gap-2 text-xs">
          <Filter className="w-3.5 h-3.5 idrisi-accent-text" />
          <input
            type="text"
            value={filterQuery}
            onChange={(e) => setFilterQuery(e.target.value)}
            placeholder="Filter visible rows by text..."
            className="w-64 px-2 py-1 rounded border idrisi-border idrisi-surface text-xs"
          />
          {filterQuery && (
            <button type="button" onClick={() => setFilterQuery('')} className="text-xs idrisi-muted hover:text-white">
              Clear
            </button>
          )}
        </div>
      )}

      {/* Main Grid + Optional Live Chart */}
      <div className="flex-1 overflow-auto relative print-only-area flex flex-col lg:flex-row gap-4 p-2">
        <div
          className="overflow-auto flex-1 border idrisi-border rounded-sm"
          style={{ fontSize: `${Math.round((12 * zoom) / 100)}px` }}
        >
          <table className="border-collapse table-fixed w-max min-w-full">
            <thead>
              <tr>
                <th className="w-10 h-7 sticky top-0 left-0 z-20 idrisi-surface-alt border-b border-r idrisi-border" />
                {Array.from({ length: COLS }).map((_, c) => (
                  <th
                    key={c}
                    style={{ width: activeSheet.colWidths[c] || 112 }}
                    className="h-7 sticky top-0 z-10 idrisi-surface-alt border-b border-r idrisi-border text-[11px] font-semibold idrisi-muted text-center"
                  >
                    {colIndexToLetter(c)}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {Array.from({ length: ROWS }).map((_, r) => {
                // Row filter logic (never hide row 1 header)
                if (filterQuery.trim() && r > 0) {
                  const q = filterQuery.trim().toLowerCase();
                  let match = false;
                  for (let c = 0; c < COLS; c++) {
                    const v = String(evaluateSheetCell(makeCellKey(r, c), activeSheet, workbook.sheets));
                    if (v.toLowerCase().includes(q)) {
                      match = true;
                      break;
                    }
                  }
                  if (!match) return null;
                }

                return (
                  <tr key={r}>
                    <td className="sticky left-0 z-10 idrisi-surface-alt border-b border-r idrisi-border text-[11px] idrisi-muted text-center font-mono tabular-nums h-7">
                      {r + 1}
                    </td>
                    {Array.from({ length: COLS }).map((_, c) => {
                      // Handle merged cells
                      const mergeOwner = activeSheet.merges.find(
                        (m) => r >= m.startRow && r <= m.endRow && c >= m.startCol && c <= m.endCol
                      );
                      if (mergeOwner && (r !== mergeOwner.startRow || c !== mergeOwner.startCol)) {
                        return null;
                      }
                      const rowSpan = mergeOwner ? mergeOwner.endRow - mergeOwner.startRow + 1 : undefined;
                      const colSpan = mergeOwner ? mergeOwner.endCol - mergeOwner.startCol + 1 : undefined;

                      const key = makeCellKey(r, c);
                      const isSelected = selectedCell === key;
                      const isEditing = editingCell === key;
                      const style = activeSheet.styles[key] || {};
                      const raw = activeSheet.cells[key] ?? '';
                      const evaluated = evaluateSheetCell(key, activeSheet, workbook.sheets);
                      const formatted = formatCellValue(evaluated, style);
                      const condStyle = getConditionalStyle(r, c, formatted);
                      const isError = typeof evaluated === 'string' && evaluated.startsWith('#') && evaluated.endsWith('!');

                      return (
                        <td
                          key={key}
                          rowSpan={rowSpan}
                          colSpan={colSpan}
                          onClick={(e) => {
                            if (e.shiftKey) {
                              setSelEnd(key);
                            } else {
                              if (editingCell && editingCell !== key) commitEdit();
                              setSelectedCell(key);
                              setSelEnd(null);
                            }
                          }}
                          onDoubleClick={() => startEdit(key)}
                          className={`h-7 px-2 relative tabular-nums whitespace-nowrap overflow-hidden text-ellipsis cursor-cell ${
                            showGridlines ? 'border-b border-r idrisi-border' : ''
                          } ${isSelected ? 'ring-2 ring-inset ring-[#D4AF37] z-[5]' : ''}`}
                          style={{
                            fontWeight: style.bold ? 700 : undefined,
                            fontStyle: style.italic ? 'italic' : undefined,
                            textDecoration: style.underline ? 'underline' : undefined,
                            color: isError ? '#ef4444' : style.color,
                            backgroundColor: style.bg,
                            textAlign: style.align || (typeof evaluated === 'number' ? 'right' : 'left'),
                            fontSize: style.fontSize ? `${style.fontSize}px` : undefined,
                            borderColor: style.border === 'all' || style.border === 'outer' ? '#D4AF37' : undefined,
                            borderBottomWidth: style.border === 'bottom' ? 2 : undefined,
                            borderBottomColor: style.border === 'bottom' ? '#D4AF37' : undefined,
                            ...condStyle,
                          }}
                          title={raw && raw.startsWith('=') ? `${key}: ${raw}` : undefined}
                        >
                          {isEditing ? (
                            <input
                              autoFocus
                              value={draftValue}
                              onChange={(e) => setDraftValue(e.target.value)}
                              onBlur={commitEdit}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') {
                                  commitEdit();
                                  if (r + 1 < ROWS) setSelectedCell(makeCellKey(r + 1, c));
                                } else if (e.key === 'Tab') {
                                  e.preventDefault();
                                  commitEdit();
                                  if (c + 1 < COLS) setSelectedCell(makeCellKey(r, c + 1));
                                } else if (e.key === 'Escape') {
                                  setEditingCell(null);
                                }
                              }}
                              className="absolute inset-0 w-full h-full px-1.5 idrisi-surface text-inherit font-mono text-xs focus:outline-none select-text"
                            />
                          ) : (
                            formatted
                          )}
                        </td>
                      );
                    })}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        {/* Live Embedded Chart Panel */}
        {activeSheet.chartConfig?.visible && chartData.length > 0 && (
          <div className="lg:w-[390px] shrink-0 border idrisi-border rounded-md p-4 idrisi-surface-alt flex flex-col gap-3 max-h-[380px]">
            <div className="flex items-center justify-between gap-2">
              <input
                value={activeSheet.chartConfig.title}
                onChange={(e) =>
                  updateActiveSheet(
                    (sh) => ({ ...sh, chartConfig: sh.chartConfig ? { ...sh.chartConfig, title: e.target.value } : undefined }),
                    false
                  )
                }
                className="text-xs font-semibold font-display bg-transparent border-b border-transparent focus:border-[#D4AF37] focus:outline-none flex-1 min-w-0"
              />
              <select
                value={activeSheet.chartConfig.type}
                onChange={(e) =>
                  updateActiveSheet((sh) => ({
                    ...sh,
                    chartConfig: sh.chartConfig ? { ...sh.chartConfig, type: e.target.value as 'bar' | 'line' | 'pie' | 'area' } : undefined,
                  }))
                }
                className="text-[11px] px-1.5 py-0.5 rounded border idrisi-border idrisi-surface"
              >
                <option value="bar">Bar</option>
                <option value="line">Line</option>
                <option value="area">Area</option>
                <option value="pie">Pie</option>
              </select>
            </div>
            <div className="flex-1 min-h-[260px]">
              <ResponsiveContainer width="100%" height="100%">
                {activeSheet.chartConfig.type === 'bar' ? (
                  <BarChart data={chartData}>
                    <CartesianGrid strokeDasharray="3 3" stroke="rgba(148,163,184,0.2)" />
                    <XAxis dataKey="name" tick={{ fontSize: 10, fill: '#94a3b8' }} />
                    <YAxis tick={{ fontSize: 10, fill: '#94a3b8' }} />
                    <Tooltip contentStyle={{ backgroundColor: '#0B162C', border: '1px solid #D4AF37', fontSize: 11 }} />
                    <Legend wrapperStyle={{ fontSize: 10 }} />
                    {chartSeriesKeys.map((k, i) => (
                      <Bar key={k} dataKey={k} fill={CHART_COLORS[i % CHART_COLORS.length]} radius={[2, 2, 0, 0]} />
                    ))}
                  </BarChart>
                ) : activeSheet.chartConfig.type === 'line' ? (
                  <LineChart data={chartData}>
                    <CartesianGrid strokeDasharray="3 3" stroke="rgba(148,163,184,0.2)" />
                    <XAxis dataKey="name" tick={{ fontSize: 10, fill: '#94a3b8' }} />
                    <YAxis tick={{ fontSize: 10, fill: '#94a3b8' }} />
                    <Tooltip contentStyle={{ backgroundColor: '#0B162C', border: '1px solid #D4AF37', fontSize: 11 }} />
                    <Legend wrapperStyle={{ fontSize: 10 }} />
                    {chartSeriesKeys.map((k, i) => (
                      <Line key={k} type="monotone" dataKey={k} stroke={CHART_COLORS[i % CHART_COLORS.length]} strokeWidth={2} />
                    ))}
                  </LineChart>
                ) : activeSheet.chartConfig.type === 'area' ? (
                  <AreaChart data={chartData}>
                    <CartesianGrid strokeDasharray="3 3" stroke="rgba(148,163,184,0.2)" />
                    <XAxis dataKey="name" tick={{ fontSize: 10, fill: '#94a3b8' }} />
                    <YAxis tick={{ fontSize: 10, fill: '#94a3b8' }} />
                    <Tooltip contentStyle={{ backgroundColor: '#0B162C', border: '1px solid #D4AF37', fontSize: 11 }} />
                    <Legend wrapperStyle={{ fontSize: 10 }} />
                    {chartSeriesKeys.map((k, i) => (
                      <Area key={k} type="monotone" dataKey={k} stroke={CHART_COLORS[i % CHART_COLORS.length]} fill={CHART_COLORS[i % CHART_COLORS.length]} fillOpacity={0.22} />
                    ))}
                  </AreaChart>
                ) : (
                  <PieChart>
                    <Tooltip contentStyle={{ backgroundColor: '#0B162C', border: '1px solid #D4AF37', fontSize: 11 }} />
                    <Legend wrapperStyle={{ fontSize: 10 }} />
                    <Pie
                      data={chartData}
                      dataKey={chartSeriesKeys[0] || 'Q1 Sales'}
                      nameKey="name"
                      cx="50%"
                      cy="50%"
                      outerRadius={82}
                    >
                      {chartData.map((_, i) => (
                        <Cell key={i} fill={CHART_COLORS[i % CHART_COLORS.length]} />
                      ))}
                    </Pie>
                  </PieChart>
                )}
              </ResponsiveContainer>
            </div>
          </div>
        )}
      </div>

      {/* Sheet Tabs + Status Bar */}
      <div className="no-print h-8 px-2.5 border-t idrisi-border idrisi-surface-alt flex items-center justify-between gap-3 text-xs">
        <div className="flex items-center gap-1 overflow-x-auto min-w-0">
          <button
            type="button"
            onClick={addSheetTab}
            title="Add worksheet"
            className="p-1 rounded hover:bg-[#D4AF37]/20 shrink-0"
          >
            <Plus className="w-3.5 h-3.5" />
          </button>
          {workbook.sheets.map((sh) => (
            <div
              key={sh.id}
              onClick={() => commitWorkbook({ ...workbook, activeSheetId: sh.id }, false)}
              onDoubleClick={() => {
                setRenamingSheetId(sh.id);
                setRenameDraft(sh.name);
              }}
              className={`group flex items-center gap-1.5 px-2.5 py-0.5 rounded-t cursor-pointer border-b-2 transition-colors whitespace-nowrap ${
                sh.id === activeSheet.id
                  ? 'idrisi-surface font-semibold idrisi-accent-text border-[#D4AF37]'
                  : 'idrisi-muted border-transparent hover:text-white'
              }`}
            >
              {renamingSheetId === sh.id ? (
                <input
                  autoFocus
                  value={renameDraft}
                  onChange={(e) => setRenameDraft(e.target.value)}
                  onBlur={() => {
                    if (renameDraft.trim()) {
                      commitWorkbook({
                        ...workbook,
                        sheets: workbook.sheets.map((s) => (s.id === sh.id ? { ...s, name: renameDraft.trim() } : s)),
                      });
                    }
                    setRenamingSheetId(null);
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') (e.target as HTMLInputElement).blur();
                  }}
                  className="w-24 bg-transparent border-b border-[#D4AF37] focus:outline-none text-xs"
                />
              ) : (
                <span>{sh.name}</span>
              )}
              {workbook.sheets.length > 1 && (
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    deleteSheetTab(sh.id);
                  }}
                  title="Delete sheet"
                  className="opacity-0 group-hover:opacity-100 hover:text-red-400"
                >
                  <Trash2 className="w-3 h-3" />
                </button>
              )}
            </div>
          ))}
        </div>

        <div className="flex items-center gap-4 shrink-0 text-[11px] idrisi-muted tabular-nums">
          {selectionStats && (
            <span className="hidden sm:inline">
              Avg: {selectionStats.avg.toFixed(2)} · Count: {selectionStats.count} · Sum: {selectionStats.sum.toFixed(2)}
            </span>
          )}
          <div className="flex items-center gap-1.5">
            <span>{zoom}%</span>
            <input
              type="range"
              min={75}
              max={140}
              step={5}
              value={zoom}
              onChange={(e) => setZoom(Number(e.target.value))}
              className="w-20 accent-[#D4AF37]"
              aria-label="Zoom level"
            />
          </div>
        </div>
      </div>
    </div>
  );
};
