import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Database,
  Plus,
  Trash2,
  Download,
  Upload,
  Search,
  ArrowUpDown,
  Terminal,
  Play,
  Table2,
  ShieldCheck,
} from 'lucide-react';
import { DatabaseFile, DataColumn, DataTable } from '../../types/office';
import { uid } from '../../lib/storage';

interface IdrisiDataProps {
  db: DatabaseFile;
  onUpdate: (db: DatabaseFile) => void;
  onContextChange: (summary: string) => void;
  onToast: (msg: string) => void;
}

export const IdrisiData: React.FC<IdrisiDataProps> = ({ db, onUpdate, onContextChange, onToast }) => {
  const [activeTableId, setActiveTableId] = useState(db.tables[0]?.id || '');
  const [searchQuery, setSearchQuery] = useState('');
  const [sortCol, setSortCol] = useState<string | null>(null);
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('asc');
  const [showSql, setShowSql] = useState(false);
  const [sqlText, setSqlText] = useState('SELECT * FROM clients LIMIT 10;');
  const [sqlResult, setSqlResult] = useState<{ cols: string[]; rows: Record<string, unknown>[]; error?: string } | null>(null);
  const [newTableName, setNewTableName] = useState('');
  const [creatingTable, setCreatingTable] = useState(false);
  const [newColName, setNewColName] = useState('');
  const [newColType, setNewColType] = useState<DataColumn['type']>('TEXT');
  const importRef = useRef<HTMLInputElement>(null);
  const restoreRef = useRef<HTMLInputElement>(null);

  const activeTable = useMemo(
    () => db.tables.find((t) => t.id === activeTableId) || db.tables[0],
    [db.tables, activeTableId]
  );

  useEffect(() => {
    if (!activeTable) return;
    const cols = activeTable.columns.map((c) => `${c.name} (${c.type})`).join(', ');
    const sample = activeTable.rows.slice(0, 8).map((r) => JSON.stringify(r)).join('\n');
    onContextChange(`Database: ${db.title}\nTable: ${activeTable.name}\nColumns: ${cols}\nRows (${activeTable.rows.length}):\n${sample}`);
  }, [db.title, activeTable, onContextChange]);

  const displayedRows = useMemo(() => {
    if (!activeTable) return [];
    const q = searchQuery.trim().toLowerCase();
    let list = activeTable.rows.map((r, originalIndex) => ({ r, originalIndex }));
    if (q) {
      list = list.filter(({ r }) => Object.values(r).some((v) => String(v ?? '').toLowerCase().includes(q)));
    }
    if (sortCol) {
      list = [...list].sort((a, b) => {
        const av = a.r[sortCol];
        const bv = b.r[sortCol];
        const an = Number(av);
        const bn = Number(bv);
        if (!Number.isNaN(an) && !Number.isNaN(bn) && av !== '' && bv !== '') {
          return sortDir === 'asc' ? an - bn : bn - an;
        }
        return sortDir === 'asc' ? String(av ?? '').localeCompare(String(bv ?? '')) : String(bv ?? '').localeCompare(String(av ?? ''));
      });
    }
    return list;
  }, [activeTable, searchQuery, sortCol, sortDir]);

  const updateTable = (updater: (t: DataTable) => DataTable) => {
    if (!activeTable) return;
    onUpdate({
      ...db,
      updatedAt: Date.now(),
      tables: db.tables.map((t) => (t.id === activeTable.id ? updater(t) : t)),
    });
  };

  const addRecord = () => {
    if (!activeTable) return;
    const emptyRow: Record<string, string | number | boolean> = {};
    activeTable.columns.forEach((c) => {
      if (c.primaryKey && c.type === 'INTEGER') {
        const maxId = activeTable.rows.reduce((m, r) => Math.max(m, Number(r[c.name]) || 0), 0);
        emptyRow[c.name] = maxId + 1;
      } else if (c.type === 'INTEGER' || c.type === 'REAL') {
        emptyRow[c.name] = 0;
      } else if (c.type === 'BOOLEAN') {
        emptyRow[c.name] = false;
      } else {
        emptyRow[c.name] = '';
      }
    });
    updateTable((t) => ({ ...t, rows: [...t.rows, emptyRow] }));
  };

  const deleteRecord = (idx: number) => {
    updateTable((t) => ({ ...t, rows: t.rows.filter((_, i) => i !== idx) }));
    onToast('Record removed.');
  };

  const createTable = () => {
    const clean = newTableName.trim().replace(/[^a-zA-Z0-9_]/g, '_');
    if (!clean) return;
    const t: DataTable = {
      id: uid('tbl'),
      name: clean,
      columns: [
        { name: 'id', type: 'INTEGER', primaryKey: true },
        { name: 'name', type: 'TEXT' },
        { name: 'notes', type: 'TEXT' },
      ],
      rows: [],
    };
    onUpdate({ ...db, tables: [...db.tables, t], updatedAt: Date.now() });
    setActiveTableId(t.id);
    setNewTableName('');
    setCreatingTable(false);
    onToast(`Created table "${clean}"`);
  };

  const addColumn = () => {
    const clean = newColName.trim().replace(/[^a-zA-Z0-9_]/g, '_');
    if (!clean || !activeTable) return;
    if (activeTable.columns.some((c) => c.name.toLowerCase() === clean.toLowerCase())) {
      onToast('Column name already exists.');
      return;
    }
    updateTable((t) => ({
      ...t,
      columns: [...t.columns, { name: clean, type: newColType }],
      rows: t.rows.map((r) => ({ ...r, [clean]: newColType === 'INTEGER' || newColType === 'REAL' ? 0 : '' })),
    }));
    setNewColName('');
  };

  const handleSort = (colName: string) => {
    if (sortCol === colName) setSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    else {
      setSortCol(colName);
      setSortDir('asc');
    }
  };

  const exportTableData = (format: 'csv' | 'xlsx') => {
    if (!activeTable) return;
    const ws = XLSX.utils.json_to_sheet(activeTable.rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, activeTable.name.slice(0, 31));
    XLSX.writeFile(wb, `${activeTable.name}.${format}`, { bookType: format });
    onToast(`Exported ${activeTable.name}.${format}`);
  };

  const exportSqliteDump = () => {
    const lines: string[] = [`-- IDRISI DATA SQLite Export`, `-- Database: ${db.title}`, `-- Exported: ${new Date().toISOString()}`, ''];
    db.tables.forEach((t) => {
      const colDefs = t.columns.map((c) => `"${c.name}" ${c.type}${c.primaryKey ? ' PRIMARY KEY' : ''}`).join(', ');
      lines.push(`CREATE TABLE IF NOT EXISTS "${t.name}" (${colDefs});`);
      t.rows.forEach((r) => {
        const cols = t.columns.map((c) => `"${c.name}"`).join(', ');
        const vals = t.columns
          .map((c) => {
            const v = r[c.name];
            if (typeof v === 'number') return String(v);
            if (typeof v === 'boolean') return v ? '1' : '0';
            return `'${String(v ?? '').replace(/'/g, "''")}'`;
          })
          .join(', ');
        lines.push(`INSERT INTO "${t.name}" (${cols}) VALUES (${vals});`);
      });
      lines.push('');
    });
    const blob = new Blob([lines.join('\n')], { type: 'application/sql;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${db.title.replace(/\.(sqlite|db)$/i, '')}.sql`;
    a.click();
    URL.revokeObjectURL(url);
    onToast('Exported SQLite .sql script.');
  };

  const backupJson = () => {
    const blob = new Blob([JSON.stringify(db, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${db.title.replace(/\.(sqlite|db)$/i, '')}_backup.json`;
    a.click();
    URL.revokeObjectURL(url);
    onToast('Database backup saved.');
  };

  const handleImportCsvOrXlsx = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json<Record<string, string | number | boolean>>(ws, { defval: '' });
      if (!rows.length) {
        onToast('No rows found in uploaded file.');
        return;
      }
      const cols: DataColumn[] = Object.keys(rows[0]).map((name, i) => ({
        name,
        type: typeof rows[0][name] === 'number' ? 'REAL' : 'TEXT',
        primaryKey: i === 0,
      }));
      const cleanName = file.name.replace(/\.[^.]+$/, '').replace(/[^a-zA-Z0-9_]/g, '_') || 'imported_table';
      const newTbl: DataTable = { id: uid('tbl'), name: cleanName, columns: cols, rows };
      onUpdate({ ...db, tables: [...db.tables, newTbl], updatedAt: Date.now() });
      setActiveTableId(newTbl.id);
      onToast(`Imported ${rows.length} records into "${cleanName}"`);
    } catch {
      onToast('Could not import file. Use CSV or XLSX format.');
    }
    e.target.value = '';
  };

  const handleRestoreDb = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const parsed = JSON.parse(await file.text()) as DatabaseFile;
      if (!Array.isArray(parsed.tables)) throw new Error('Invalid database backup');
      onUpdate({ ...parsed, updatedAt: Date.now() });
      setActiveTableId(parsed.tables[0]?.id || '');
      onToast('Database restored from backup.');
    } catch {
      onToast('Invalid JSON database backup file.');
    }
    e.target.value = '';
  };

  // Safe read-only SQL SELECT runner
  const runSqlQuery = () => {
    const raw = sqlText.trim().replace(/;$/, '');
    const m = /^SELECT\s+(.+?)\s+FROM\s+"?([A-Za-z0-9_]+)"?(?:\s+WHERE\s+(.+?))?(?:\s+ORDER\s+BY\s+"?([A-Za-z0-9_]+)"?(?:\s+(ASC|DESC))?)?(?:\s+LIMIT\s+(\d+))?$/i.exec(raw);
    if (!m) {
      setSqlResult({ cols: [], rows: [], error: 'Supported syntax: SELECT * | col1, col2 FROM table [WHERE col = val] [ORDER BY col ASC|DESC] [LIMIT n]' });
      return;
    }
    const [, selectPart, tblName, whereClause, orderCol, orderDir, limitStr] = m;
    const tbl = db.tables.find((t) => t.name.toLowerCase() === tblName.toLowerCase());
    if (!tbl) {
      setSqlResult({ cols: [], rows: [], error: `Table "${tblName}" not found.` });
      return;
    }
    let rows = [...tbl.rows];
    if (whereClause) {
      const wm = /^"?([A-Za-z0-9_]+)"?\s*(=|!=|<>|>|<|>=|<=|LIKE)\s*(.+)$/i.exec(whereClause.trim());
      if (wm) {
        const [, col, op, valRaw] = wm;
        const valClean = valRaw.trim().replace(/^'|'$/g, '').replace(/^"|"$/g, '');
        rows = rows.filter((r) => {
          const rv = r[col];
          const rn = Number(rv);
          const vn = Number(valClean);
          const upperOp = op.toUpperCase();
          if (upperOp === 'LIKE') {
            return String(rv ?? '').toLowerCase().includes(valClean.replace(/%/g, '').toLowerCase());
          }
          if (upperOp === '=') return String(rv ?? '').toLowerCase() === valClean.toLowerCase();
          if (upperOp === '!=' || upperOp === '<>') return String(rv ?? '').toLowerCase() !== valClean.toLowerCase();
          if (upperOp === '>') return rn > vn;
          if (upperOp === '<') return rn < vn;
          if (upperOp === '>=') return rn >= vn;
          if (upperOp === '<=') return rn <= vn;
          return true;
        });
      }
    }
    if (orderCol) {
      const dir = (orderDir || 'ASC').toUpperCase();
      rows.sort((a, b) => {
        const av = a[orderCol];
        const bv = b[orderCol];
        const an = Number(av);
        const bn = Number(bv);
        if (!Number.isNaN(an) && !Number.isNaN(bn)) return dir === 'ASC' ? an - bn : bn - an;
        return dir === 'ASC' ? String(av ?? '').localeCompare(String(bv ?? '')) : String(bv ?? '').localeCompare(String(av ?? ''));
      });
    }
    if (limitStr) {
      rows = rows.slice(0, Number(limitStr));
    }
    const cols = selectPart.trim() === '*' ? tbl.columns.map((c) => c.name) : selectPart.split(',').map((s) => s.trim().replace(/"/g, ''));
    setSqlResult({ cols, rows });
  };

  return (
    <div className="h-full flex flex-col idrisi-surface">
      {/* Toolbar */}
      <div className="min-h-[46px] px-3 py-1.5 border-b idrisi-border idrisi-surface-alt flex flex-wrap items-center gap-1.5 text-xs">
        <button type="button" onClick={addRecord} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded idrisi-accent-bg font-semibold">
          <Plus className="w-3.5 h-3.5" /> Add Record
        </button>
        <button type="button" onClick={() => setShowSql((v) => !v)} className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border ${showSql ? 'idrisi-accent-soft border-[#D4AF37] idrisi-accent-text font-semibold' : 'idrisi-border idrisi-surface'}`}>
          <Terminal className="w-3.5 h-3.5" /> SQL Console
        </button>
        <button type="button" onClick={() => importRef.current?.click()} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
          <Upload className="w-3.5 h-3.5" /> Import CSV/XLSX
        </button>
        <button type="button" onClick={() => exportTableData('csv')} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
          <Download className="w-3.5 h-3.5" /> Export CSV
        </button>
        <button type="button" onClick={() => exportTableData('xlsx')} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
          <Download className="w-3.5 h-3.5" /> Export XLSX
        </button>
        <button type="button" onClick={exportSqliteDump} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
          <Database className="w-3.5 h-3.5" /> Export .SQL
        </button>
        <button type="button" onClick={backupJson} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
          <ShieldCheck className="w-3.5 h-3.5" /> Backup
        </button>
        <button type="button" onClick={() => restoreRef.current?.click()} className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded border idrisi-border idrisi-surface hover:border-[#D4AF37]">
          Restore
        </button>
        <div className="ml-auto relative">
          <Search className="w-3.5 h-3.5 idrisi-muted absolute left-2.5 top-1/2 -translate-y-1/2" />
          <input
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Filter records..."
            className="pl-8 pr-2.5 py-1 rounded border idrisi-border idrisi-surface text-xs w-44"
          />
        </div>
      </div>

      <input ref={importRef} type="file" accept=".csv,.xlsx,.xls" className="hidden" onChange={handleImportCsvOrXlsx} />
      <input ref={restoreRef} type="file" accept=".json" className="hidden" onChange={handleRestoreDb} />

      <div className="flex-1 flex min-h-0 overflow-hidden">
        {/* Tables Sidebar */}
        <aside className="w-52 shrink-0 border-r idrisi-border idrisi-surface-alt p-3 flex flex-col gap-2 overflow-y-auto">
          <div className="flex items-center justify-between pb-1.5 border-b idrisi-border">
            <span className="text-xs font-semibold idrisi-muted">Tables</span>
            <button type="button" onClick={() => setCreatingTable((v) => !v)} className="p-1 rounded hover:bg-[#D4AF37]/20" title="New table">
              <Plus className="w-3.5 h-3.5" />
            </button>
          </div>
          {creatingTable && (
            <div className="flex gap-1">
              <input
                value={newTableName}
                onChange={(e) => setNewTableName(e.target.value)}
                onKeyDown={(e) => e.key === 'Enter' && createTable()}
                placeholder="table_name"
                className="flex-1 min-w-0 px-2 py-1 text-xs rounded border idrisi-border idrisi-surface"
              />
              <button type="button" onClick={createTable} className="px-2 py-1 rounded idrisi-accent-bg text-xs font-semibold">Add</button>
            </div>
          )}
          {db.tables.map((t) => (
            <div
              key={t.id}
              onClick={() => {
                setActiveTableId(t.id);
                setSqlText(`SELECT * FROM ${t.name} LIMIT 10;`);
              }}
              className={`group flex items-center justify-between px-2.5 py-2 rounded text-xs cursor-pointer transition-colors ${
                activeTable?.id === t.id ? 'idrisi-accent-soft idrisi-accent-text font-semibold' : 'hover:bg-white/5 idrisi-muted'
              }`}
            >
              <div className="flex items-center gap-2 min-w-0">
                <Table2 className="w-3.5 h-3.5 shrink-0" />
                <span className="truncate">{t.name}</span>
              </div>
              <span className="text-[10px] tabular-nums">{t.rows.length}</span>
            </div>
          ))}

          {/* Add Column */}
          {activeTable && (
            <div className="mt-auto pt-3 border-t idrisi-border space-y-1.5">
              <div className="text-[11px] font-semibold idrisi-muted">Add Column</div>
              <input
                value={newColName}
                onChange={(e) => setNewColName(e.target.value)}
                placeholder="column_name"
                className="w-full px-2 py-1 text-xs rounded border idrisi-border idrisi-surface"
              />
              <div className="flex gap-1">
                <select value={newColType} onChange={(e) => setNewColType(e.target.value as DataColumn['type'])} className="flex-1 px-1.5 py-1 text-xs rounded border idrisi-border idrisi-surface">
                  <option value="TEXT">TEXT</option>
                  <option value="INTEGER">INTEGER</option>
                  <option value="REAL">REAL</option>
                  <option value="DATE">DATE</option>
                </select>
                <button type="button" onClick={addColumn} className="px-2.5 py-1 rounded idrisi-accent-bg text-xs font-semibold">Add</button>
              </div>
            </div>
          )}
        </aside>

        {/* Main Data Grid & SQL Runner */}
        <div className="flex-1 flex flex-col min-w-0 overflow-hidden">
          {showSql && (
            <div className="border-b idrisi-border idrisi-surface-alt p-3 space-y-2">
              <div className="flex gap-2">
                <input
                  value={sqlText}
                  onChange={(e) => setSqlText(e.target.value)}
                  onKeyDown={(e) => e.key === 'Enter' && runSqlQuery()}
                  className="flex-1 px-3 py-1.5 rounded border idrisi-border idrisi-surface font-mono text-xs"
                  placeholder="SELECT * FROM clients WHERE seats > 100 ORDER BY annual_value DESC LIMIT 10"
                />
                <button type="button" onClick={runSqlQuery} className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded idrisi-accent-bg text-xs font-semibold">
                  <Play className="w-3.5 h-3.5" /> Run Query
                </button>
              </div>
              {sqlResult && (
                sqlResult.error ? (
                  <p className="text-xs text-red-400">{sqlResult.error}</p>
                ) : (
                  <div className="max-h-36 overflow-auto border idrisi-border rounded text-xs">
                    <table className="w-full text-left border-collapse">
                      <thead>
                        <tr className="idrisi-surface border-b idrisi-border">
                          {sqlResult.cols.map((c) => <th key={c} className="px-2.5 py-1.5 font-mono font-semibold">{c}</th>)}
                        </tr>
                      </thead>
                      <tbody className="divide-y idrisi-border">
                        {sqlResult.rows.map((r, i) => (
                          <tr key={i}>
                            {sqlResult.cols.map((c) => <td key={c} className="px-2.5 py-1 tabular-nums">{String(r[c] ?? '')}</td>)}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )
              )}
            </div>
          )}

          <div className="flex-1 overflow-auto p-3">
            {activeTable ? (
              <div className="border idrisi-border rounded overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="idrisi-surface-alt border-b idrisi-border">
                      {activeTable.columns.map((c) => (
                        <th
                          key={c.name}
                          onClick={() => handleSort(c.name)}
                          className="px-3 py-2 font-semibold cursor-pointer hover:text-[#D4AF37] whitespace-nowrap"
                        >
                          <div className="flex items-center gap-1.5">
                            <span>{c.name}</span>
                            <span className="text-[10px] font-mono idrisi-muted">{c.type}</span>
                            <ArrowUpDown className="w-3 h-3 idrisi-muted" />
                          </div>
                        </th>
                      ))}
                      <th className="px-3 py-2 w-12 text-right" />
                    </tr>
                  </thead>
                  <tbody className="divide-y idrisi-border">
                    {displayedRows.map(({ r, originalIndex }) => (
                      <tr key={originalIndex} className="hover:bg-[#D4AF37]/5">
                        {activeTable.columns.map((c) => (
                          <td key={c.name} className="px-1.5 py-1">
                            <input
                              value={String(r[c.name] ?? '')}
                              onChange={(e) => {
                                const rawVal = e.target.value;
                                const coerced =
                                  c.type === 'INTEGER' || c.type === 'REAL'
                                    ? rawVal === '' ? '' : Number.isNaN(Number(rawVal)) ? rawVal : Number(rawVal)
                                    : rawVal;
                                updateTable((t) => ({
                                  ...t,
                                  rows: t.rows.map((row, idx) => (idx === originalIndex ? { ...row, [c.name]: coerced } : row)),
                                }));
                              }}
                              className={`w-full px-2 py-1 rounded bg-transparent hover:bg-white/5 focus:bg-black/20 focus:outline-none focus:ring-1 focus:ring-[#D4AF37] tabular-nums ${
                                c.type === 'INTEGER' || c.type === 'REAL' ? 'text-right font-mono' : ''
                              }`}
                            />
                          </td>
                        ))}
                        <td className="px-2 py-1 text-right">
                          <button type="button" onClick={() => deleteRecord(originalIndex)} title="Delete record" className="p-1 rounded idrisi-muted hover:text-red-400">
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            ) : (
              <p className="text-xs idrisi-muted p-4">Create a table to begin storing structured records.</p>
            )}
          </div>
        </div>
      </div>

      {/* Status Bar */}
      <div className="h-7 px-3 border-t idrisi-border idrisi-surface-alt flex items-center justify-between text-[11px] idrisi-muted tabular-nums">
        <span>{db.title} · {activeTable ? `${activeTable.name}: ${displayedRows.length} / ${activeTable.rows.length} rows` : 'No table selected'}</span>
        <span>{db.tables.length} tables · SQLite-compatible schema</span>
      </div>
    </div>
  );
};
