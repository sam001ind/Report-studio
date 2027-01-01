import { useState, useMemo, useDeferredValue } from 'react';
import * as XLSX from 'xlsx';
import ToolTopBar from '../components/ToolTopBar';
import { 
  parseDobYMD, 
  parseDobDMY,
  formatDobYYMMDD 
} from '../utils/dateHelpers';
import { neutralizeFormulaCell } from '../utils/securityGuard';
import { readDatabaseDump } from '../utils/sqlDump';
import {
  Upload,
  Database,
  FileSpreadsheet,
  Download,
  Search,
  CheckCircle2,
  AlertCircle,
  Table as TableIcon,
  Terminal,
  Info
} from 'lucide-react';

const EXCEL_MAX_ROWS = 1048575;
const EXCEL_MAX_CHARS = 32767;

const uniqueSheetName = (name, used) => {
  const clean = name.replace(/[:\\/?*[\]]/g, '_').replace(/^'|'$/g, '_') || 'Table';
  let out = clean.slice(0, 31);
  for (let n = 2; used.has(out.toLowerCase()); n++) out = `${clean.slice(0, 31 - String(n).length - 1)}_${n}`;
  used.add(out.toLowerCase());
  return out;
};

const DatabaseDumpExtractorPage = () => {

  const [dumpFile, setDumpFile] = useState(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [statusMsg, setStatusMsg] = useState('Upload a PostgreSQL or SQL database dump / backup file (.sql, .dump, .gz, .zip)');
  const [statusType, setStatusType] = useState('normal'); // 'normal' | 'error' | 'success'

  // Parsed Tables: { [tableName: string]: { cols: string[], rows: any[][] } }
  const [tablesData, setTablesData] = useState({});
  const [activeTable, setActiveTable] = useState('');
  const [searchQuery, setSearchQuery] = useState('');
  const deferredSearchQuery = useDeferredValue(searchQuery);
  const [copiedCmd, setCopiedCmd] = useState(false);
  const [dobFormat, setDobFormat] = useState('yy-mm-dd'); // 'yy-mm-dd' | 'yyyy-mm-dd' | 'dd/mm/yyyy' | 'raw'

  // Format DOB values into requested format (e.g. yy-mm-dd: 08-12-22)
  const formatDobVal = (val, targetFormat = 'yy-mm-dd') => {
    if (!val || targetFormat === 'raw') return val;
    if (targetFormat === 'yyyy-mm-dd') {
      return parseDobYMD(val);
    }
    if (targetFormat === 'dd/mm/yyyy') {
      return parseDobDMY(val);
    }
    if (targetFormat === 'yy-mm-dd') {
      return formatDobYYMMDD(val);
    }
    return String(val).trim();
  };

  // Main File Upload Handler
  const handleFileUpload = async (e) => {
    const file = e.target.files[0];
    e.target.value = ''; // so the same file can be picked again
    if (!file) return;

    setDumpFile(file);
    setTablesData({});
    setActiveTable('');
    setSearchQuery('');
    setIsProcessing(true);
    setStatusMsg(`Scanning and extracting dump file: ${file.name} (${(file.size / (1024 * 1024)).toFixed(2)} MB)...`);
    setStatusType('normal');

    try {
      const parsedTables = await readDatabaseDump(file, (part) =>
        setStatusMsg(`Reading ${file.name}: ${Math.round(part * 100)}%`)
      );
      const found = Object.keys(parsedTables);
      if (found.length === 0) {
        setStatusMsg(`No table rows were found in ${file.name}. Check that the backup was made with its data, not only the structure.`);
        setStatusType('error');
      } else {
        // Open on a table that has rows
        setActiveTable(found.find((n) => parsedTables[n].rows.length > 0) || found[0]);
        const totalRows = found.reduce((sum, n) => sum + parsedTables[n].rows.length, 0);
        setStatusMsg(`Extracted ${found.length} table${found.length === 1 ? '' : 's'} with ${totalRows.toLocaleString()} rows.`);
        setStatusType('success');
      }
      setTablesData(parsedTables);
    } catch (err) {
      console.error(err);
      setStatusMsg(`Could not read ${file.name}. ${err.message}`);
      setStatusType('error');
    } finally {
      setIsProcessing(false);
    }
  };

  const tableNames = Object.keys(tablesData);
  const currentTableData = activeTable && tablesData[activeTable] ? tablesData[activeTable] : { cols: [], rows: [] };

  // Filtered rows for active table
  const filteredRows = useMemo(() => {
    if (!currentTableData.rows || currentTableData.rows.length === 0) return [];
    if (!deferredSearchQuery.trim()) return currentTableData.rows;

    const q = deferredSearchQuery.toLowerCase().trim();
    return currentTableData.rows.filter(row => {
      return row.some(cell => cell && String(cell).toLowerCase().includes(q));
    });
  }, [currentTableData.rows, deferredSearchQuery]);

  const isDobCol = (col) => ['dob', 'dateofbirth', 'birthdate'].includes(String(col).toLowerCase().replace(/[\s_]/g, ''));

  const fileBase = () => (dumpFile ? dumpFile.name.replace(/(\.[a-z0-9]{1,5}){1,2}$/i, '') : 'database_dump');

  // Every cell is written as text, so leading zeroes and long IDs stay as they are
  const exportToExcel = (exportAll = true) => {
    if (tableNames.length === 0) return;
    try {
      const wb = XLSX.utils.book_new();
      const used = new Set();
      let shortened = 0;

      (exportAll ? tableNames : [activeTable]).forEach((tname) => {
        const t = tablesData[tname];
        if (!t || !t.cols.length) return;
        const dobCols = t.cols.map(isDobCol);
        const cell = (value, c) => {
          if (value === null || value === undefined) return '';
          const text = String(dobCols[c] ? formatDobVal(value, dobFormat) : value);
          if (text.length <= EXCEL_MAX_CHARS) return text;
          shortened++;
          return text.slice(0, EXCEL_MAX_CHARS);
        };
        const cols = t.cols.map((col, c) => {
          let widest = String(col).length;
          for (let r = 0; r < Math.min(200, t.rows.length); r++) widest = Math.max(widest, String(t.rows[r][c] ?? '').length);
          return { wch: Math.min(50, Math.max(12, widest + 3)) };
        });

        // A sheet holds 1,048,576 rows; a longer table goes on in a second sheet
        for (let start = 0; start === 0 || start < t.rows.length; start += EXCEL_MAX_ROWS) {
          const ws = XLSX.utils.aoa_to_sheet([t.cols, ...t.rows.slice(start, start + EXCEL_MAX_ROWS).map((row) => row.map(cell))]);
          ws['!cols'] = cols;
          XLSX.utils.book_append_sheet(wb, ws, uniqueSheetName(tname, used));
        }
      });

      XLSX.writeFile(wb, `${fileBase()}${exportAll ? '' : `_${activeTable}`}_extracted.xlsx`, { compression: true });
      if (shortened) {
        setStatusMsg(`Excel file saved. ${shortened} value${shortened === 1 ? ' was' : 's were'} longer than Excel allows (32,767 letters) and had to be cut. The CSV has them in full.`);
        setStatusType('normal');
      }
    } catch (err) {
      console.error(err);
      setStatusMsg(`The Excel file could not be made: ${err.message}. Try exporting one table, or use CSV.`);
      setStatusType('error');
    }
  };

  // Export active table to CSV
  const exportToCsv = () => {
    if (!activeTable || !currentTableData.rows.length) return;

    const dobCols = currentTableData.cols.map(isDobCol);
    const line = (row) =>
      row.map((value, c) => {
        const text = String(neutralizeFormulaCell(dobCols[c] ? formatDobVal(value, dobFormat) : value));
        return /[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
      }).join(',');
    // The mark in front makes Excel read Malayalam and other letters correctly
    const parts = ['\uFEFF', line(currentTableData.cols), '\r\n'];
    for (let i = 0; i < currentTableData.rows.length; i += 5000) {
      parts.push(currentTableData.rows.slice(i, i + 5000).map(line).join('\r\n'), '\r\n');
    }
    const blob = new Blob(parts, { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${activeTable}_extracted.csv`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const copyCliCommand = () => {
    const cmd = `python3 /Users/abhijitht/.gemini/antigravity/scratch/report-studio/extract_dump_to_xlsx.py "path/to/your_dump.dump"`;
    navigator.clipboard.writeText(cmd);
    setCopiedCmd(true);
    setTimeout(() => setCopiedCmd(false), 2000);
  };

  return (
    <div style={{ minHeight: '100vh', background: 'var(--bg)', color: 'var(--ink)' }}>
      <ToolTopBar
        title="Database Dump & Backup to Excel Extractor"
        subtitle="Extract PostgreSQL COPY, MySQL INSERT INTO, and SQL backups into Excel (.xlsx) files with text and ID formats preserved."
        icon={Database}
        maxWidth="1440px"
        actions={
          <button
            type="button"
            onClick={copyCliCommand}
            className="btn-secondary"
            style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', fontSize: '12.5px', padding: '7px 12px' }}
            title="Copy Python CLI extraction command for terminal usage"
          >
            <Terminal size={14} /> {copiedCmd ? 'Command Copied!' : 'Copy CLI Command'}
          </button>
        }
      />
      <div className="studio-container" style={{ maxWidth: '1440px' }}>

      {/* Upload Dropzone */}
      <div className="card" style={{ padding: '24px', border: '1.5px dashed var(--line)', background: 'var(--panel)', borderRadius: '12px', marginBottom: '24px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '14px' }}>
          <div style={{ background: 'rgba(23,107,135,0.1)', padding: '10px', borderRadius: '8px', color: 'var(--accent)' }}>
            <Database size={24} />
          </div>
          <div>
            <h3 style={{ margin: 0, fontSize: '16px', fontWeight: 700 }}>Upload Database Dump File</h3>
            <span style={{ fontSize: '12px', color: 'var(--muted)' }}>
              Reads PostgreSQL backups (<code>.sql</code>, <code>.dump</code>), SQL dumps from MySQL, MariaDB, SQLite and SQL Server, and <code>.gz</code> or <code>.zip</code> copies of them
            </span>
          </div>
        </div>

        <label
          style={{
            display: 'flex',
            flexDirection: 'column',
            alignItems: 'center',
            justifyContent: 'center',
            padding: '32px',
            borderRadius: '8px',
            background: 'var(--bg)',
            border: '1px dashed var(--accent)',
            cursor: 'pointer',
            textAlign: 'center'
          }}
        >
          <Upload size={28} style={{ color: 'var(--accent)', marginBottom: '10px' }} />
          <span style={{ fontWeight: 600, fontSize: '14px' }}>
            {isProcessing ? 'Processing dump file...' : (dumpFile ? dumpFile.name : 'Click or Drag to Upload Database Dump File')}
          </span>
          <span style={{ fontSize: '12px', color: 'var(--muted)', marginTop: '6px' }}>
            {dumpFile ? `${(dumpFile.size / (1024 * 1024)).toFixed(2)} MB • Ready` : 'Extracts full table schemas, column names, records, and text fields'}
          </span>
          <input
            type="file"
            accept=".dump,.sql,.dmp,.bak,.txt,.backup,.gz,.zip"
            onChange={handleFileUpload}
            style={{ display: 'none' }}
          />
        </label>
      </div>

      {/* Status Bar */}
      {statusMsg && (
        <div
          style={{
            padding: '12px 18px',
            marginBottom: '24px',
            borderRadius: '8px',
            fontSize: '13.5px',
            display: 'flex',
            alignItems: 'center',
            gap: '10px',
            background: statusType === 'error' ? 'rgba(239, 68, 68, 0.1)' : statusType === 'success' ? 'rgba(34, 197, 94, 0.1)' : 'var(--panel)',
            color: statusType === 'error' ? '#ef4444' : statusType === 'success' ? '#16a34a' : 'var(--ink)',
            border: `1px solid ${statusType === 'error' ? '#ef4444' : statusType === 'success' ? '#22c55e' : 'var(--line)'}`
          }}
        >
          {statusType === 'success' && <CheckCircle2 size={18} />}
          {statusType === 'error' && <AlertCircle size={18} />}
          {statusType === 'normal' && <Info size={18} />}
          <span>{statusMsg}</span>
        </div>
      )}

      {/* Extracted Data Section */}
      {tableNames.length > 0 && (
        <div className="card" style={{ padding: '24px', borderRadius: '12px', background: 'var(--panel)' }}>
          {/* Table Tabs */}
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '14px', marginBottom: '18px' }}>
            <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' }}>
              <span style={{ fontSize: '13px', fontWeight: 700, color: 'var(--muted)', marginRight: '6px' }}>Tables:</span>
              {tableNames.map(tname => (
                <button
                  key={tname}
                  onClick={() => { setActiveTable(tname); setSearchQuery(''); }}
                  style={{
                    padding: '6px 14px',
                    fontSize: '12.5px',
                    fontWeight: 600,
                    borderRadius: '6px',
                    cursor: 'pointer',
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    background: activeTable === tname ? 'var(--accent)' : 'var(--bg)',
                    color: activeTable === tname ? '#ffffff' : 'var(--ink)',
                    border: `1px solid ${activeTable === tname ? 'var(--accent)' : 'var(--line)'}`
                  }}
                >
                  <TableIcon size={14} />
                  <span>{tname}</span>
                  <span style={{
                    fontSize: '11px',
                    background: activeTable === tname ? 'rgba(255,255,255,0.25)' : 'rgba(0,0,0,0.06)',
                    padding: '1px 6px',
                    borderRadius: '10px'
                  }}>
                    {tablesData[tname].rows.length.toLocaleString()}
                  </span>
                </button>
              ))}
            </div>

            {/* Export Actions */}
            <div style={{ display: 'flex', gap: '10px' }}>
              <button
                onClick={exportToCsv}
                className="btn-secondary"
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', padding: '8px 14px', fontSize: '13px' }}
              >
                <Download size={15} /> Export Table CSV
              </button>

              <button
                onClick={() => exportToExcel(false)}
                className="btn-secondary"
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', padding: '8px 14px', fontSize: '13px' }}
              >
                <FileSpreadsheet size={15} /> Export Table Excel
              </button>

              <button
                onClick={() => exportToExcel(true)}
                className="btn-primary"
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', padding: '8px 16px', fontSize: '13px', fontWeight: 600 }}
              >
                <FileSpreadsheet size={16} /> Export All to Excel (.xlsx)
              </button>
            </div>
          </div>

          {/* Active Table Details, DOB Format & Search */}
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '14px', flexWrap: 'wrap', gap: '12px' }}>
            <div style={{ fontSize: '13.5px', color: 'var(--muted)' }}>
              Showing table <strong>{activeTable}</strong>: <strong>{currentTableData.rows.length.toLocaleString()}</strong> records across <strong>{currentTableData.cols.length}</strong> columns
            </div>

            <div style={{ display: 'flex', alignItems: 'center', gap: '14px' }}>
              {/* DOB Format Selector */}
              <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                <span style={{ fontSize: '12px', color: 'var(--muted)', fontWeight: 600 }}>DOB Format:</span>
                <select
                  value={dobFormat}
                  onChange={(e) => setDobFormat(e.target.value)}
                  style={{ padding: '6px 10px', fontSize: '12px', borderRadius: '6px', border: '1px solid var(--line)', background: 'var(--bg)', fontWeight: 600 }}
                >
                  <option value="yy-mm-dd">YY-MM-DD (e.g. 08-12-22)</option>
                  <option value="yyyy-mm-dd">YYYY-MM-DD (e.g. 2008-12-22)</option>
                  <option value="dd/mm/yyyy">DD/MM/YYYY (e.g. 22/12/2008)</option>
                  <option value="raw">Original Dump Format</option>
                </select>
              </div>

              {/* Search Box */}
              <div style={{ position: 'relative', width: '260px' }}>
                <Search size={15} style={{ position: 'absolute', left: '10px', top: '9px', color: 'var(--muted)' }} />
                <input
                  type="text"
                  placeholder="Search table rows..."
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  style={{ width: '100%', padding: '6px 10px 6px 32px', fontSize: '12.5px', borderRadius: '6px', border: '1px solid var(--line)' }}
                />
              </div>
            </div>
          </div>

          {/* Table Container */}
          <div style={{ overflowX: 'auto', border: '1px solid var(--line)', borderRadius: '8px', maxHeight: '550px' }}>
            <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px', textAlign: 'left' }}>
              <thead style={{ position: 'sticky', top: 0, zIndex: 10 }}>
                <tr style={{ background: 'var(--accent)', color: '#ffffff' }}>
                  <th style={{ padding: '10px 8px', textAlign: 'center', width: '50px', borderRight: '1px solid rgba(255,255,255,0.1)' }}>#</th>
                  {currentTableData.cols.map((col, cIdx) => (
                    <th key={cIdx} style={{ padding: '10px 10px', whiteSpace: 'nowrap', borderRight: '1px solid rgba(255,255,255,0.1)', fontWeight: 600 }}>
                      {col}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {filteredRows.slice(0, 300).map((row, rIdx) => (
                  <tr
                    key={rIdx}
                    style={{
                      borderBottom: '1px solid var(--line)',
                      background: rIdx % 2 === 0 ? 'transparent' : 'rgba(0,0,0,0.015)'
                    }}
                  >
                    <td style={{ padding: '8px', textAlign: 'center', color: 'var(--muted)', fontWeight: 600, borderRight: '1px solid var(--line)' }}>
                      {rIdx + 1}
                    </td>
                    {currentTableData.cols.map((colName, cIdx) => {
                      const isDob = isDobCol(colName);
                      const rawVal = row[cIdx];
                      const val = isDob ? formatDobVal(rawVal, dobFormat) : rawVal;
                      return (
                        <td
                          key={cIdx}
                          style={{
                            padding: '8px 10px',
                            borderRight: '1px solid var(--line)',
                            whiteSpace: 'nowrap',
                            maxWidth: '300px',
                            overflow: 'hidden',
                            textOverflow: 'ellipsis',
                            fontWeight: isDob ? 600 : 'normal'
                          }}
                          title={val || ''}
                        >
                          {val !== undefined && val !== null && val !== '' ? (
                            String(val)
                          ) : (
                            <span style={{ color: 'var(--muted)', opacity: 0.4 }}>—</span>
                          )}
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <div style={{ marginTop: '12px', display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '12px', color: 'var(--muted)' }}>
            <span>
              Previewing first <strong>{Math.min(300, filteredRows.length)}</strong> of <strong>{filteredRows.length.toLocaleString()}</strong> rows in browser
            </span>
            <span>
              Click <strong>"Export All to Excel (.xlsx)"</strong> above to download all records intact.
            </span>
          </div>
        </div>
      )}

      {/* Terminal CLI Instructions Card */}
      <div className="card" style={{ marginTop: '24px', padding: '20px 24px', borderRadius: '12px', background: 'var(--panel)', border: '1px solid var(--line)' }}>
        <h4 style={{ margin: '0 0 10px 0', fontSize: '14.5px', display: 'flex', alignItems: 'center', gap: '8px' }}>
          <Terminal size={16} /> Python CLI Tool for High-Volume Dumps
        </h4>
        <p style={{ margin: '0 0 12px 0', fontSize: '13px', color: 'var(--muted)' }}>
          For plain .sql dumps of several hundred megabytes, you can also run the bundled Python extractor from your terminal:
        </p>
        <div style={{ background: '#0f172a', color: '#f8fafc', padding: '12px 16px', borderRadius: '8px', fontFamily: 'monospace', fontSize: '12.5px', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
          <code>python3 /Users/abhijitht/.gemini/antigravity/scratch/report-studio/extract_dump_to_xlsx.py "/path/to/dumpfile.dump"</code>
          <button
            onClick={copyCliCommand}
            style={{ background: 'rgba(255,255,255,0.15)', color: '#fff', border: 'none', padding: '4px 10px', borderRadius: '4px', cursor: 'pointer', fontSize: '12px' }}
          >
            {copiedCmd ? 'Copied' : 'Copy'}
          </button>
        </div>
      </div>
      </div>
    </div>
  );
};

export default DatabaseDumpExtractorPage;
