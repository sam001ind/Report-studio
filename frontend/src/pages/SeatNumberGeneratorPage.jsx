import { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  HelpCircle,
  Info,
  Plus,
  RotateCcw,
  Search,
  Ticket,
  Trash2,
  X
} from 'lucide-react';
import ToolTopBar from '../components/ToolTopBar';
import { confirmDialog, toast } from '../components/ui/feedback';
import useEscapeKey from '../utils/useEscapeKey';
import { TOOL_GUIDES } from '../data/toolGuides';
import {
  DEFAULT_PROGRAMME_CODES,
  loadProgrammeCodes,
  mergeProgrammeCodes,
  normalizeProgrammeName,
  parseProgrammeCodeText,
  saveProgrammeCodes
} from '../data/seatProgrammeCodes';
import {
  REQUIRED_HEADERS,
  buildClashSheet,
  buildSeatSheets,
  buildSeatWorkbook,
  buildTermReportSheet,
  generateSeatNumbers,
  importStepLabel,
  openSeatWorkbooks,
  readSeatStudents
} from '../utils/seatNumberHelpers';

const PAGE_SIZE = 50;
const GUIDE = TOOL_GUIDES['seat-number-generator'];
const cleanCode = (v) => v.toUpperCase().replace(/[^A-Z0-9]/g, '');
const cleanTermId = (v) => v.replace(/\D/g, '');
const num = (n) => Number(n || 0).toLocaleString('en-IN');
const plural = (n, one, many = `${one}s`) => `${num(n)} ${n === 1 ? one : many}`;
const examples = (list, get) =>
  list.slice(0, 5).map(get).join(', ') + (list.length > 5 ? ` and ${num(list.length - 5)} more` : '');

const STUDENT_COLUMNS = [
  ['New seat number', (s) => s.newSeat, 'ui-mono ui-strong'],
  ['Old seat number', (s) => s.oldSeat, 'ui-mono'],
  ['PRN', (s) => s.prn, 'ui-mono'],
  ['Name', (s) => s.fullName],
  ['Gender', (s) => s.gender],
  ['College', (s) => s.collegeCode],
  ['Programme', (s) => s.programmeCode],
  ['AEC-2 paper', (s) => s.aecPaperCode ?? 'Missing']
];
const TOTAL_COLUMNS = [
  ['Students', (g) => num(g.total), 'ui-num'],
  ['Female', (g) => num(g.female), 'ui-num'],
  ['Male', (g) => num(g.male), 'ui-num'],
  ['Missing AEC-2', (g) => num(g.missing), 'ui-num']
];
const TERM_COLUMNS = [
  ['Programme Name', (s) => s.programmeName],
  ['Term Id', (s) => s.termId || 'Missing'],
  ['PRN', (s) => s.prn, 'ui-mono'],
  ['Seat Number', (s) => s.oldSeat, 'ui-mono'],
  ['Manual Seat Number', (s) => s.newSeat, 'ui-mono ui-strong']
];
const CLASH_COLUMNS = [
  ...TERM_COLUMNS,
  ['Held by PRN', (s) => s.heldBy.map((h) => h.prn).join(', '), 'ui-mono'],
  ['Held by name', (s) => s.heldBy.map((h) => h.fullName ?? '').join(', ')],
  ['Import order', importStepLabel]
];
const PROGRAMME_COLUMNS = [
  ['Code', (g) => g.programmeCode, 'ui-strong'],
  ['Programme', (g) => g.programmeName],
  ['Colleges', (g) => num(g.colleges), 'ui-num'],
  ...TOTAL_COLUMNS
];
const COLLEGE_COLUMNS = [
  ['College', (g) => g.collegeCode, 'ui-strong'],
  ['College name', (g) => g.collegeName],
  ['Programme', (g) => g.programmeCode, 'ui-strong'],
  ...TOTAL_COLUMNS,
  ['First seat', (g) => g.firstSeat, 'ui-mono'],
  ['Last seat', (g) => g.lastSeat, 'ui-mono']
];

const TABS = [
  { id: 'students', label: 'Seat list', field: 'students', columns: STUDENT_COLUMNS },
  { id: 'programmes', label: 'By programme', field: 'programmes', columns: PROGRAMME_COLUMNS },
  { id: 'colleges', label: 'By college and programme', field: 'collegeProgrammes', columns: COLLEGE_COLUMNS },
  { id: 'missing', label: 'Missing AEC-2', field: 'missing', columns: STUDENT_COLUMNS },
  { id: 'term', label: 'Term ID report', field: 'safeToImport', columns: TERM_COLUMNS },
  { id: 'clashes', label: 'Import clashes', field: 'importClashes', columns: CLASH_COLUMNS }
];

const Banner = ({ tone, icon: Icon, children }) => (
  <div className={`ui-banner ui-banner--${tone}`} style={{ marginBottom: '10px' }}>
    <Icon size={16} aria-hidden="true" />
    <div className="ui-banner__body">{children}</div>
  </div>
);

/** Things in the file the person should know about; none of them change the numbering rule. */
const collectWarnings = (source, result) => {
  const { checks } = result;
  const list = [];
  const add = (key, text) => list.push({ key, text });
  if (result.importClashes.length > 0) {
    const circle = result.importClashes.filter((s) => s.importStep === null).length;
    add('clash', `${plural(result.importClashes.length, 'student')} would get a seat number that another PRN in this file has as its old seat number. They are left out of the Term ID report and listed under Import clashes.${circle > 0 ? ` For ${num(circle)} of them no import order works, because the students need each other's numbers.` : ''}`);
  }
  if (result.sameSeatCount > 0) add('same', `${plural(result.sameSeatCount, 'student')} keep the same seat number as before. They stay in the Term ID report.`);
  if (source.emptyFiles.length > 0) add('empty', `No student rows were found in: ${examples(source.emptyFiles, (f) => f)}. Check the chosen sheet.`);
  if (source.blankPrnRows > 0) add('prn', `${plural(source.blankPrnRows, 'row')} with no PRN were left out.`);
  if (source.longNumericPrns > 0) add('longprn', `${plural(source.longNumericPrns, 'PRN')} longer than 15 digits are stored as numbers in the workbook, so Excel may already have changed the last digits. Store PRN as text.`);
  if (checks.mixedRows.length > 0) add('mixed', `${plural(checks.mixedRows.length, 'student')} appear under more than one college or programme. The first row in the file is used: ${examples(checks.mixedRows, (s) => s.prn)}.`);
  if (checks.manyAec.length > 0) add('aec', `${plural(checks.manyAec.length, 'student')} have more than one AEC-2 paper. The first one in the file is used: ${examples(checks.manyAec, (s) => s.prn)}.`);
  if (source.otherAecGroups.length > 0) add('aecgroup', `These course groups were not counted as AEC-2, because the rule needs the text "AEC - 2" or "AEC 2": ${examples(source.otherAecGroups, (g) => `"${g}"`)}.`);
  if (checks.otherGender.length > 0) {
    const values = [...new Set(checks.otherGender.map((s) => (s.gender === null ? 'blank' : `"${s.gender}"`)))];
    add('gender', `${plural(checks.otherGender.length, 'student')} have a gender other than exactly "Female" or "Male" (${examples(values, (v) => v)}). They are placed after the male students and are not in the female or male counts.`);
  }
  if (checks.over999.length > 0) add('over', `More than 999 students in one college and programme, so the serial becomes four digits: ${examples(checks.over999, (g) => `${g.label} (${num(g.count)})`)}.`);
  if (checks.sharedCodes.length > 0) add('shared', `More than one programme name uses the code ${checks.sharedCodes.join(', ')}. They share one running serial in each college, so their first and last seat ranges overlap in the summary.`);
  if (checks.noOldSeat.length > 0) add('oldseat', `${plural(checks.noOldSeat.length, 'student')} have no old seat number in the file, so Seat Number will be blank for them in the Term ID report and their old number cannot be checked for clashes.`);
  if (source.missingOptional.length > 0) add('cols', `These columns are not in the file and will be blank in the output: ${source.missingOptional.join(', ')}.`);
  return list;
};

const ResultTable = ({ columns, rows, emptyText }) => {
  const [page, setPage] = useState(0);
  const pages = Math.max(1, Math.ceil(rows.length / PAGE_SIZE));
  const current = Math.min(page, pages - 1);
  const start = current * PAGE_SIZE;
  return (
    <>
      <div className="ui-table-wrap ui-table-wrap--tall">
        <table className="ui-table">
          <thead>
            <tr>{columns.map(([label, , cls]) => <th key={label} className={cls === 'ui-num' ? cls : undefined}>{label}</th>)}</tr>
          </thead>
          <tbody>
            {rows.length === 0 && <tr><td className="ui-table__empty" colSpan={columns.length}>{emptyText}</td></tr>}
            {rows.slice(start, start + PAGE_SIZE).map((row, i) => (
              <tr key={start + i}>
                {columns.map(([label, get, cls]) => <td key={label} className={cls}>{get(row) ?? ''}</td>)}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {rows.length > PAGE_SIZE && (
        <div className="ui-pagination">
          <span>{num(start + 1)} to {num(Math.min(start + PAGE_SIZE, rows.length))} of {num(rows.length)}</span>
          <div className="ui-row">
            <button type="button" className="ui-btn ui-btn--sm" disabled={current === 0} onClick={() => setPage(current - 1)}>Previous</button>
            <button type="button" className="ui-btn ui-btn--sm" disabled={current >= pages - 1} onClick={() => setPage(current + 1)}>Next</button>
          </div>
        </div>
      )}
    </>
  );
};

const FillInCard = ({ list, field, label, hint, clean, onSave }) => {
  const [typed, setTyped] = useState({});
  const valueFor = (p) => typed[p.name] ?? p.suggestion;
  const filled = list.filter((p) => valueFor(p) && normalizeProgrammeName(p.name));
  return (
    <div className="ui-card">
      <div className="ui-card__header">
        <div>
          <h3 className="ui-card__title">{plural(list.length, 'programme')} without a {label}</h3>
          <p className="ui-card__subtitle">
            {hint}
          </p>
        </div>
        <button type="button" className="ui-btn ui-btn--primary" disabled={filled.length === 0}
          onClick={() => onSave(filled.map((p) => ({ name: p.name, [field]: valueFor(p) })))}>
          Save {plural(filled.length, label)}
        </button>
      </div>
      <div className="ui-table-wrap ui-table-wrap--tall">
        <table className="ui-table">
          <thead><tr><th>Programme name in the file</th><th className="ui-num">Students</th><th>{label}</th></tr></thead>
          <tbody>
            {list.map((p) => (
              <tr key={p.name}>
                <td>{p.name}</td>
                <td className="ui-num">{num(p.count)}</td>
                <td>
                  <input className="ui-input" style={{ width: '110px' }} aria-label={`${label} for ${p.name}`}
                    value={valueFor(p)} onChange={(e) => setTyped((t) => ({ ...t, [p.name]: clean(e.target.value) }))} />
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
};

const ProgrammeCodes = ({ codes, onChange }) => {
  const [query, setQuery] = useState('');
  const [name, setName] = useState('');
  const [code, setCode] = useState('');
  const [termId, setTermId] = useState('');
  const [pasted, setPasted] = useState('');
  const q = query.trim().toLowerCase();
  const shown = codes.filter((e) => !q || `${e.name} ${e.code} ${e.termId}`.toLowerCase().includes(q));

  const addOne = (e) => {
    e.preventDefault();
    if (!name.trim() || !code) return;
    onChange(mergeProgrammeCodes(codes, [{ name: name.trim(), code, ...(termId && { termId }) }]));
    setName('');
    setCode('');
    setTermId('');
  };
  const edit = (entry, field, value) => {
    if (value !== entry[field]) onChange(codes.map((x) => (x === entry ? { ...x, [field]: value } : x)));
  };
  const addPasted = () => {
    const { entries, rejected } = parseProgrammeCodeText(pasted);
    if (entries.length > 0) onChange(mergeProgrammeCodes(codes, entries));
    if (rejected.length > 0) toast.warning(`${plural(rejected.length, 'line')} could not be used. Each line needs a programme name and its code or Term ID in separate columns, and a programme cannot have two Term IDs.`);
    else if (entries.length > 0) toast.success(`${plural(entries.length, 'programme')} saved.`);
    setPasted(rejected.join('\n'));
  };
  const reset = async () => {
    const ok = await confirmDialog({
      title: 'Go back to the original list?',
      message: `Your changes will be lost and the original ${DEFAULT_PROGRAMME_CODES.length} programmes, with their codes and Term IDs, will be used.`,
      confirmLabel: 'Reset list'
    });
    if (ok) onChange(DEFAULT_PROGRAMME_CODES);
  };

  return (
    <>
      <p className="ui-muted ui-small" style={{ marginTop: 0 }}>
        The name must match the workbook, including the syllabus year. Extra spaces and capital letters do not matter. Term IDs are used only in the Term ID report. Changes are kept in this browser only.
      </p>
      <form className="ui-row" style={{ marginBottom: '12px' }} onSubmit={addOne}>
        <input className="ui-input" style={{ flex: '1 1 320px', width: 'auto' }} placeholder="Programme name" aria-label="Programme name" value={name} onChange={(e) => setName(e.target.value)} />
        <input className="ui-input" style={{ width: '110px' }} placeholder="Code" aria-label="Programme code" maxLength={6} value={code} onChange={(e) => setCode(cleanCode(e.target.value))} />
        <input className="ui-input" style={{ width: '110px' }} inputMode="numeric" placeholder="Term ID" aria-label="Term ID" value={termId} onChange={(e) => setTermId(cleanTermId(e.target.value))} />
        <button type="submit" className="ui-btn" disabled={!name.trim() || !code}><Plus size={14} /> Add</button>
      </form>
      <details style={{ marginBottom: '14px' }}>
        <summary className="ui-small" style={{ cursor: 'pointer', fontWeight: 600 }}>Paste many from Excel</summary>
        <textarea className="ui-input" rows={5} style={{ margin: '8px 0' }} aria-label="Programme names, codes and Term IDs" placeholder="Copy columns from Excel: programme name with its code, its Term ID, or both, in any order" value={pasted} onChange={(e) => setPasted(e.target.value)} />
        <button type="button" className="ui-btn ui-btn--sm" disabled={!pasted.trim()} onClick={addPasted}>Save pasted list</button>
      </details>
      <div className="ui-card__header">
        <div className="ui-search">
          <Search size={14} aria-hidden="true" />
          <input className="ui-input" placeholder="Search programmes" aria-label="Search programmes" value={query} onChange={(e) => setQuery(e.target.value)} />
        </div>
        <button type="button" className="ui-btn ui-btn--sm" onClick={reset}><RotateCcw size={13} /> Reset list</button>
      </div>
      <div className="ui-table-wrap ui-table-wrap--tall">
        <table className="ui-table">
          <thead><tr><th>Programme name</th><th>Code</th><th>Term ID</th><th><span className="ui-sr-only">Remove</span></th></tr></thead>
          <tbody>
            {shown.length === 0 && <tr><td className="ui-table__empty" colSpan={4}>No programme matches.</td></tr>}
            {shown.map((e) => (
              <tr key={e.name}>
                <td>{e.name}</td>
                {[['code', 'Code', (v) => cleanCode(v).slice(0, 6)], ['termId', 'Term ID', cleanTermId]].map(([field, label, clean]) => (
                  <td key={field}>
                    <input key={e[field]} className="ui-input" style={{ width: '100px' }} aria-label={`${label} of ${e.name}`} defaultValue={e[field]}
                      onInput={(ev) => { ev.target.value = clean(ev.target.value); }}
                      onBlur={(ev) => edit(e, field, ev.target.value)}
                      onKeyDown={(ev) => { if (ev.key === 'Enter') ev.target.blur(); }} />
                  </td>
                ))}
                <td className="ui-num">
                  <button type="button" className="ui-icon-btn" aria-label={`Remove ${e.name}`} onClick={() => onChange(codes.filter((x) => x !== e))}><Trash2 size={14} /></button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </>
  );
};

const SeatNumberGeneratorPage = () => {
  const [file, setFile] = useState(null); // { name, books: [{ name, buffer, sheets, chosen }] }
  const [headerRow, setHeaderRow] = useState(1);
  const [year, setYear] = useState('26');
  const [mode, setMode] = useState('R');
  const [codes, setCodes] = useState(loadProgrammeCodes);
  const [source, setSource] = useState(null);
  const [status, setStatus] = useState('');
  const [error, setError] = useState('');
  const [tab, setTab] = useState('students');
  const [query, setQuery] = useState('');
  const [exporting, setExporting] = useState(false);
  const [showGuide, setShowGuide] = useState(false);
  const readId = useRef(0);
  useEscapeKey(showGuide, () => setShowGuide(false));

  const settingsOk = /^\d{2}$/.test(year) && mode !== '';
  const result = useMemo(
    () => (source && settingsOk ? generateSeatNumbers(source, { year, mode, programmeCodes: codes }) : null),
    [source, settingsOk, year, mode, codes]
  );
  const warnings = useMemo(() => (result ? collectWarnings(source, result) : []), [source, result]);

  const activeTab = TABS.find((t) => t.id === tab);
  const rows = useMemo(() => {
    if (!result || !activeTab) return [];
    const list = result[activeTab.field];
    const q = query.trim().toLowerCase();
    return q ? list.filter((row) => activeTab.columns.some(([, get]) => String(get(row) ?? '').toLowerCase().includes(q))) : list;
  }, [result, activeTab, query]);

  const read = async (target, header) => {
    const id = ++readId.current;
    setSource(null);
    setError('');
    if (target.books.every((b) => b.chosen.length === 0)) {
      setStatus('');
      setError('Choose at least one sheet.');
      return;
    }
    setStatus(`Reading ${target.name}...`);
    try {
      const next = await readSeatStudents(target.books, {
        headerRow: header,
        onProgress: (msg) => { if (id === readId.current) setStatus(msg); }
      });
      if (id === readId.current) setSource(next);
    } catch (err) {
      if (id === readId.current) setError(err.message);
    } finally {
      if (id === readId.current) setStatus('');
    }
  };

  const openFile = async (picked) => {
    if (!picked) return;
    if (!/\.(xlsx|xlsm|xls|csv|zip)$/i.test(picked.name)) {
      toast.error('Choose an Excel, CSV or ZIP file.');
      return;
    }
    const id = ++readId.current;
    setFile(null);
    setSource(null);
    setError('');
    setStatus(`Opening ${picked.name}...`);
    try {
      const books = await openSeatWorkbooks(await picked.arrayBuffer(), picked.name);
      if (id !== readId.current) return;
      const target = { name: picked.name, books };
      setFile(target);
      await read(target, headerRow);
    } catch (err) {
      if (id !== readId.current) return;
      setStatus('');
      setError(`This file could not be opened: ${err.message}`);
    }
  };

  const toggleSheet = (book, name) => {
    const chosen = book.sheets.filter((s) => (s === name) !== book.chosen.includes(s));
    const next = { ...file, books: file.books.map((b) => (b === book ? { ...b, chosen } : b)) };
    setFile(next);
    read(next, headerRow);
  };

  const changeHeaderRow = (value) => {
    const next = Math.max(1, Number.parseInt(value, 10) || 1);
    setHeaderRow(next);
    if (file) read(file, next);
  };

  const changeCodes = (next) => {
    setCodes(next);
    if (!saveProgrammeCodes(next)) toast.warning('This browser would not save the list. It will be lost when you close the page.');
  };

  const download = async (sheets, suffix, count) => {
    setExporting(true);
    try {
      const blob = await buildSeatWorkbook(sheets);
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `${file.name.replace(/\.[^.]+$/, '')}_${suffix}.xlsx`;
      document.body.appendChild(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1500);
      toast.success(`Excel file with ${plural(count, 'student')} downloaded.`);
    } catch (err) {
      toast.error(`The Excel file could not be made: ${err.message}`);
    } finally {
      setExporting(false);
    }
  };

  const sample = result?.students[0];

  return (
    <div style={{ minHeight: '100vh', width: '100%', background: 'var(--bg)', color: 'var(--ink)' }}>
      <ToolTopBar
        title="Seat Number Generator"
        subtitle="Create new seat numbers for every student, college by college and programme by programme."
        icon={Ticket}
        maxWidth="1400px"
        actions={
          <button type="button" className="ui-btn ui-btn--sm" onClick={() => setShowGuide(true)}><HelpCircle size={14} /> Guide</button>
        }
      />
      <main className="ui-page">
        <div className="ui-card">
          <div className="ui-card__header">
            <h3 className="ui-card__title">1. Workbook and settings</h3>
          </div>
          <div
            onDragOver={(e) => e.preventDefault()}
            onDrop={(e) => { e.preventDefault(); openFile(e.dataTransfer.files[0]); }}
            style={{ position: 'relative', border: '1.5px dashed var(--line)', borderRadius: '11px', background: 'var(--bg)', padding: '22px', textAlign: 'center', marginBottom: '16px' }}
          >
            <FileSpreadsheet size={30} color="var(--accent)" aria-hidden="true" />
            <strong style={{ display: 'block', margin: '6px 0 2px', fontSize: '14px' }}>{file ? file.name : 'Add the student course workbook'}</strong>
            <span className="ui-muted ui-small">{file ? 'Drop or click to use another file' : 'Drop an Excel, CSV or ZIP file here, or click to browse. All workbooks in a ZIP are numbered together.'}</span>
            <input
              type="file"
              accept=".xlsx,.xlsm,.xls,.csv,.zip"
              aria-label="Student course workbook"
              onChange={(e) => { openFile(e.target.files[0]); e.target.value = ''; }}
              style={{ position: 'absolute', inset: 0, width: '100%', opacity: 0, cursor: 'pointer' }}
            />
          </div>
          <div className="ui-filters" style={{ marginBottom: 0 }}>
            <label className="ui-field">
              <span>Year (2 digits)</span>
              <input className="ui-input" inputMode="numeric" maxLength={2} value={year} onChange={(e) => setYear(e.target.value.replace(/\D/g, ''))} />
            </label>
            <label className="ui-field">
              <span>Mode code</span>
              <input className="ui-input" maxLength={3} value={mode} onChange={(e) => setMode(cleanCode(e.target.value))} />
            </label>
            <label className="ui-field">
              <span>Header row</span>
              <input className="ui-input" type="number" min="1" value={headerRow} onChange={(e) => changeHeaderRow(e.target.value)} />
            </label>
            <div className="ui-field">
              <span>{sample ? 'First seat number' : 'Format'}</span>
              <div className="ui-mono" style={{ padding: '9px 0' }}>
                {sample ? sample.newSeat : `College + ${year || '--'} + Programme + ${mode || '-'} + 001`}
              </div>
            </div>
          </div>
          {file && (file.books.length > 1 || file.books[0].sheets.length > 1) && (
            <div className="ui-field" style={{ marginTop: '12px' }}>
              <span>Sheets to read</span>
              <div style={{ maxHeight: '220px', overflowY: 'auto', display: 'grid', gap: '6px' }}>
                {file.books.map((book) => (
                  <div key={book.name} className="ui-row">
                    {file.books.length > 1 && <span className="ui-small ui-strong" style={{ overflowWrap: 'anywhere' }}>{book.name}</span>}
                    {book.sheets.map((s) => (
                      <label key={s} className="ui-row ui-small" style={{ gap: '5px', cursor: 'pointer' }}>
                        <input type="checkbox" checked={book.chosen.includes(s)} onChange={() => toggleSheet(book, s)} /> {s}
                      </label>
                    ))}
                  </div>
                ))}
              </div>
            </div>
          )}
          {!file && !status && (
            <p className="ui-muted ui-small" style={{ margin: '12px 0 0' }}>The sheet needs these columns: {REQUIRED_HEADERS.join(', ')}.</p>
          )}
        </div>

        {status && <Banner tone="info" icon={Info}>{status}</Banner>}
        {error && <Banner tone="error" icon={AlertTriangle}>{error}</Banner>}
        {!settingsOk && <Banner tone="error" icon={AlertTriangle}>Enter a two-digit year and a mode code.</Banner>}

        {result && (
          <>
            <div className="ui-stat-grid">
              {[
                ['Students', result.students.length, `from ${plural(source.rowCount, 'row')}${source.fileCount > 1 ? ` in ${source.fileCount} workbooks` : ''}`],
                ['Colleges', result.collegeCount],
                ['Programme codes', new Set(result.programmes.map((p) => p.programmeCode)).size],
                ['Missing AEC-2', result.missing.length, 'numbered last in their programme']
              ].map(([label, value, hint]) => (
                <div key={label} className="ui-stat">
                  <div className="ui-stat__label">{label}</div>
                  <div className="ui-stat__value">{num(value)}</div>
                  {hint && <div className="ui-stat__hint">{hint}</div>}
                </div>
              ))}
            </div>

            {result.unmappedProgrammes.length > 0 && (
              <FillInCard list={result.unmappedProgrammes} field="code" label="code" clean={(v) => cleanCode(v).slice(0, 6)}
                hint="Give each one a code to continue. A filled-in code is a suggestion from the same programme under another syllabus year, so check it first."
                onSave={(added) => changeCodes(mergeProgrammeCodes(codes, added))} />
            )}
            {result.programmesWithoutTermId.length > 0 && (
              <FillInCard list={result.programmesWithoutTermId} field="termId" label="Term ID" clean={cleanTermId}
                hint="Only the Term ID report needs these. The seat number Excel can be downloaded without them."
                onSave={(added) => changeCodes(mergeProgrammeCodes(codes, added))} />
            )}
            {result.withoutCollege > 0 && (
              <Banner tone="error" icon={AlertTriangle}>
                {plural(result.withoutCollege, 'student')} have no college code, so they cannot be numbered. Fill CollegeOrStudyCenterCode in the workbook and add it again.
              </Banner>
            )}
            {result.duplicateSeats.length > 0 && (
              <Banner tone="error" icon={AlertTriangle}>
                These seat numbers would be given twice: {examples(result.duplicateSeats, (s) => s)}. Change the programme codes that clash.
              </Banner>
            )}
            {warnings.map((w) => <Banner key={w.key} tone="warning" icon={AlertTriangle}>{w.text}</Banner>)}
            {result.ready && (
              <Banner tone="success" icon={CheckCircle2}>
                Every student has a different seat number.
                {source.matchedAecGroups.length > 0 && ` AEC-2 was read from: ${examples(source.matchedAecGroups, (g) => `"${g}"`)}.`}
              </Banner>
            )}
          </>
        )}

        <div className="ui-card" style={{ marginTop: '18px' }}>
          <div className="ui-card__header">
            <h3 className="ui-card__title">2. Check and download</h3>
            <div className="ui-row">
              {result?.importClashes.length > 0 && (
                <button type="button" className="ui-btn" disabled={!result.ready || result.programmesWithoutTermId.length > 0 || exporting}
                  onClick={() => download([buildClashSheet(result)], 'Seat_Number_Clashes', result.importClashes.length)}>
                  <Download size={15} /> Download clashes ({num(result.importClashes.length)})
                </button>
              )}
              <button type="button" className="ui-btn" disabled={!result?.ready || result.programmesWithoutTermId.length > 0 || exporting}
                onClick={() => download([buildTermReportSheet(result)], 'Term_Seat_Report', result.safeToImport.length)}>
                <Download size={15} /> Download Term ID report{result?.importClashes.length > 0 ? ` (${num(result.safeToImport.length)} safe)` : ''}
              </button>
              <button type="button" className="ui-btn ui-btn--primary" disabled={!result?.ready || exporting}
                onClick={() => download(buildSeatSheets(result), 'SeatNumbers_Generated', result.students.length)}>
                <Download size={15} /> {exporting ? 'Making the Excel file...' : 'Download Excel'}
              </button>
            </div>
          </div>
          <div data-tool-tabs className="ui-tabs" role="tablist">
            {TABS.map((t) => (
              <button key={t.id} type="button" role="tab" aria-selected={tab === t.id} className="ui-tab" onClick={() => setTab(t.id)}>
                {t.label} {result && <span className="ui-tab__count">{num(result[t.field].length)}</span>}
              </button>
            ))}
            <button type="button" role="tab" aria-selected={tab === 'codes'} className="ui-tab" onClick={() => setTab('codes')}>
              Programme codes and Term IDs <span className="ui-tab__count">{num(codes.length)}</span>
            </button>
          </div>
          {tab === 'codes' && <ProgrammeCodes codes={codes} onChange={changeCodes} />}
          {activeTab && (
            <>
              <div className="ui-search" style={{ marginBottom: '12px' }}>
                <Search size={14} aria-hidden="true" />
                <input className="ui-input" placeholder="Search this list" aria-label="Search this list" value={query} onChange={(e) => setQuery(e.target.value)} />
              </div>
              <ResultTable
                key={`${tab}|${query}`}
                columns={activeTab.columns}
                rows={rows}
                emptyText={!result ? 'Add a workbook to see the seat numbers.' : query ? 'Nothing matches the search.' : 'Nothing to show.'}
              />
            </>
          )}
        </div>
      </main>

      {showGuide && (
        <div className="ui-modal-overlay" onMouseDown={() => setShowGuide(false)}>
          <div className="ui-modal ui-modal--md" role="dialog" aria-modal="true" aria-labelledby="seat-guide-title" onMouseDown={(e) => e.stopPropagation()}>
            <div className="ui-modal__body" style={{ flexDirection: 'column' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', gap: '12px' }}>
                <h3 id="seat-guide-title" className="ui-modal__title">{GUIDE.title}</h3>
                <button type="button" className="ui-icon-btn" aria-label="Close guide" onClick={() => setShowGuide(false)}><X size={16} /></button>
              </div>
              {GUIDE.sections.map((s) => (
                <div key={s.heading}>
                  <strong style={{ fontSize: '13.5px' }}>{s.heading}</strong>
                  <p className="ui-modal__text">{s.content}</p>
                </div>
              ))}
            </div>
            <div className="ui-modal__footer">
              <button type="button" className="ui-btn ui-btn--primary" onClick={() => setShowGuide(false)}>Close</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

export default SeatNumberGeneratorPage;
