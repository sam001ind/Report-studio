import { useEffect, useState } from 'react';
import {
  ArrowDown, ArrowUp, Calendar, Check, ChevronDown, ChevronRight, FileSpreadsheet, Highlighter, ImagePlus, MousePointer2, Pencil, PenTool, Save, Search, Square, SquareDashed, Trash2, Type, X
} from 'lucide-react';
import { Choice, Field, Note, NumberField, Range, Swatches, Toggle } from '../image/controls';
import { DEFAULTS, READY_LISTS, STEP_TOOLS, TOOLS, loadLists, saveLists } from './catalog';
import { toast } from '../ui/feedback';
import { newId } from './usePdfWork';

const INKS = [['#000000', 'Black'], ['#12309a', 'Blue'], ['#dc2626', 'Red'], ['#15803d', 'Green']];
const MARKERS = [['#fde047', 'Yellow'], ['#86efac', 'Green'], ['#f9a8d4', 'Pink'], ['#93c5fd', 'Blue']];
const COVERS = [['#ffffff', 'White'], ['#000000', 'Black'], ['#e5e7eb', 'Grey']];
const PAPERS = [['a4', 'A4'], ['a3', 'A3'], ['letter', 'US Letter'], ['legal', 'US Legal']];

const Text = ({ label, value, onChange, hint, ...rest }) => (
  <Field label={label}>
    <input type="text" value={value} onChange={(e) => onChange(e.target.value)} {...rest} />
    {hint && <small className="pt-hint">{hint}</small>}
  </Field>
);
const Select = ({ label, value, onChange, options, hint }) => (
  <Field label={label}>
    <select value={value} onChange={(e) => onChange(e.target.value)}>{options.map(([v, t]) => <option key={v} value={v}>{t}</option>)}</select>
    {hint && <small className="pt-hint">{hint}</small>}
  </Field>
);
const Pages = ({ p, set, label = 'Pages' }) => <Text label={label} value={p.pageRange} placeholder="Every page" hint="Such as 1-3, 5. Leave empty for every page." onChange={(pageRange) => set({ pageRange })} />;
const Reading = ({ p, set, off = true }) => (
  <Select label={off ? 'Read scanned pages' : 'Language'} value={p.ocr} onChange={(ocr) => set({ ocr })} options={[['eng', 'English'], ['eng+mal', 'English and Malayalam'], ...(off ? [['off', 'No, skip them']] : [])]} hint="Read on this computer. Check names and numbers afterwards." />
);
const Upload = ({ accept, children, onFile }) => (
  <label className="it-upload">
    <input type="file" data-no-drop accept={accept} onChange={(e) => { const [f] = e.target.files; e.target.value = ''; if (f) onFile(f); }} />
    {children}
  </label>
);

/* ---------- pages ---------- */
const Organize = ({ set, ctx }) => (
  <>
    <Note>Choose pages to turn, copy, remove or save several at once. Hold Shift to choose a row of pages.</Note>
    <button type="button" className="secondary" onClick={() => set({ order: null })}>Back to the original order</button>
    {ctx.blankButton}
  </>
);
const Merge = ({ ctx }) => <Note>{ctx.count < 2 ? 'Add at least two PDFs.' : 'Files are joined in the order shown. Drag a card, or use its arrows, to change it.'}</Note>;
const Remove = ({ p, set, ctx }) => (
  <>
    <Text label="Pages to remove" value={p.removePages} placeholder="Such as 2, 5-7" onChange={(removePages) => set({ removePages })} />
    {ctx.blankButton}
  </>
);
const Split = ({ p, set, ctx }) => {
  const mode = p.splitMode;
  return (
    <>
      <Select
        label="How to split" value={mode}
        onChange={(splitMode) => set({ splitMode, ...(splitMode === 'text' || splitMode === 'cuts' ? { splitCuts: [], splitNames: {} } : {}) })}
        options={[['every', 'Every few pages'], ['cuts', 'Where I click'], ['text', 'Where certain words appear'], ['range', 'Take out some pages'], ['each-range', 'One file for each range']]}
      />
      {mode === 'every' && <NumberField label="Pages in each file" min={1} value={p.splitEvery} onChange={(splitEvery) => set({ splitEvery })} />}
      {mode === 'cuts' && <Note>Click the page where a new file should start. Click again to undo it.</Note>}
      {mode === 'text' && (
        <>
          <Text label="A new file starts at" value={p.splitText} placeholder="Such as Register No" onChange={(splitText) => set({ splitText, splitCuts: [], splitNames: {} })} hint="Each file is named after the words that follow, such as the register number." />
          <button type="button" className="secondary" disabled={!p.splitText.trim() || ctx.busy} onClick={ctx.findStarts}><Search size={14} /> Find the pages</button>
          {p.splitCuts.length > 0 && <Note>{p.splitCuts.length} found. Click a page to add or undo a cut.</Note>}
        </>
      )}
      {(mode === 'range' || mode === 'each-range') && <Text label={mode === 'range' ? 'Pages to take' : 'Ranges'} value={p.splitRange} placeholder="Such as 1-3, 5" hint={mode === 'each-range' ? 'Each part between commas becomes a file.' : undefined} onChange={(splitRange) => set({ splitRange })} />}
    </>
  );
};
const Rotate = ({ p, set }) => (
  <>
    <Choice label="Turn" columns={3} value={p.rotateAngle} onChange={(rotateAngle) => set({ rotateAngle })} options={[[270, 'Left'], [90, 'Right'], [180, 'Upside down']]} />
    <Pages p={p} set={set} />
  </>
);
const Crop = ({ p, set }) => (
  <>
    <div className="it-grid2">
      {[['cropTop', 'Top'], ['cropBottom', 'Bottom'], ['cropLeft', 'Left'], ['cropRight', 'Right']].map(([k, label]) => <NumberField key={k} label={label} value={p[k]} onChange={(v) => set({ [k]: v })} />)}
    </div>
    <small className="pt-hint">Margins to trim, in points. 72 points is one inch.</small>
    <Pages p={p} set={set} />
    <Note>The trimmed part is hidden, not deleted. For private details use Black out details.</Note>
  </>
);
const PageSize = ({ p, set }) => (
  <>
    <Choice label="Paper" columns={2} value={p.psPaper} onChange={(psPaper) => set({ psPaper })} options={PAPERS} />
    <Choice label="Direction" columns={3} value={p.psTurn} onChange={(psTurn) => set({ psTurn })} options={[['auto', 'Automatic'], ['portrait', 'Upright'], ['landscape', 'Sideways']]} />
    <Range label="White margin" value={p.psMargin} max={72} unit=" pt" onChange={(psMargin) => set({ psMargin })} />
    <Pages p={p} set={set} />
  </>
);
const PrintLayout = ({ p, set }) => (
  <>
    <Choice label="Pages on each side" columns={4} value={p.plKind} onChange={(plKind) => set({ plKind })} options={[['2', '2'], ['4', '4'], ['6', '6'], ['9', '9']]} />
    <Choice value={p.plKind} onChange={(plKind) => set({ plKind })} options={[['booklet', 'Booklet to fold']]} />
    {p.plKind === 'booklet' && <Note>Print on both sides and flip on the short edge. Then fold the pile in the middle.</Note>}
    <Choice label="Paper" columns={2} value={p.plPaper} onChange={(plPaper) => set({ plPaper })} options={PAPERS.slice(0, 2)} />
    <Range label="Space between" value={p.plGap} max={40} unit=" pt" onChange={(plGap) => set({ plGap })} />
    <Toggle label="Thin line around each page" checked={p.plLines} onChange={(plLines) => set({ plLines })} />
  </>
);

/* ---------- write and sign ---------- */
const WHERE = [['page', 'This page'], ['all', 'Every page'], ['last', 'Last page'], ['some', 'Choose']];

const Chosen = ({ ctx }) => {
  const it = ctx.item;
  if (!it) return null;
  const put = (patch, tag) => ctx.changeItem(it.id, patch, tag);
  return (
    <div className="pt-chosen">
      {it.type === 'text' && (
        <>
          <Field label="Words"><textarea key={it.id} rows={3} autoFocus={it.fresh} onFocus={(e) => it.fresh && e.target.select()} value={it.text} onChange={(e) => put({ text: e.target.value }, 'words')} /></Field>
          <Range label="Size" value={it.size} min={5} max={72} step={0.5} onChange={(size) => put({ size }, 'size')} />
          <Toggle label="Bold" checked={Boolean(it.bold)} onChange={(bold) => put({ bold })} />
        </>
      )}
      {it.type !== 'image' && <Swatches label="Colour" value={it.color} onChange={(color) => put({ color }, 'colour')} options={it.type === 'highlight' ? MARKERS : it.type === 'cover' ? COVERS : INKS} />}
      {['pen', 'tick', 'cross', 'box'].includes(it.type) && <Range label="Line width" value={it.thick} min={0.5} max={10} step={0.5} onChange={(thick) => put({ thick }, 'thick')} />}
      {(it.type === 'image' || it.type === 'pen') && <Range label="Strength" value={it.opacity ?? 100} min={10} unit="%" onChange={(opacity) => put({ opacity }, 'opacity')} />}
      {it.type === 'cover' && <Note tone="warning">This only covers the page. The words below can still be copied. For private details use Black out details.</Note>}
      <Choice label="Put it on" columns={2} value={it.on} onChange={(on) => put({ on, page: on === 'page' ? ctx.page : it.page })} options={WHERE} />
      {it.on === 'some' && <Text label="Pages" value={it.pages || ''} placeholder="Such as 1-3, 5" onChange={(pages) => put({ pages }, 'pages')} />}
      <button type="button" className="secondary" onClick={() => ctx.removeItem(it.id)}><Trash2 size={14} /> Remove</button>
    </div>
  );
};

const MAKERS = [['choose', 'Move', MousePointer2], ['text', 'Text', Type], ['tick', 'Tick', Check], ['cross', 'Cross', X], ['highlight', 'Highlight', Highlighter], ['pen', 'Draw', Pencil], ['box', 'Box', Square], ['cover', 'Cover', SquareDashed]];
const Edit = ({ ctx }) => (
  <>
    <Choice columns={4} label="What to add" value={ctx.mode} onChange={ctx.setMode} options={MAKERS.map(([v, t, Icon]) => [v, <span key={v} className="pt-maker"><Icon size={16} />{t}</span>])} />
    <Upload accept="image/*" onFile={(f) => ctx.addPicture(f, false)}><ImagePlus size={16} /> Add a picture</Upload>
    {!ctx.item && <Note>{{ choose: 'Click anything you added to change it.', text: 'Click the page where the words should start.', pen: 'Draw on the page with your mouse, finger or pen.', tick: 'Click the page to put a tick there.', cross: 'Click the page to put a cross there.' }[ctx.mode] || 'Drag on the page.'}</Note>}
    {!ctx.item && ['pen', 'highlight', 'box', 'cover'].includes(ctx.mode) && (
      <>
        <Swatches label="Colour" value={ctx.style.color} onChange={(color) => ctx.setStyle({ color })} options={ctx.mode === 'highlight' ? MARKERS : ctx.mode === 'cover' ? COVERS : INKS} />
        {(ctx.mode === 'pen' || ctx.mode === 'box') && <Range label="Line width" value={ctx.style.thick} min={0.5} max={10} step={0.5} onChange={(thick) => ctx.setStyle({ thick })} />}
      </>
    )}
    <Chosen ctx={ctx} />
  </>
);
const Sign = ({ ctx }) => (
  <>
    <button type="button" className="secondary" onClick={ctx.openStudio}><PenTool size={15} /> Make a signature</button>
    <Upload accept="image/*" onFile={(f) => ctx.addPicture(f, true)}><ImagePlus size={16} /> Use a picture or seal</Upload>
    <small className="pt-hint">White paper around a photographed signature is taken away.</small>
    {ctx.signatures.length > 0 && (
      <div className="it-field">
        <span className="it-label">Used just now</span>
        <div className="it-thumbs">{ctx.signatures.map((s, i) => <button key={s.url} type="button" title="Put it on this page" aria-label={`Signature ${i + 1}`} onClick={() => ctx.addSignature(s.canvas)}><img src={s.url} alt="" /></button>)}</div>
      </div>
    )}
    <div className="it-row">
      <button type="button" className="secondary" onClick={() => ctx.addText(new Date().toLocaleDateString('en-GB'))}><Calendar size={14} /> Date</button>
      <button type="button" className="secondary" onClick={() => ctx.addText('Name')}><Type size={14} /> Name</button>
    </div>
    <Chosen ctx={ctx} />
    <Note>This places a picture of a signature. It is not a certificate-based digital signature.</Note>
  </>
);

const Forms = ({ p, set, ctx }) => {
  const { fields, values, loading, setValue, sheet } = ctx.form;
  const [open, setOpen] = useState(false);
  if (loading) return <Note>Looking for boxes to fill…</Note>;
  if (!fields.length) return <Note>This PDF has no form boxes. Use Write and mark to type on it.</Note>;
  const ready = fields.filter((f) => f.type !== 'other' && !f.readOnly);
  return (
    <>
      <Note>{ready.length} boxes to fill. Type on the page or in this list.</Note>
      <button type="button" className="secondary" aria-expanded={open} onClick={() => setOpen(!open)}>{open ? <ChevronDown size={14} /> : <ChevronRight size={14} />} List of boxes</button>
      {open && ready.map((f) => (
        f.type === 'check' ? <Toggle key={f.name} label={f.name} checked={Boolean(values[f.name])} onChange={(v) => setValue(f.name, v)} />
          : f.type === 'choice' ? <Select key={f.name} label={f.name} value={values[f.name]} onChange={(v) => setValue(f.name, v)} options={[['', 'Not chosen'], ...f.options.map((o) => [o, o])]} />
            : <Text key={f.name} label={f.name} value={values[f.name]} onChange={(v) => setValue(f.name, v)} />
      ))}
      <Toggle label="Lock the answers" hint="They become part of the page and cannot be changed." checked={p.formFlatten} onChange={(formFlatten) => set({ formFlatten })} />
      <button type="button" className="secondary" disabled={ctx.busy} onClick={ctx.exportForm}><FileSpreadsheet size={14} /> Copy answers to Excel</button>
      <div className="pt-chosen">
        <strong>One form for each row of an Excel file</strong>
        <Upload accept=".xlsx,.xls,.csv" onFile={ctx.form.readSheet}><FileSpreadsheet size={16} /> {sheet ? 'Choose another file' : 'Choose the Excel file'}</Upload>
        {sheet && (
          <>
            <small className="pt-hint">{sheet.name}: {sheet.rows.length} rows. Boxes without a column keep what you typed.</small>
            {ready.map((f) => <Select key={f.name} label={f.name} value={sheet.columns[f.name] || ''} onChange={(h) => ctx.form.setSheet({ ...sheet, columns: { ...sheet.columns, [f.name]: h } })} options={[['', 'No column'], ...sheet.headers.map((h) => [h, h])]} />)}
            <Select label="Name each file after" value={sheet.nameColumn} onChange={(nameColumn) => ctx.form.setSheet({ ...sheet, nameColumn })} options={[['', 'A number'], ...sheet.headers.map((h) => [h, h])]} />
            <button type="button" disabled={ctx.busy || !Object.values(sheet.columns).some(Boolean)} onClick={ctx.form.fillAll}>Make {sheet.rows.length} filled forms</button>
          </>
        )}
      </div>
    </>
  );
};

const Watermark = ({ p, set, ctx }) => (
  <>
    <Choice columns={2} value={p.wmKind} onChange={(wmKind) => set({ wmKind })} options={[['text', 'Words'], ['image', 'Logo or picture']]} />
    {p.wmKind === 'text' ? (
      <>
        <Text label="Words" value={p.wmText} onChange={(wmText) => set({ wmText })} />
        <div className="pt-chips">{['CONFIDENTIAL', 'DRAFT', 'COPY', 'DUPLICATE', 'SPECIMEN'].map((t) => <button key={t} type="button" aria-pressed={p.wmText === t} onClick={() => set({ wmText: t })}>{t}</button>)}</div>
        <Range label="Size" value={p.wmSize} min={8} max={160} onChange={(wmSize) => set({ wmSize })} />
        <Swatches label="Colour" value={p.wmColor} onChange={(wmColor) => set({ wmColor })} options={[['#dc2626', 'Red'], ['#64748b', 'Grey'], ['#12309a', 'Blue']]} />
      </>
    ) : (
      <>
        <Upload accept="image/*" onFile={(wmImage) => set({ wmImage })}><ImagePlus size={16} /> {p.wmImage ? p.wmImage.name : 'Choose the picture'}</Upload>
        {ctx.step && <Note>The picture is not kept when you save a list of steps.</Note>}
        <Range label="Width" value={p.wmImageSize} min={5} max={100} unit="%" onChange={(wmImageSize) => set({ wmImageSize })} />
      </>
    )}
    <Select label="Place" value={p.wmPosition} onChange={(wmPosition) => set({ wmPosition })} options={[['diagonal', 'Slanted across the middle'], ['center', 'Straight in the middle'], ['tile', 'Repeated over the page'], ['top', 'Top'], ['bottom', 'Bottom']]} />
    <Range label="Strength" value={p.wmOpacity} min={5} step={5} unit="%" onChange={(wmOpacity) => set({ wmOpacity })} />
    <Pages p={p} set={set} />
  </>
);
const HF_SPOTS = [['top-left', 'Top left'], ['top-center', 'Top middle'], ['top-right', 'Top right'], ['bottom-left', 'Bottom left'], ['bottom-center', 'Bottom middle'], ['bottom-right', 'Bottom right']];
const HeaderFooter = ({ p, set }) => {
  const [at, setAt] = useState('top-center');
  const put = (spot, text) => set({ hf: { ...p.hf, [spot]: text } });
  return (
    <>
      {HF_SPOTS.map(([id, label]) => <Text key={id} label={label} value={p.hf[id]} onFocus={() => setAt(id)} onChange={(t) => put(id, t)} />)}
      <div className="it-field">
        <span className="it-label">Add to {HF_SPOTS.find(([id]) => id === at)[1].toLowerCase()}</span>
        <div className="pt-chips">{[['{page}', 'Page number'], ['{total}', 'Number of pages'], ['{date}', 'Today'], ['{file}', 'File name']].map(([t, label]) => <button key={t} type="button" onClick={() => put(at, `${p.hf[at]}${p.hf[at] && !p.hf[at].endsWith(' ') ? ' ' : ''}${t}`)}>{label}</button>)}</div>
      </div>
      <Range label="Size" value={p.hfSize} min={6} max={20} onChange={(hfSize) => set({ hfSize })} />
      <Swatches label="Colour" value={p.hfColor} onChange={(hfColor) => set({ hfColor })} options={[['#404040', 'Grey'], ['#000000', 'Black'], ['#12309a', 'Blue']]} />
      <Toggle label="Thin line" checked={p.hfLine} onChange={(hfLine) => set({ hfLine })} />
      <Pages p={p} set={set} />
    </>
  );
};
const PageNumbers = ({ p, set }) => (
  <>
    <div className="it-field">
      <span className="it-label">Place</span>
      <div className="it-spots">{['top-left', 'top-center', 'top-right', 'bottom-left', 'bottom-center', 'bottom-right'].map((v) => <button key={v} type="button" aria-label={v.replace('-', ' ')} aria-pressed={p.pnPosition === v} onClick={() => set({ pnPosition: v })} />)}</div>
    </div>
    <Choice label="Style" columns={2} value={p.pnFormat} onChange={(pnFormat) => set({ pnFormat })} options={[['Page {n} of {total}', 'Page 1 of 10'], ['{n} / {total}', '1 / 10'], ['{n}', '1'], ['- {n} -', '- 1 -']]} />
    <div className="it-grid2">
      <NumberField label="Start from" value={p.pnStart} onChange={(pnStart) => set({ pnStart })} />
      <NumberField label="Text size" min={5} max={40} value={p.pnSize} onChange={(pnSize) => set({ pnSize })} />
    </div>
    <Pages p={p} set={set} />
  </>
);

/* ---------- scans, size, safety ---------- */
const Pictures = ({ p, set, ctx }) => (
  <>
    {ctx.camera}
    <Choice label="Page size" columns={3} value={p.imgPageSize} onChange={(imgPageSize) => set({ imgPageSize })} options={[['a4', 'A4'], ['letter', 'US Letter'], ['fit', 'As picture']]} />
    {p.imgPageSize !== 'fit' && <Choice label="Direction" columns={3} value={p.imgOrientation} onChange={(imgOrientation) => set({ imgOrientation })} options={[['auto', 'Automatic'], ['portrait', 'Upright'], ['landscape', 'Sideways']]} />}
    <Range label="White margin" value={p.imgMargin} max={100} unit=" pt" onChange={(imgMargin) => set({ imgMargin })} />
    {ctx.camera && <Note>To straighten the pages and whiten the paper, choose Keep working on it, then Clean up a scan.</Note>}
  </>
);
const CleanScan = ({ p, set }) => (
  <>
    <Choice label="Look" columns={3} value={p.csLook} onChange={(csLook) => set({ csLook })} options={[['color', 'Colour'], ['grey', 'Grey'], ['bw', 'Black and white']]} />
    <Toggle label="Straighten crooked pages" checked={p.csStraight} onChange={(csStraight) => set({ csStraight })} />
    <Toggle label="Also pages with real text" hint="They become pictures, so their text can no longer be selected." checked={p.csText} onChange={(csText) => set({ csText })} />
    <Pages p={p} set={set} />
  </>
);
const Searchable = ({ p, set }) => <><Reading p={p} set={set} off={false} /><Pages p={p} set={set} /><Note>Takes a few seconds for each page.</Note></>;
const Compress = ({ p, set }) => (
  <>
    <Choice label="How small" value={p.compressLevel} onChange={(compressLevel) => set({ compressLevel })} options={[['light', 'A little: best picture quality'], ['medium', 'Medium: good for email'], ['strong', 'Smallest: pages become pictures'], ['kb', 'Under a size limit']]} />
    {p.compressLevel === 'kb' && (
      <>
        <NumberField label="Largest size in KB" min={10} value={p.compressKB} onChange={(compressKB) => set({ compressKB })} />
        <div className="pt-chips">{[100, 200, 500, 1024, 2048].map((n) => <button key={n} type="button" aria-pressed={p.compressKB === n} onClick={() => set({ compressKB: n })}>{n < 1024 ? `${n} KB` : `${n / 1024} MB`}</button>)}</div>
        <Note>The best quality that fits is used. Text stays selectable unless the limit is very low.</Note>
      </>
    )}
  </>
);
const Plain = (text) => function PlainPanel() { return <Note>{text}</Note>; };
const Redact = ({ p, set, ctx }) => {
  const flip = (k) => set({ redactPatterns: p.redactPatterns.includes(k) ? p.redactPatterns.filter((x) => x !== k) : [...p.redactPatterns, k] });
  return (
    <>
      <Note>Drag over anything on the page, or let the tool find it on every page.</Note>
      <Field label="Words to find"><textarea rows={3} placeholder="One name or number on each line" value={p.redactTerms} onChange={(e) => set({ redactTerms: e.target.value })} /></Field>
      <div className="it-field"><span className="it-label">Find all</span><div className="pt-chips">{[['phone', 'Phone numbers'], ['email', 'Email addresses'], ['aadhaar', 'Aadhaar numbers']].map(([k, t]) => <button key={k} type="button" aria-pressed={p.redactPatterns.includes(k)} onClick={() => flip(k)}>{t}</button>)}</div></div>
      {ctx.found > 0 && <Note>{ctx.found} marked on this page.</Note>}
      {p.redactBoxes.length > 0 && <div className="it-row"><span>{p.redactBoxes.length} drawn by hand</span><button type="button" className="it-link" onClick={() => set({ redactBoxes: [] })}>Clear</button></div>}
      <Note tone="warning">Words inside scans cannot be found. Draw over those. Always look through the finished file before you send it.</Note>
    </>
  );
};
const Hidden = ({ p, set, ctx }) => (
  <>
    {!ctx.step && (ctx.hidden ? (
      <div className="it-field">
        <span className="it-label">Found in this file</span>
        {ctx.hidden.rows.length ? <dl className="pt-facts">{ctx.hidden.rows.map(([k, v]) => <div key={k}><dt>{k}</dt><dd>{v}</dd></div>)}</dl> : <Note>Nothing hidden was found.</Note>}
      </div>
    ) : <Note>Looking…</Note>)}
    <Toggle label="Remove comments and marks too" checked={p.hdNotes} onChange={(hdNotes) => set({ hdNotes })} />
    <Note>Bookmarks are left out as well. Form answers become part of the page.</Note>
  </>
);
const Protect = ({ p, set }) => (
  <>
    <Field label="Password"><input type="password" autoComplete="new-password" value={p.password} onChange={(e) => set({ password: e.target.value })} /></Field>
    <Field label="Type it again"><input type="password" autoComplete="new-password" value={p.password2} onChange={(e) => set({ password2: e.target.value })} /></Field>
    {p.password2 && p.password !== p.password2 && <Note tone="warning">The two passwords are not the same yet.</Note>}
    <Toggle label="Allow printing" checked={p.allowPrinting} onChange={(allowPrinting) => set({ allowPrinting })} />
    <Toggle label="Allow copying text" checked={p.allowCopying} onChange={(allowCopying) => set({ allowCopying })} />
    <Toggle label="Allow changes" checked={p.allowEditing} onChange={(allowEditing) => set({ allowEditing })} />
    <Note>Keep the password safe. Nobody can open the file without it.</Note>
  </>
);
const UnlockPanel = ({ p, set }) => <Field label="Password"><input type="password" autoComplete="off" value={p.password} onChange={(e) => set({ password: e.target.value })} /><small className="pt-hint">Leave it empty if the file opens but does not allow printing or copying.</small></Field>;

/* ---------- to and from PDF ---------- */
const ToExcel = ({ p, set }) => <><Choice label="Layout" value={p.excelLayout} onChange={(excelLayout) => set({ excelLayout })} options={[['single', 'Everything in one sheet'], ['tables', 'Only the tables, in one sheet'], ['pages', 'One sheet for each page']]} /><Reading p={p} set={set} /><Pages p={p} set={set} /></>;
const ToWord = ({ p, set }) => <><Reading p={p} set={set} /><Pages p={p} set={set} /></>;
const ToText = ({ p, set }) => <><Choice label="Save as" columns={2} value={p.textFormat} onChange={(textFormat) => set({ textFormat })} options={[['txt', 'Text file'], ['csv', 'Table file (CSV)']]} /><Reading p={p} set={set} /><Pages p={p} set={set} /></>;
const PictureType = ({ p, set }) => <Choice label="Picture type" columns={2} value={p.imageFormat} onChange={(imageFormat) => set({ imageFormat })} options={[['jpg', 'JPG, smaller'], ['png', 'PNG, sharper']]} />;
const ToJpg = ({ p, set }) => <><PictureType p={p} set={set} /><Choice label="Quality" columns={3} value={p.imageDpi} onChange={(imageDpi) => set({ imageDpi })} options={[[96, 'Screen'], [150, 'Good'], [300, 'Print']]} /><Pages p={p} set={set} /></>;
const Extract = ({ p, set }) => <><PictureType p={p} set={set} /><Pages p={p} set={set} /></>;
const ExcelIn = ({ p, set }) => <><Choice label="Direction" columns={3} value={p.sheetOrientation} onChange={(sheetOrientation) => set({ sheetOrientation })} options={[['auto', 'Automatic'], ['portrait', 'Upright'], ['landscape', 'Sideways']]} /><Note>Long tables get smaller text, and wide ones use A3.</Note></>;
const Html = ({ p, set }) => <Field label="HTML code"><textarea rows={16} value={p.htmlCode} onChange={(e) => set({ htmlCode: e.target.value })} /></Field>;

/* ---------- several steps ---------- */
const newStep = (tool, opts = {}) => ({ id: newId(), tool, opts: { ...DEFAULTS, pageRange: '', ...opts } });
const difference = (opts) => Object.fromEntries(Object.entries(opts).filter(([k, v]) => k in DEFAULTS && JSON.stringify(v) !== JSON.stringify(DEFAULTS[k])));

const Steps = ({ p, set }) => {
  const [openId, setOpenId] = useState(null);
  const [lists, setLists] = useState(loadLists);
  const [name, setName] = useState('');
  const { steps } = p;
  const put = (next) => set({ steps: next });
  const swap = (i, k) => { const next = [...steps]; [next[i], next[k]] = [next[k], next[i]]; put(next); };
  const keep = () => {
    const next = [...lists.filter((l) => l.name !== name.trim()), { name: name.trim(), steps: steps.map((s) => [s.tool, difference(s.opts)]) }];
    setLists(next);
    if (saveLists(next)) toast.success(`"${name.trim()}" is saved in this browser.`);
    else toast.warning('This browser does not allow saving. The list stays until you close the page.');
    setName('');
  };
  const forget = (list) => { const next = lists.filter((l) => l !== list); setLists(next); saveLists(next); };
  return (
    <>
      <div className="it-field">
        <span className="it-label">Start from</span>
        <div className="pt-chips">
          {READY_LISTS.map((l) => <button key={l.name} type="button" onClick={() => put(l.steps.map(([t, o]) => newStep(t, o)))}>{l.name}</button>)}
          {lists.map((l) => <span key={l.name} className="pt-chip"><button type="button" onClick={() => put(l.steps.filter(([t]) => STEP_TOOLS.includes(t)).map(([t, o]) => newStep(t, o)))}>{l.name}</button><button type="button" aria-label={`Delete the list ${l.name}`} onClick={() => forget(l)}><X size={11} /></button></span>)}
        </div>
      </div>
      <ol className="pt-steps">
        {steps.map((s, i) => {
          const tool = TOOLS[s.tool];
          const Panel = PANELS[s.tool];
          const open = openId === s.id;
          return (
            <li key={s.id}>
              <div>
                <button type="button" className="pt-steps__name" aria-expanded={open} onClick={() => setOpenId(open ? null : s.id)}>{open ? <ChevronDown size={14} /> : <ChevronRight size={14} />} {i + 1}. {tool.name}</button>
                <button type="button" aria-label={`Move ${tool.name} up`} disabled={!i} onClick={() => swap(i, i - 1)}><ArrowUp size={13} /></button>
                <button type="button" aria-label={`Move ${tool.name} down`} disabled={i === steps.length - 1} onClick={() => swap(i, i + 1)}><ArrowDown size={13} /></button>
                <button type="button" aria-label={`Remove ${tool.name}`} onClick={() => put(steps.filter((x) => x !== s))}><X size={13} /></button>
              </div>
              {open && <div className="pt-steps__body"><Panel p={s.opts} set={(patch) => put(steps.map((x) => (x === s ? { ...x, opts: { ...x.opts, ...patch } } : x)))} ctx={{ step: true }} /></div>}
            </li>
          );
        })}
      </ol>
      <Field label="Add a step">
        <select value="" onChange={(e) => { const s = newStep(e.target.value); put([...steps, s]); setOpenId(s.id); }}>
          <option value="">Choose…</option>
          {STEP_TOOLS.map((id) => <option key={id} value={id}>{TOOLS[id].name}</option>)}
        </select>
      </Field>
      {steps.findIndex((s) => s.tool === 'protect') >= 0 && steps.findIndex((s) => s.tool === 'protect') < steps.length - 1 && <Note tone="warning">Put Lock with a password last. The steps after it cannot open the locked file.</Note>}
      {steps.length > 0 && (
        <div className="pt-save">
          <input type="text" aria-label="Name for this list" placeholder="Name this list to keep it" value={name} onChange={(e) => setName(e.target.value)} />
          <button type="button" className="secondary" disabled={!name.trim()} onClick={keep}><Save size={14} /> Save</button>
        </div>
      )}
      <Note>Settings are saved in this browser. Passwords are never saved.</Note>
    </>
  );
};

export const PANELS = {
  organize: Organize, merge: Merge, split: Split, deletePages: Remove, rotate: Rotate, crop: Crop, pageSize: PageSize, printLayout: PrintLayout,
  edit: Edit, sign: Sign, forms: Forms, watermark: Watermark, headerFooter: HeaderFooter, pageNumbers: PageNumbers,
  scan: Pictures, cleanScan: CleanScan, searchable: Searchable, compress: Compress, repair: Plain('Rebuilds the file from the pages that can still be read.'),
  redact: Redact, removeHidden: Hidden, protect: Protect, unlock: UnlockPanel, compare: Plain('Add the older file first, then the newer one. You can drag them to swap.'),
  pdf2excel: ToExcel, pdf2word: ToWord, pdf2text: ToText, pdf2jpg: ToJpg, pictures: Extract, pdf2pdfa: Plain('If the file has fonts or features PDF/A does not allow, its pages are saved as pictures.'),
  jpg2pdf: Pictures, word2pdf: Plain('For an exact copy of a complex layout, use Save as PDF in Word.'), excel2pdf: ExcelIn,
  ppt2pdf: Plain('Text, shapes, tables and pictures are kept. Charts and SmartArt are not; use PowerPoint for those.'), html2pdf: Html, steps: Steps
};

/** Reads something about a file for a panel, again when the file changes. */
export const useAbout = (file, read) => {
  const [state, setState] = useState({ file: null, value: null });
  useEffect(() => {
    if (!file) return undefined;
    let stopped = false;
    read(file).then((value) => { if (!stopped) setState({ file, value }); }, () => { if (!stopped) setState({ file, value: null, failed: true }); });
    return () => { stopped = true; };
  }, [file, read]);
  return file && state.file === file ? state : { value: null };
};
