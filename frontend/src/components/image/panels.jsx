import { useState } from 'react';
import { ArrowDown, ArrowUp, Brush, Crosshair, FlipHorizontal2, FlipVertical2, RotateCcw, RotateCw, ScanFace, Trash2, Upload, Wand2 } from 'lucide-react';
import { FORM_PRESETS, PAPERS, PRINT_SIZES } from '../../utils/image/presets';
import { INK_COLORS } from '../../utils/image/signature';
import { resizeTarget } from '../../utils/image/render';
import { sizeText } from '../../utils/image/encode';
import { Choice, Field, Note, NumberField, Range, Swatches, Toggle } from './controls';
import { DEFAULTS } from './tools';

const PAPER_COLORS = [['#ffffff', 'White'], ['#dbeafe', 'Light blue']];
const INKS = [['keep', 'As it is'], [INK_COLORS.black, 'Black'], [INK_COLORS.blue, 'Blue']];

const FormPanel = ({ p, set, ctx }) => {
  const [name, setName] = useState('');
  const own = ctx.ownPresets;
  const groups = [...new Set(FORM_PRESETS.map((x) => x.group))];
  const pick = (id) => {
    const found = [...FORM_PRESETS, ...own].find((x) => x.id === id);
    if (found) set({ preset: id, kind: found.kind, w: found.w, h: found.h, min: found.min, max: found.max, dpi: found.dpi || 0 });
    else set({ preset: 'custom' });
  };
  const size = (patch) => set({ ...patch, preset: 'custom' });
  const frame = ctx.info.frame;
  return (
    <>
      <Field label="Size">
        <select value={p.preset} onChange={(e) => pick(e.target.value)}>
          {own.length > 0 && <optgroup label="My sizes">{own.map((x) => <option key={x.id} value={x.id}>{x.name}</option>)}</optgroup>}
          {groups.map((g) => <optgroup key={g} label={g}>{FORM_PRESETS.filter((x) => x.group === g).map((x) => <option key={x.id} value={x.id}>{x.name}</option>)}</optgroup>)}
          <option value="custom">Type my own size…</option>
        </select>
      </Field>
      <div className="it-grid2">
        <NumberField label="Width, px" value={p.w} min={1} max={4000} onChange={(w) => size({ w })} />
        <NumberField label="Height, px" value={p.h} min={1} max={4000} onChange={(h) => size({ h })} />
        <NumberField label="Smallest, KB" value={p.min} onChange={(min) => size({ min })} />
        <NumberField label="Largest, KB" value={p.max} onChange={(max) => size({ max })} />
      </div>
      {p.preset === 'custom' && (
        <>
          <Choice value={p.kind} onChange={(kind) => size({ kind })} columns={2} options={[['photo', 'Photo'], ['signature', 'Signature']]} />
          <div className="it-row">
            <input type="text" aria-label="Name for this size" placeholder="Name, such as Admission photo" value={name} onChange={(e) => setName(e.target.value)} />
            <button type="button" className="secondary" disabled={!name.trim() || !p.w || !p.h} onClick={() => { ctx.savePreset(name.trim()); setName(''); }}>Keep</button>
          </div>
        </>
      )}
      {own.some((x) => x.id === p.preset) && <button type="button" className="it-link" onClick={() => ctx.forgetPreset(p.preset)}>Forget this size</button>}
      {FORM_PRESETS.find((x) => x.id === p.preset)?.group.startsWith('Exams') && <Note>Exam rules can change. Compare these numbers with the notice.</Note>}

      {p.kind === 'photo' ? (
        <>
          <Swatches label="Background" value={p.background} onChange={(background) => set({ background })} options={[['keep', 'As it is'], ...PAPER_COLORS]} />
          {p.background !== 'keep' && <Range label="Cut closer to the person" value={p.edge} reset={50} onChange={(edge) => set({ edge })} ends={['Keep more', 'Cut closer']} />}
          <div className="it-field">
            <span className="it-label">Words under the photo</span>
            {p.nameFromFile ? null : <input type="text" aria-label="Name under the photo" placeholder="Name (leave empty for none)" value={p.stripName} onChange={(e) => set({ stripName: e.target.value })} />}
            <input type="text" aria-label="Date under the photo" placeholder="Date, such as 01-01-2027" value={p.stripDate} onChange={(e) => set({ stripDate: e.target.value })} />
            {ctx.count > 1 && <Toggle label="Use each file's name" checked={p.nameFromFile} onChange={(nameFromFile) => set({ nameFromFile })} />}
          </div>
        </>
      ) : (
        <>
          <Toggle label="Clean the paper to white" hint="Takes away shadows, lines and dust around the ink." checked={p.clean} onChange={(clean) => set({ clean })} />
          {p.clean && (
            <>
              <Range label="How dark ink must be" value={p.tolerance} reset={35} onChange={(tolerance) => set({ tolerance })} ends={['Keep faint ink', 'Only dark ink']} />
              <Swatches label="Ink" value={p.ink} onChange={(ink) => set({ ink })} options={INKS} />
            </>
          )}
        </>
      )}
      {frame && (
        <Range
          label="Zoom"
          value={Math.round(frame.zoom * 100)}
          min={p.kind === 'photo' ? 100 : 40}
          max={p.kind === 'photo' ? 800 : 300}
          unit="%"
          onChange={(z) => ctx.setFrame({ ...frame, zoom: z / 100 })}
        />
      )}
      {ctx.placed && <button type="button" className="secondary" onClick={() => ctx.setFrame(null)}><ScanFace size={15} /> Place it automatically again</button>}
      {ctx.info.faces === 0 && <Note tone="warning">No face was found, so the middle is used. Drag the photo into place.</Note>}
      {ctx.info.faces > 1 && <Note tone="warning">{ctx.info.faces} faces were found. The largest is used.</Note>}
      {ctx.info.blurry && <Note tone="warning">The photo is being enlarged and may look soft. Use a larger original if you can.</Note>}
    </>
  );
};

const SheetPanel = ({ p, set, ctx }) => (
  <>
    <Field label="Photo size">
      <select value={p.size} onChange={(e) => { const s = PRINT_SIZES.find((x) => x.id === e.target.value); set({ size: s.id, ...(s.id === 'own' ? {} : { w: s.w, h: s.h }) }); }}>
        {PRINT_SIZES.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
      </select>
    </Field>
    {p.size === 'own' && (
      <div className="it-grid2">
        <NumberField label="Width, mm" value={p.w} min={5} max={300} onChange={(w) => set({ w })} />
        <NumberField label="Height, mm" value={p.h} min={5} max={300} onChange={(h) => set({ h })} />
      </div>
    )}
    <Field label="Paper">
      <select value={p.paper} onChange={(e) => set({ paper: e.target.value })}>{PAPERS.map((x) => <option key={x.id} value={x.id}>{x.name}</option>)}</select>
    </Field>
    <Toggle label="Fill the whole sheet" checked={p.fill} onChange={(fill) => set({ fill })} />
    {!p.fill && <NumberField label={p.all ? 'Copies of each' : 'Copies'} value={p.count} min={1} max={200} onChange={(count) => set({ count })} />}
    {ctx.count > 1 && <Toggle label={`Use all ${ctx.count} open pictures`} checked={p.all} onChange={(all) => set({ all })} />}
    <Range label="Space between photos" value={p.gap} max={15} unit=" mm" onChange={(gap) => set({ gap })} />
    <Toggle label="Thin lines to cut along" checked={p.lines} onChange={(lines) => set({ lines })} />
    {ctx.sheet && <Note>{ctx.sheet.perPage ? `${ctx.sheet.perPage} fit on one sheet. This makes ${ctx.sheet.pages.length} ${ctx.sheet.pages.length === 1 ? 'page' : 'pages'}.` : 'This photo is too large for the paper.'} When you print, choose 100% or “Actual size”.</Note>}
  </>
);

const BackgroundPanel = ({ p, set, ctx }) => {
  const mode = p.mode === 'auto' ? ctx.info.mode || 'person' : p.mode;
  const brush = (kind) => set({ brush: p.brush === kind ? 'off' : kind });
  return (
    <>
      <Choice label="What is in the picture?" value={mode} onChange={(m) => set({ mode: m, strokes: [] })} columns={2} options={[['person', 'A person'], ['signature', 'Ink on paper'], ['color', 'One-colour back'], ['green', 'Green screen']]} />
      {mode === 'person' && <Range label="Cut line" value={p.edge} reset={50} onChange={(edge) => set({ edge })} ends={['Keep more', 'Cut closer']} />}
      {mode === 'color' && <Note><Crosshair size={14} /> Click the colour to remove on the picture.</Note>}
      {mode !== 'person' && (
        <>
          <Range label={mode === 'signature' ? 'How dark ink must be' : 'How much to remove'} value={p.tolerance} reset={35} onChange={(tolerance) => set({ tolerance })} ends={mode === 'signature' ? ['Keep faint ink', 'Only dark ink'] : ['Less', 'More']} />
          <Range label="Soft edges" value={p.softness} reset={30} onChange={(softness) => set({ softness })} />
        </>
      )}
      {mode === 'signature' && (
        <>
          <Swatches label="Ink" value={p.ink} onChange={(ink) => set({ ink })} options={INKS} />
          <Toggle label="Remove dust and specks" checked={p.despeckle} onChange={(despeckle) => set({ despeckle })} />
          <Toggle label="Cut off empty space" hint="The dashed line shows what is kept." checked={p.trim} onChange={(trim) => set({ trim })} />
        </>
      )}
      <Swatches label="New background" value={p.fill} onChange={(fill) => set({ fill })} options={[['none', 'None'], ...PAPER_COLORS]} />
      <div className="it-field">
        <span className="it-label">Fix by hand</span>
        <div className="it-choice" style={{ gridTemplateColumns: '1fr 1fr' }}>
          <button type="button" aria-pressed={p.brush === 'erase'} onClick={() => brush('erase')}><Brush size={14} /> Erase</button>
          <button type="button" aria-pressed={p.brush === 'restore'} onClick={() => brush('restore')}><Brush size={14} /> Bring back</button>
        </div>
      </div>
      {p.brush !== 'off' && <Range label="Brush size" value={p.brushSize} min={0.5} max={20} step={0.5} onChange={(brushSize) => set({ brushSize })} />}
      {p.strokes.length > 0 && <button type="button" className="it-link" onClick={() => set({ strokes: p.strokes.slice(0, -1) })}>Take back the last brush mark</button>}
    </>
  );
};

const RATIOS = [['free', 'Free'], ['1', '1:1'], [String(35 / 45), '3.5 × 4.5'], [String(4 / 3), '4:3'], [String(210 / 297), 'A4'], [String(16 / 9), '16:9']];

const CropPanel = ({ p, set, ctx }) => {
  const turn = (patch) => set({ ...patch, box: null });
  const [w, h] = ctx.turnedSize;
  const box = p.box || { x: 0, y: 0, w: 1, h: 1 };
  const px = (key, total) => Math.round(box[key] * total);
  const type = (key, total) => (v) => {
    const next = { ...box, [key]: Math.max(0, Number(v) || 0) / total };
    next.x = Math.min(next.x, 1 - 1 / w);
    next.y = Math.min(next.y, 1 - 1 / h);
    next.w = Math.max(1 / w, Math.min(next.w, 1 - next.x));
    next.h = Math.max(1 / h, Math.min(next.h, 1 - next.y));
    set({ box: next, ratio: 'free' });
  };
  return (
    <>
      <div className="it-choice" style={{ gridTemplateColumns: 'repeat(4, 1fr)' }}>
        <button type="button" title="Rotate left" aria-label="Rotate left" onClick={() => turn({ turns: (p.turns + 3) % 4 })}><RotateCcw size={16} /></button>
        <button type="button" title="Rotate right" aria-label="Rotate right" onClick={() => turn({ turns: (p.turns + 1) % 4 })}><RotateCw size={16} /></button>
        <button type="button" title="Flip left to right" aria-label="Flip left to right" aria-pressed={p.flipH} onClick={() => turn({ flipH: !p.flipH })}><FlipHorizontal2 size={16} /></button>
        <button type="button" title="Flip top to bottom" aria-label="Flip top to bottom" aria-pressed={p.flipV} onClick={() => turn({ flipV: !p.flipV })}><FlipVertical2 size={16} /></button>
      </div>
      <Range label="Straighten" value={p.angle} min={-20} max={20} step={0.1} unit="°" reset={0} onChange={(angle) => set({ angle })} />
      <Choice label="Shape" value={p.ratio} onChange={ctx.setRatio} columns={3} options={RATIOS} />
      <div className="it-grid2">
        <NumberField label="Width, px" value={px('w', w)} min={1} onChange={type('w', w)} />
        <NumberField label="Height, px" value={px('h', h)} min={1} onChange={type('h', h)} />
        <NumberField label="From left, px" value={px('x', w)} onChange={type('x', w)} />
        <NumberField label="From top, px" value={px('y', h)} onChange={type('y', h)} />
      </div>
      {p.box && <button type="button" className="it-link" onClick={() => set({ box: null })}>Keep the whole picture</button>}
    </>
  );
};

const AdjustPanel = ({ p, set }) => (
  <>
    <button type="button" className={p.auto ? '' : 'secondary'} aria-pressed={p.auto} onClick={() => set({ auto: !p.auto })}><Wand2 size={15} /> {p.auto ? 'Automatic fix is on' : 'Fix automatically'}</button>
    <Choice label="Look" value={p.look} onChange={(look) => set({ look })} columns={2} options={[['none', 'Colour'], ['grey', 'Grey'], ['sepia', 'Sepia'], ['scan', 'Clean scan']]} />
    <Range label="Brightness" value={p.brightness} min={-100} max={100} reset={0} onChange={(brightness) => set({ brightness })} />
    <Range label="Contrast" value={p.contrast} min={-100} max={100} reset={0} onChange={(contrast) => set({ contrast })} />
    <Range label="Lighten dark parts" value={p.shadows} reset={0} onChange={(shadows) => set({ shadows })} />
    <Range label="Colour strength" value={p.saturation} min={-100} max={100} reset={0} onChange={(saturation) => set({ saturation })} />
    <Range label="Warmth" value={p.warmth} min={-100} max={100} reset={0} onChange={(warmth) => set({ warmth })} ends={['Cooler', 'Warmer']} />
    <Range label="Sharpen" value={p.sharpen} reset={0} onChange={(sharpen) => set({ sharpen, soften: 0 })} />
    <Range label="Soften" value={p.soften} reset={0} onChange={(soften) => set({ soften, sharpen: 0 })} />
  </>
);

const ResizePanel = ({ p, set, ctx }) => {
  const { width, height } = ctx.size;
  const [w, h] = resizeTarget(p, width, height);
  return (
    <>
      <Choice value={p.mode} onChange={(mode) => set({ mode })} columns={2} options={[['px', 'By pixels'], ['percent', 'By percent']]} />
      {p.mode === 'px' ? (
        <>
          <div className="it-grid2">
            <NumberField label="Width, px" min={1} value={p.lock && p.last === 'h' && p.h ? w : p.w === '' ? width : p.w} onChange={(v) => set({ w: v, last: 'w', ...(p.lock ? { h: '' } : {}) })} />
            <NumberField label="Height, px" min={1} value={p.lock && p.last === 'w' && p.w ? h : p.h === '' ? height : p.h} onChange={(v) => set({ h: v, last: 'h', ...(p.lock ? { w: '' } : {}) })} />
          </div>
          <Toggle label="Keep the shape" hint="Width and height change together." checked={p.lock} onChange={(lock) => set({ lock })} />
        </>
      ) : (
        <>
          <Range label="New size" value={p.percent} min={5} max={400} unit="%" onChange={(percent) => set({ percent })} />
          <Choice value={p.percent} onChange={(percent) => set({ percent })} columns={4} options={[[50, 'Half'], [200, '2 ×'], [300, '3 ×'], [400, '4 ×']]} />
        </>
      )}
      <Toggle label="Crisper when enlarging" checked={p.crisp} onChange={(crisp) => set({ crisp })} />
      <Note>{width} × {height} px becomes <strong>{w} × {h} px</strong></Note>
    </>
  );
};

const FlattenPanel = ({ p, set }) => (
  <>
    <Note>Drag the four dots to the corners of the page, card or mark list.</Note>
    <Choice label="Shape of the page" value={p.shape} onChange={(shape) => set({ shape })} columns={3} options={[['auto', 'From dots'], ['a4', 'A4'], ['card', 'ID card']]} />
    <button type="button" className="it-link" onClick={() => set({ corners: DEFAULTS.flatten.corners })}>Put the dots back</button>
  </>
);

const HidePanel = ({ p, set, ctx }) => (
  <>
    <button type="button" className="secondary" disabled={ctx.working} onClick={ctx.hideFaces}><ScanFace size={15} /> Find and hide all faces</button>
    <Choice label="How to hide it" value={p.style} onChange={(style) => set({ style })} columns={3} options={[['black', 'Black box'], ['pixels', 'Pixels'], ['blur', 'Blur']]} />
    {p.style !== 'black' && <Range label="Strength" value={p.strength} onChange={(strength) => set({ strength })} />}
    {p.style !== 'black' && <Note tone="warning">Use the black box for register numbers and marks. It is the only one that nobody can guess back.</Note>}
    <div className="it-row">
      <span>{p.areas.length ? `${p.areas.length} ${p.areas.length === 1 ? 'place' : 'places'} hidden` : 'Nothing hidden yet'}</span>
      {p.areas.length > 0 && <button type="button" className="it-link" onClick={() => set({ areas: [] })}>Show all again</button>}
    </div>
  </>
);

const PlacePanel = ({ p, set, ctx }) => (
  <>
    <label className="it-upload">
      <input type="file" accept="image/*,.svg" data-no-drop onChange={(e) => { const [file] = e.target.files; e.target.value = ''; if (file) ctx.placeFile(file); }} />
      <Upload size={16} /> {p.image ? 'Choose another picture' : 'Choose a signature or logo'}
    </label>
    {ctx.others.length > 0 && (
      <div className="it-field">
        <span className="it-label">Or one that is open</span>
        <div className="it-thumbs">{ctx.others.map((d) => <button key={d.id} type="button" title={d.name} aria-label={`Place ${d.name}`} onClick={() => ctx.placeDoc(d)}>{d.thumb && <img src={d.thumb} alt="" />}</button>)}</div>
      </div>
    )}
    <button type="button" className="it-link" onClick={() => ctx.open('sign')}>Draw a signature</button>
    {p.image && (
      <>
        <Toggle label="Take away white paper" hint="For signatures and seals. Turn off for colour logos." checked={p.dropPaper} onChange={(dropPaper) => set({ dropPaper, box: null })} />
        <Range label="Strength" value={p.opacity} min={10} unit="%" onChange={(opacity) => set({ opacity })} />
        <Range label="Turn" value={p.angle} min={-180} max={180} unit="°" reset={0} onChange={(angle) => set({ angle })} />
      </>
    )}
  </>
);

const SPOTS = [[0.15, 0.1], [0.5, 0.1], [0.85, 0.1], [0.15, 0.5], [0.5, 0.5], [0.85, 0.5], [0.15, 0.9], [0.5, 0.9], [0.85, 0.9]];
const SPOT_NAMES = ['Top left', 'Top', 'Top right', 'Left', 'Centre', 'Right', 'Bottom left', 'Bottom', 'Bottom right'];

const WatermarkPanel = ({ p, set }) => (
  <>
    <Field label="Words"><input type="text" value={p.text} onChange={(e) => set({ text: e.target.value })} /></Field>
    <Toggle label="Repeat across the whole picture" checked={p.tile} onChange={(tile) => set({ tile })} />
    {!p.tile && (
      <div className="it-field" role="group" aria-label="Place">
        <span className="it-label">Place</span>
        <div className="it-spots">{SPOTS.map(([x, y], i) => <button key={SPOT_NAMES[i]} type="button" aria-label={SPOT_NAMES[i]} title={SPOT_NAMES[i]} aria-pressed={p.x === x && p.y === y} onClick={() => set({ x, y })} />)}</div>
      </div>
    )}
    <Range label="Size" value={p.size} min={2} max={30} onChange={(size) => set({ size })} />
    <Range label="Strength" value={p.opacity} min={5} unit="%" onChange={(opacity) => set({ opacity })} />
    <Range label="Turn" value={p.angle} min={-90} max={90} unit="°" reset={0} onChange={(angle) => set({ angle })} />
    <Swatches label="Colour" value={p.color} onChange={(color) => set({ color })} options={[['#dc2626', 'Red'], ['#111111', 'Black'], ['#ffffff', 'White']]} />
  </>
);

const CaptionPanel = ({ p, set }) => (
  <>
    <Field label="Top"><input type="text" value={p.top} placeholder="Words at the top" onChange={(e) => set({ top: e.target.value })} /></Field>
    <Field label="Bottom"><input type="text" value={p.bottom} placeholder="Words at the bottom" onChange={(e) => set({ bottom: e.target.value })} /></Field>
    <Range label="Size" value={p.size} min={3} max={20} onChange={(size) => set({ size })} />
    <Toggle label="Capital letters" checked={p.capitals} onChange={(capitals) => set({ capitals })} />
  </>
);

const SavePanel = ({ p, set, ctx }) => {
  const png = p.type === 'image/png';
  return (
    <>
      <Choice label="Format" value={p.type} onChange={(type) => set({ type })} columns={3} options={[['image/jpeg', 'JPG', 'For photos and most forms'], ['image/png', 'PNG', 'Keeps a see-through background'], ['image/webp', 'WebP', 'Small, for websites']]} />
      <Choice label="Size of the file" value={p.way} onChange={(way) => set({ way })} columns={2} options={[['kb', 'Under a limit'], ['quality', 'By quality']]} />
      {p.way === 'kb' ? (
        <>
          <NumberField label="Largest, KB" value={p.maxKB} min={1} onChange={(maxKB) => set({ maxKB })} />
          <Choice value={p.maxKB} onChange={(maxKB) => set({ maxKB })} columns={4} options={[[20, '20'], [50, '50'], [100, '100'], [500, '500']]} />
          <Toggle label="Use fewer pixels if needed" checked={p.mayShrink} onChange={(mayShrink) => set({ mayShrink })} />
        </>
      ) : png ? <Note>PNG always keeps full quality.</Note> : <Range label="Quality" value={p.quality} min={10} max={100} unit="%" onChange={(quality) => set({ quality })} />}
      {p.type === 'image/jpeg' && ctx.seeThrough && <Swatches label="JPG has no see-through. Fill it with" value={p.background} onChange={(background) => set({ background })} options={PAPER_COLORS} />}
      {ctx.file && ctx.original > 0 && <Note>Was {sizeText(ctx.original)}{ctx.file.blob.size < ctx.original ? `, now ${Math.round((1 - ctx.file.blob.size / ctx.original) * 100)}% smaller` : '. This is not smaller than before'}</Note>}
    </>
  );
};

const CombinePanel = ({ p, set, ctx }) => (
  <>
    <Choice label="Layout" value={p.direction} onChange={(direction) => set({ direction })} columns={3} options={[['down', 'One below'], ['across', 'Side by side'], ['grid', 'Grid']]} />
    {p.direction === 'grid' && <Range label="Columns" value={p.columns} min={2} max={6} onChange={(columns) => set({ columns })} />}
    <Range label="Space" value={p.gap} max={20} onChange={(gap) => set({ gap })} />
    <Toggle label="Make them the same size" checked={p.same} onChange={(same) => set({ same })} />
    <Swatches label="Background" value={p.background} onChange={(background) => set({ background })} options={[['#ffffff', 'White'], ['none', 'None']]} />
    <div className="it-field">
      <span className="it-label">Order</span>
      <ol className="it-order">
        {ctx.docs.map((d, i) => (
          <li key={d.id}>
            {d.thumb && <img src={d.thumb} alt="" />}<span>{d.name}</span>
            <button type="button" className="ui-icon-btn" aria-label={`Move ${d.name} up`} disabled={!i} onClick={() => ctx.move(d.id, -1)}><ArrowUp size={14} /></button>
            <button type="button" className="ui-icon-btn" aria-label={`Move ${d.name} down`} disabled={i === ctx.docs.length - 1} onClick={() => ctx.move(d.id, 1)}><ArrowDown size={14} /></button>
            <button type="button" className="ui-icon-btn" aria-label={`Close ${d.name}`} onClick={() => ctx.remove(d.id)}><Trash2 size={14} /></button>
          </li>
        ))}
      </ol>
    </div>
    {ctx.count < 2 && <Note>Open one more picture to join them.</Note>}
  </>
);

const HtmlPanel = ({ p, set }) => (
  <>
    <Field label="HTML code"><textarea rows={9} value={p.code} spellCheck={false} onChange={(e) => set({ code: e.target.value })} /></Field>
    <div className="it-grid2">
      <NumberField label="Width, px" value={p.w} min={1} onChange={(w) => set({ w })} />
      <NumberField label="Height, px" value={p.h} min={1} onChange={(h) => set({ h })} />
    </div>
    <Note>Pictures linked from the web are left out.</Note>
  </>
);

export const PANELS = {
  form: FormPanel,
  sheet: SheetPanel,
  background: BackgroundPanel,
  crop: CropPanel,
  adjust: AdjustPanel,
  resize: ResizePanel,
  flatten: FlattenPanel,
  hide: HidePanel,
  place: PlacePanel,
  watermark: WatermarkPanel,
  caption: CaptionPanel,
  save: SavePanel,
  combine: CombinePanel,
  html: HtmlPanel
};
