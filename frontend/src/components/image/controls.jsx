import { useId } from 'react';

export const Range = ({ label, value, onChange, min = 0, max = 100, step = 1, unit = '', ends, reset }) => {
  const id = useId();
  return (
    <div className="it-range">
      <div className="it-range__top">
        <label htmlFor={id}>{label}</label>
        {reset !== undefined && value !== reset && <button type="button" className="it-link" onClick={() => onChange(reset)}>Reset</button>}
        <output htmlFor={id}>{value}{unit}</output>
      </div>
      <input id={id} type="range" min={min} max={max} step={step} value={value} style={{ '--fill': `${((value - min) / (max - min)) * 100}%` }} onChange={(e) => onChange(Number(e.target.value))} />
      {ends && <div className="it-range__ends"><span>{ends[0]}</span><span>{ends[1]}</span></div>}
    </div>
  );
};

/** One choice out of a few, all in view. options: [value, label, hint?] */
export const Choice = ({ label, value, onChange, options, columns }) => (
  <div className="it-field" role="group" aria-label={label}>
    {label && <span className="it-label">{label}</span>}
    <div className="it-choice" style={columns ? { gridTemplateColumns: `repeat(${columns}, minmax(0, 1fr))` } : undefined}>
      {options.map(([v, text, hint]) => (
        <button key={String(v)} type="button" aria-pressed={v === value} title={hint} onClick={() => onChange(v)}>{text}</button>
      ))}
    </div>
  </div>
);

export const Toggle = ({ label, hint, checked, onChange }) => (
  <label className="it-toggle">
    <input type="checkbox" role="switch" checked={checked} onChange={(e) => onChange(e.target.checked)} />
    <span><strong>{label}</strong>{hint && <small>{hint}</small>}</span>
  </label>
);

export const Field = ({ label, children }) => <label className="it-field"><span className="it-label">{label}</span>{children}</label>;

export const NumberField = ({ label, value, onChange, min = 0, max, step = 1 }) => (
  <Field label={label}>
    <input type="number" inputMode="decimal" min={min} max={max} step={step} value={value} onChange={(e) => onChange(e.target.value === '' ? '' : Number(e.target.value))} />
  </Field>
);

/** Ready colours plus a free choice. options: [value, name]; 'none' and 'keep' show as a pattern. */
export const Swatches = ({ label, value, onChange, options }) => {
  const own = !options.some(([v]) => v === value);
  return (
    <div className="it-field" role="group" aria-label={label}>
      <span className="it-label">{label}</span>
      <div className="it-swatches">
        {options.map(([v, name]) => (
          <button key={v} type="button" aria-pressed={v === value} aria-label={name} title={name} onClick={() => onChange(v)}>
            <i className={v[0] === '#' ? '' : `is-${v}`} style={v[0] === '#' ? { background: v } : undefined} />
            <span>{name}</span>
          </button>
        ))}
        <label className={own ? 'is-on' : ''} title="Choose another colour">
          <input type="color" value={own && value[0] === '#' ? value : '#dbeafe'} onChange={(e) => onChange(e.target.value)} />
          <span>Other</span>
        </label>
      </div>
    </div>
  );
};

export const Note = ({ tone = 'info', children }) => <p className={`it-note is-${tone}`}>{children}</p>;
