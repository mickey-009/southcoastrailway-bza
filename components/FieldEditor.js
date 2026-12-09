'use client';

import { useEffect, useRef, useState } from 'react';
import { FIELD_DEFS, FONT_OPTIONS } from '../lib/fields';

const clamp = (v, min = 0, max = 1) => Math.min(max, Math.max(min, v));

export default function FieldEditor({
  templateUrl,
  templateSize,
  layout,
  columnMap,
  sampleRow,
  samplePhoto,
  selectedKey,
  onSelect,
  onChange,
}) {
  const canvasRef = useRef(null);
  const selected = FIELD_DEFS.find((d) => d.key === selectedKey);
  const selectedField = selected ? layout[selected.key] : null;

  // Drag a field: convert pointer position to 0..1 coordinates of the template.
  function startDrag(event, key) {
    event.preventDefault();
    onSelect(key);
    const target = event.currentTarget;
    target.setPointerCapture(event.pointerId);

    const move = (e) => {
      const rect = canvasRef.current.getBoundingClientRect();
      onChange(key, {
        x: clamp((e.clientX - rect.left) / rect.width),
        y: clamp((e.clientY - rect.top) / rect.height),
      });
    };
    const up = () => {
      target.removeEventListener('pointermove', move);
      target.removeEventListener('pointerup', up);
    };
    target.addEventListener('pointermove', move);
    target.addEventListener('pointerup', up);
  }

  const aspect = templateSize.h / templateSize.w;

  return (
    <div>
      <div className="editor-wrap">
        <div style={{ width: '100%', maxWidth: 760 }}>
          <div
            ref={canvasRef}
            className="editor-canvas"
            onPointerDown={(e) => {
              if (e.target === e.currentTarget || e.target.tagName === 'IMG') onSelect(null);
            }}
          >
            <img className="bg" src={templateUrl} alt="Template" draggable={false} />

            {FIELD_DEFS.map((def) => {
              const field = layout[def.key];
              const hasColumn = Boolean(columnMap[def.key]);
              const isSelected = selectedKey === def.key;
              const classes = [
                'field-box',
                def.type === 'image' ? 'photo' : '',
                isSelected ? 'selected' : '',
                hasColumn ? '' : 'disabled',
              ].join(' ');

              const style = {
                left: `${field.x * 100}%`,
                top: `${field.y * 100}%`,
              };

              if (def.type === 'image') {
                style.width = `${field.w * 100}%`;
                style.height = `${field.h * 100}%`;
                if (hasColumn && samplePhoto) {
                  style.backgroundImage = `url("${samplePhoto}")`;
                  style.backgroundSize = 'cover';
                  style.backgroundPosition = 'center';
                  style.border = '1px solid var(--accent)';
                }
              } else {
                // Font size is relative to the template height, expressed in container width units.
                style.fontFamily = field.font;
                style.fontWeight = field.bold ? 700 : 400;
                style.color = field.color;
                style.fontSize = `${field.size * aspect * 100}cqw`;
              }

              const sample = hasColumn ? String(sampleRow?.[columnMap[def.key]] ?? '') : '';
              const preview = def.type === 'image'
                ? 'Photo'
                : sample || `{{${def.label}}}`;

              return (
                <div
                  key={def.key}
                  className={classes}
                  style={style}
                  onPointerDown={(e) => hasColumn && startDrag(e, def.key)}
                  title={hasColumn ? `Drag to move ${def.label}` : `No "${def.label}" column in the sheet`}
                >
                  {def.type === 'image' ? (samplePhoto && hasColumn ? null : preview) : <span>{preview}</span>}
                  {isSelected && <span className="tag">{def.label}</span>}
                </div>
              );
            })}
          </div>
        </div>
      </div>

      <p className="hint" style={{ marginTop: 10 }}>
        Drag the fields to where they should appear on the certificate. Fields not found in the sheet are greyed out and are not drawn.
      </p>

      {selected && selectedField && (
        <div className="settings">
          <h3>{selected.label} settings</h3>
          <div className="settings-grid">
            <NumberControl label="Horizontal position" value={selectedField.x} min={0} max={1}
              scale={100} step={1} decimals={0} unit="%"
              onChange={(v) => onChange(selected.key, { x: v })} />
            <NumberControl label="Vertical position" value={selectedField.y} min={0} max={1}
              scale={100} step={1} decimals={0} unit="%"
              onChange={(v) => onChange(selected.key, { y: v })} />

            {selected.type === 'text' && (
              <>
                <NumberControl label="Font size" value={selectedField.size} min={0.005} max={0.2}
                  scale={100} step={0.1} decimals={1} unit="% of height"
                  onChange={(v) => onChange(selected.key, { size: v })} />
                <NumberControl label="Max width" value={selectedField.maxW} min={0.05} max={1}
                  scale={100} step={1} decimals={0} unit="% of width"
                  onChange={(v) => onChange(selected.key, { maxW: v })} />
                <label>
                  Font
                  <select value={selectedField.font}
                    onChange={(e) => onChange(selected.key, { font: e.target.value })}>
                    {FONT_OPTIONS.map((f) => <option key={f} value={f}>{f}</option>)}
                  </select>
                </label>
                <label>
                  Colour
                  <input type="color" value={selectedField.color}
                    onChange={(e) => onChange(selected.key, { color: e.target.value })} />
                </label>
                <label>
                  Alignment
                  <select value={selectedField.align}
                    onChange={(e) => onChange(selected.key, { align: e.target.value })}>
                    <option value="left">Left</option>
                    <option value="center">Center</option>
                    <option value="right">Right</option>
                  </select>
                </label>
                <label className="check">
                  <input type="checkbox" checked={selectedField.bold}
                    onChange={(e) => onChange(selected.key, { bold: e.target.checked })} />
                  &nbsp;Bold
                </label>
              </>
            )}

            {selected.type === 'image' && (
              <>
                <NumberControl label="Photo width" value={selectedField.w} min={0.04} max={0.8}
                  scale={100} step={0.5} decimals={1} unit="% of width"
                  onChange={(v) => onChange(selected.key, { w: v })} />
                <NumberControl label="Photo height" value={selectedField.h} min={0.04} max={0.8}
                  scale={100} step={0.5} decimals={1} unit="% of height"
                  onChange={(v) => onChange(selected.key, { h: v })} />
              </>
            )}
          </div>
        </div>
      )}
    </div>
  );
}

// A slider-free numeric control with − / + buttons and a typed value box.
// `value` is stored as a fraction or pixel size; `scale` converts it to the number shown
// (e.g. scale 100 shows 0.63 as 63%). `step` and the typed value use the shown units.
function NumberControl({ label, value, min, max, scale, step, decimals, unit, onChange }) {
  const shown = Number((value * scale).toFixed(decimals));
  const minShown = min * scale;
  const maxShown = max * scale;

  const [draft, setDraft] = useState(String(shown));
  const latest = useRef(shown);
  latest.current = shown;

  // Keep the typed value in step with the real value (after buttons, dragging or a commit).
  useEffect(() => {
    setDraft(String(shown));
  }, [shown]);

  function commit(display) {
    if (Number.isNaN(display)) {
      setDraft(String(latest.current));
      return;
    }
    const clampedShown = clamp(display, minShown, maxShown);
    onChange(Number((clampedShown / scale).toFixed(6)));
  }

  function bump(direction) {
    const next = Number((shown + direction * step).toFixed(decimals));
    commit(next);
  }

  return (
    <div className="num-control">
      <span className="num-label">{label}</span>
      <div className="stepper">
        <button
          type="button"
          className="step-btn"
          aria-label={`Decrease ${label}`}
          disabled={shown <= minShown + 1e-9}
          onClick={() => bump(-1)}
        >
          −
        </button>
        <input
          type="number"
          className="step-input"
          aria-label={label}
          value={draft}
          step={step}
          min={minShown}
          max={maxShown}
          onChange={(e) => setDraft(e.target.value)}
          onBlur={() => commit(parseFloat(draft))}
          onKeyDown={(e) => {
            if (e.key === 'Enter') e.currentTarget.blur();
          }}
        />
        <button
          type="button"
          className="step-btn"
          aria-label={`Increase ${label}`}
          disabled={shown >= maxShown - 1e-9}
          onClick={() => bump(1)}
        >
          +
        </button>
        <span className="unit">{unit}</span>
      </div>
    </div>
  );
}
