'use client';

import { useEffect, useMemo, useRef, useState } from 'react';
import JSZip from 'jszip';
import FieldEditor from './FieldEditor';
import { FIELD_DEFS, defaultLayout, fieldForTag, matchColumns } from '../lib/fields';
import { parseSpreadsheet } from '../lib/excel';
import { loadImage } from '../lib/imaging';
import { renderCertificate } from '../lib/render';
import { FORMATS, encodeFormat } from '../lib/exporters';
import { saveBlob, safeFileName } from '../lib/download';
import { pdfFirstPageToPng } from '../lib/pdfTemplate';
import { isDocxFile, readDocxPlaceholders } from '../lib/docxTemplate';

const IMAGE_TYPES = ['image/png', 'image/jpeg', 'image/webp'];

const yieldToBrowser = () => new Promise((resolve) => setTimeout(resolve, 0));

// Header with the logo beside the title. The logo file must be saved as public/logo.png
const headerStyles = {
  wrap: {
    display: 'flex',
    alignItems: 'center',
    flexWrap: 'wrap',
    gap: '16px',
    padding: '8px 0 20px',
  },
  logo: {
    width: '80px',
    height: '80px',
    objectFit: 'contain',
    flexShrink: 0,
  },
  text: {
    borderLeft: '4px solid #e03131',
    paddingLeft: '16px',
    minWidth: 0,
    flex: '1 1 260px',
  },
  title: {
    margin: 0,
    fontSize: '1.6rem',
    lineHeight: 1.15,
    fontWeight: 800,
    color: '#ffffff',
  },
  subtitle: {
    margin: '6px 0 0',
    fontSize: '0.9rem',
    color: '#a8a8a8',
  },
};

function SiteHeader() {
  return (
    <header style={headerStyles.wrap}>
      <img
        src="/logo.png"
        alt="South Coast Railway Bharat Scouts and Guides, Vijayawada District"
        width={80}
        height={80}
        style={headerStyles.logo}
      />
      <div style={headerStyles.text}>
        // <h1 style={headerStyles.title}>SOUTH COAST RAILWAY / BZA / CERTIFICATE GENERATOR HUB</h1>
        <p style={headerStyles.subtitle}>
          1. Upload your Excel sheet &nbsp;→&nbsp; 2. Upload the template &nbsp;→&nbsp; 3. Place the
          fields &nbsp;→&nbsp; 4. Download everything as a ZIP
        </p>
      </div>
    </header>
  );
}

export default function CertificateStudio() {
  const [excel, setExcel] = useState(null); // { fileName, sheetName, headers, rows, photos }
  const [excelError, setExcelError] = useState('');
  const excelUrlsRef = useRef([]);

  // Image/PDF template: { kind:'image', url, name, width, height, orientation }
  // Word template:      { kind:'docx', file, name, placeholders }
  const [template, setTemplate] = useState(null);
  const [templateError, setTemplateError] = useState('');
  const [templateBusy, setTemplateBusy] = useState(false);
  const templateImgRef = useRef(null);
  const templateUrlRef = useRef(null);

  // Field layout with undo/redo history.
  const [hist, setHist] = useState(() => ({
    past: [],
    present: defaultLayout('landscape'),
    future: [],
    lastKey: null,
    lastTime: 0,
  }));
  const layout = hist.present;
  const canUndo = hist.past.length > 0;
  const canRedo = hist.future.length > 0;

  // Records a layout change so it can be undone. Repeated changes to the same field within
  // a moment (dragging, or pressing + several times) are merged into one undo step.
  function applyLayout(change, key = null) {
    const now = Date.now();
    setHist((h) => {
      const next = change(h.present);
      const merge = key !== null && h.lastKey === key && now - h.lastTime < 800;
      return {
        past: merge ? h.past : [...h.past, h.present].slice(-100),
        present: next,
        future: [],
        lastKey: key,
        lastTime: now,
      };
    });
  }

  function undo() {
    setHist((h) =>
      h.past.length
        ? {
            ...h,
            past: h.past.slice(0, -1),
            present: h.past[h.past.length - 1],
            future: [h.present, ...h.future],
            lastKey: null,
          }
        : h,
    );
  }

  function redo() {
    setHist((h) =>
      h.future.length
        ? {
            ...h,
            past: [...h.past, h.present],
            present: h.future[0],
            future: h.future.slice(1),
            lastKey: null,
          }
        : h,
    );
  }
  const [selectedKey, setSelectedKey] = useState(null);

  const [formats, setFormats] = useState(() => new Set(['png', 'pdf']));
  const [job, setJob] = useState({ running: false, done: 0, total: 0, phase: '' });
  const [zipPercent, setZipPercent] = useState(0);
  const [errors, setErrors] = useState([]);
  const [finished, setFinished] = useState(null); // { count, zipName }
  const [notice, setNotice] = useState('');
  const cancelRef = useRef(false);
  const abortRef = useRef(null);

  // Stops a running generation. Browser rendering stops at the next row; a server request is aborted.
  function cancelGeneration() {
    cancelRef.current = true;
    abortRef.current?.abort();
  }

  const columnMap = useMemo(() => (excel ? matchColumns(excel.headers) : {}), [excel]);

  const activeRows = useMemo(() => {
    if (!excel) return [];
    return excel.rows
      .map((row, index) => ({ row, index }))
      .filter(({ row }) => Object.values(row).some((v) => String(v).trim() !== ''));
  }, [excel]);

  const isWord = template?.kind === 'docx';

  // For a Word template: each placeholder with the sheet column it is filled from.
  const wordFields = useMemo(() => {
    if (!isWord || !excel) return [];
    return template.placeholders.map((tag) => {
      const def = fieldForTag(tag);
      return { tag, def, column: def ? columnMap[def.key] || null : null };
    });
  }, [isWord, template, excel, columnMap]);

  const photoCount = excel ? excel.photos.filter(Boolean).length : 0;
  const selectedFormats = FORMATS.filter((f) => formats.has(f.id));
  const hasTextColumns = FIELD_DEFS.some((d) => d.type === 'text' && columnMap[d.key]);
  const hasWordFields = wordFields.some((m) => m.column);
  const canGenerate = Boolean(
    excel && template && activeRows.length && selectedFormats.length && !job.running &&
    (isWord ? hasWordFields : hasTextColumns),
  );

  // Ctrl+Z / Ctrl+Y (or Ctrl+Shift+Z) for undo and redo. Text boxes keep the browser's own undo.
  useEffect(() => {
    function onKey(e) {
      const tag = (e.target?.tagName || '').toUpperCase();
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;
      if (!(e.ctrlKey || e.metaKey)) return;
      const k = e.key.toLowerCase();
      if (k === 'z' && !e.shiftKey) {
        e.preventDefault();
        undo();
      } else if (k === 'y' || (k === 'z' && e.shiftKey)) {
        e.preventDefault();
        redo();
      }
    }
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, []);

  // Free object URLs when the component unmounts.
  useEffect(() => {
    return () => {
      excelUrlsRef.current.forEach((url) => URL.revokeObjectURL(url));
      if (templateUrlRef.current) URL.revokeObjectURL(templateUrlRef.current);
    };
  }, []);

  async function handleExcel(file) {
    setExcelError('');
    try {
      const parsed = await parseSpreadsheet(file);
      if (!parsed.rows.length) throw new Error('The first sheet has no data rows.');
      excelUrlsRef.current.forEach((url) => URL.revokeObjectURL(url));
      excelUrlsRef.current = parsed.photoUrls;
      setExcel({ fileName: file.name, ...parsed });
      setErrors([]);
      setFinished(null);
    } catch (err) {
      setExcel(null);
      setExcelError(err.message || 'Could not read this file.');
    }
  }

  async function handleTemplate(file) {
    setTemplateError('');
    setFinished(null);

    if (isDocxFile(file)) {
      setTemplateBusy(true);
      try {
        const placeholders = await readDocxPlaceholders(file);
        if (!placeholders.length) {
          throw new Error('No {{placeholders}} were found in this Word file.');
        }
        setTemplate({ kind: 'docx', file, name: file.name, placeholders });
      } catch (err) {
        setTemplateError(err.message || 'Could not read this Word file.');
      } finally {
        setTemplateBusy(false);
      }
      return;
    }

    const isPdf = file.type === 'application/pdf' || /\.pdf$/i.test(file.name);
    if (!isPdf && !IMAGE_TYPES.includes(file.type)) {
      setTemplateError('Please upload a Word (.docx), PDF, PNG, JPG or WebP template.');
      return;
    }

    setTemplateBusy(true);
    let imageFile = file;
    if (isPdf) {
      try {
        // Only the first page of a PDF is used as the template.
        imageFile = await pdfFirstPageToPng(file);
      } catch (err) {
        setTemplateBusy(false);
        setTemplateError(`Could not read this PDF: ${err.message}`);
        return;
      }
    }

    const url = URL.createObjectURL(imageFile);
    try {
      const img = await loadImage(url);
      if (templateUrlRef.current) URL.revokeObjectURL(templateUrlRef.current);
      templateUrlRef.current = url;
      templateImgRef.current = img;

      const orientation = img.naturalWidth >= img.naturalHeight ? 'landscape' : 'portrait';
      setTemplate({ kind: 'image', url, name: file.name, width: img.naturalWidth, height: img.naturalHeight, orientation });
      // Each new template gets the best layout for its orientation, and starts a fresh undo history.
      setHist({ past: [], present: defaultLayout(orientation), future: [], lastKey: null, lastTime: 0 });
      setSelectedKey(null);
    } catch (err) {
      URL.revokeObjectURL(url);
      setTemplateError(err.message);
    } finally {
      setTemplateBusy(false);
    }
  }

  function updateField(key, patch) {
    applyLayout((prev) => ({ ...prev, [key]: { ...prev[key], ...patch } }), key);
  }

  function toggleFormat(id) {
    setFormats((prev) => {
      const next = new Set(prev);
      next.has(id) ? next.delete(id) : next.add(id);
      return next;
    });
  }

  // Builds unique file names like "C-001_Ravi" for each certificate.
  function makeBaseName(row, index, used) {
    const certNo = safeFileName(row[columnMap.certificateNo]);
    const name = safeFileName(row[columnMap.name]);
    const base = [certNo, name].filter(Boolean).join('_') || `certificate_${index + 1}`;
    let candidate = base;
    let n = 2;
    while (used.has(candidate.toLowerCase())) candidate = `${base}_${n++}`;
    used.add(candidate.toLowerCase());
    return candidate;
  }

  // ----- Image / PDF templates: drawn in the browser -----

  async function renderRow(index) {
    const row = excel.rows[index];
    return renderCertificate({
      templateImg: templateImgRef.current,
      layout,
      columnMap,
      row,
      photoUrl: excel.photos[index],
    });
  }

  // ----- Word templates: filled and converted on the server -----

  async function requestWordCertificates(selection, formatIds, single, signal) {
    const form = new FormData();
    form.append('template', template.file, template.name);
    form.append('formats', JSON.stringify(formatIds));
    if (single) form.append('single', '1');

    const used = new Set();
    const rowsPayload = [];
    for (let i = 0; i < selection.length; i++) {
      const { row, index } = selection[i];
      const values = {};
      for (const m of wordFields) {
        if (m.column && m.def.type === 'text') values[m.tag] = String(row[m.column] ?? '').trim();
      }
      let hasPhoto = false;
      const photoUrl = excel.photos[index];
      if (photoUrl && wordFields.some((m) => m.def?.type === 'image')) {
        form.append(`photo${i}`, await (await fetch(photoUrl)).blob(), `photo${i}`);
        hasPhoto = true;
      }
      rowsPayload.push({ fileBase: makeBaseName(row, index, used), values, hasPhoto });
    }
    form.append('rows', JSON.stringify(rowsPayload));

    const res = await fetch('/api/generate', { method: 'POST', body: form, signal });
    if (!res.ok) {
      let message = 'The server could not create the files.';
      try {
        message = (await res.json()).error || message;
      } catch {
        /* keep default message */
      }
      throw new Error(message);
    }
    return res.blob();
  }

  // ----- Generate ZIP -----

  async function generateZip() {
    setErrors([]);
    setFinished(null);
    setNotice('');
    setZipPercent(0);
    cancelRef.current = false;

    if (isWord) {
      const controller = new AbortController();
      abortRef.current = controller;
      setJob({ running: true, done: 0, total: activeRows.length, phase: 'Creating files on the server' });
      try {
        const blob = await requestWordCertificates(activeRows, selectedFormats.map((f) => f.id), false, controller.signal);
        const zipName = `certificates_${new Date().toISOString().slice(0, 10)}.zip`;
        saveBlob(blob, zipName);
        setFinished({ count: activeRows.length, zipName });
      } catch (err) {
        if (err.name === 'AbortError') setNotice('Cancelled. No file was downloaded.');
        else setErrors([err.message]);
      } finally {
        abortRef.current = null;
        setJob({ running: false, done: 0, total: 0, phase: '' });
      }
      return;
    }

    const zip = new JSZip();
    const folder = zip.folder('certificates');
    const used = new Set();
    const problems = [];
    let produced = 0;

    setJob({ running: true, done: 0, total: activeRows.length, phase: 'Rendering certificates' });

    for (let i = 0; i < activeRows.length; i++) {
      if (cancelRef.current) break;
      const { row, index } = activeRows[i];
      try {
        const canvas = await renderRow(index);
        const base = makeBaseName(row, index, used);
        for (const format of selectedFormats) {
          folder.file(`${base}.${format.ext}`, await encodeFormat(canvas, format));
        }
        produced++;
      } catch (err) {
        problems.push(`Row ${index + 2}: ${err.message}`);
      }
      setJob((j) => ({ ...j, done: i + 1 }));
      await yieldToBrowser();
    }

    if (cancelRef.current) {
      setJob({ running: false, done: 0, total: 0, phase: '' });
      setNotice('Cancelled. No file was downloaded.');
      return;
    }

    setJob((j) => ({ ...j, phase: 'Packing ZIP' }));
    const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' }, (meta) =>
      setZipPercent(Math.round(meta.percent)),
    );

    const zipName = `certificates_${new Date().toISOString().slice(0, 10)}.zip`;
    saveBlob(blob, zipName);
    setErrors(problems);
    setFinished({ count: produced, zipName });
    setJob({ running: false, done: activeRows.length, total: activeRows.length, phase: '' });
  }

  async function downloadSingle(index, format) {
    const row = excel.rows[index];
    const base = makeBaseName(row, index, new Set());
    if (isWord) {
      try {
        const blob = await requestWordCertificates([{ row, index }], [format.id], true);
        saveBlob(blob, `${base}.${format.ext}`);
      } catch (err) {
        setErrors([err.message]);
      }
      return;
    }
    const canvas = await renderRow(index);
    saveBlob(await encodeFormat(canvas, format), `${base}.${format.ext}`);
  }

  const progressPercent = job.total ? Math.round((job.done / job.total) * 100) : 0;
  const firstActive = activeRows[0];
  const samplePhoto = firstActive ? excel.photos[firstActive.index] : null;
  const previewColumns = FIELD_DEFS.filter((d) => d.type === 'text' && columnMap[d.key]).slice(0, 2);

  return (
    <>
      {/* Header: logo beside the title */}
      <SiteHeader />

      {/* Step 1: Excel (with photos) */}
      <section className="card">
        <h2><span className="step-badge">1</span>Upload the Excel sheet</h2>
        <p className="hint">
          The first row must be the column headers. Put each student&apos;s photo inside the sheet
          (in the Photo column). Photos are read from the file and matched to their row.
        </p>

        <label className="dropzone">
          <input type="file" accept=".xlsx,.xls,.csv" onChange={(e) => e.target.files[0] && handleExcel(e.target.files[0])} />
          <strong>{excel ? 'Replace Excel sheet' : 'Click to choose an Excel file'}</strong>
          <small>.xlsx, .xls or .csv</small>
        </label>

        {excelError && <p className="error-text">{excelError}</p>}

        {excel && (
          <>
            <p className="file-info">
              {excel.fileName} · sheet “{excel.sheetName}” · {activeRows.length} data rows · {photoCount} photo(s) found in the sheet
            </p>

            <div className="chips">
              {FIELD_DEFS.map((def) => {
                const found = Boolean(columnMap[def.key]);
                const cls = found ? 'ok' : 'missing';
                let text = found ? columnMap[def.key] : 'not found';
                if (def.type === 'image') {
                  if (!found) text = 'no photo column';
                  else if (photoCount === 0) text = `${columnMap[def.key]} (no photos detected)`;
                  else text = `${columnMap[def.key]} (${photoCount} photos)`;
                }
                return (
                  <span key={def.key} className={`chip ${def.type === 'image' && found && photoCount === 0 ? 'optional' : cls}`}>
                    {def.placeholder} → {text}
                  </span>
                );
              })}
            </div>

            <div className="table-wrap">
              <table className="preview">
                <thead>
                  <tr>{excel.headers.map((h) => <th key={h}>{h}</th>)}</tr>
                </thead>
                <tbody>
                  {excel.rows.slice(0, 5).map((row, i) => (
                    <tr key={i}>
                      {excel.headers.map((h) => (
                        <td key={h}>{excel.photos[i] && columnMap.photo === h ? '📷 photo' : String(row[h] ?? '')}</td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </>
        )}
      </section>

      {/* Step 2: Template */}
      <section className="card">
        <h2><span className="step-badge">2</span>Upload the certificate template</h2>
        <p className="hint">
          Upload the template each time: a Word (.docx) file with {'{{placeholders}}'} in it, or a PDF, PNG, JPG or WebP.
          For a PDF, only the first page is used.
        </p>

        <label className="dropzone">
          <input
            type="file"
            accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document,image/png,image/jpeg,image/webp,application/pdf,.pdf"
            onChange={(e) => e.target.files[0] && handleTemplate(e.target.files[0])}
          />
          <strong>
            {templateBusy ? 'Reading template…' : template ? 'Replace template' : 'Click to choose a template'}
          </strong>
          <small>Word (.docx) · PDF · PNG · JPG · JPEG · WebP</small>
        </label>

        {templateError && <p className="error-text">{templateError}</p>}

        {template?.kind === 'image' && (
          <p className="file-info">
            {template.name} · {template.width} × {template.height}px ·{' '}
            <strong>{template.orientation === 'landscape' ? 'Landscape' : 'Portrait'}</strong>
          </p>
        )}

        {isWord && (
          <>
            <p className="file-info">
              {template.name} · Word template · {template.placeholders.length} placeholder(s)
            </p>
            <div className="chips">
              {wordFields.map((m) => {
                const cls = m.column ? 'ok' : m.def ? 'optional' : 'missing';
                const text = m.column
                  ? `→ ${m.column}`
                  : m.def
                    ? 'no matching sheet column'
                    : 'not a known field';
                return (
                  <span key={m.tag} className={`chip ${cls}`}>{`{{${m.tag}}}`} {text}</span>
                );
              })}
            </div>
            <p className="hint">
              Word templates keep their own design, so fields are placed in Word itself. Photos are inserted
              at the Photo placeholder at 3.5 cm wide. Creating these files needs LibreOffice installed on the
              computer running this app.
            </p>
          </>
        )}
      </section>

      {/* Step 3: Field placement (image/PDF templates only) */}
      {!isWord && (
        <section className="card">
          <h2><span className="step-badge">3</span>Check the field placement</h2>
          <p className="hint">
            The layout is pre-set for the template&apos;s orientation. Click a field to fine-tune its size, font,
            colour or position, or drag it to move it.
          </p>

          {template && excel ? (
            <FieldEditor
              templateUrl={template.url}
              templateSize={{ w: template.width, h: template.height }}
              layout={layout}
              columnMap={columnMap}
              sampleRow={firstActive?.row}
              samplePhoto={samplePhoto}
              selectedKey={selectedKey}
              onSelect={setSelectedKey}
              onChange={updateField}
            />
          ) : (
            <p className="hint">Upload the Excel sheet and the template to see the layout.</p>
          )}

          {template && excel && (
            <div className="actions">
              <button className="btn" onClick={undo} disabled={!canUndo} title="Undo (Ctrl+Z)">
                ↶ Undo
              </button>
              <button className="btn" onClick={redo} disabled={!canRedo} title="Redo (Ctrl+Y)">
                ↷ Redo
              </button>
              <button className="btn" onClick={() => applyLayout(() => defaultLayout(template.orientation))}>
                Reset to best layout
              </button>
            </div>
          )}
        </section>
      )}

      {/* Step 4: Formats + generate */}
      <section className="card">
        <h2><span className="step-badge">4</span>Choose formats and generate</h2>
        <p className="hint">Every selected format is created for every row and packed into one ZIP.</p>

        <div className="formats">
          {FORMATS.map((f) => (
            <label key={f.id} className={`format-option ${formats.has(f.id) ? 'on' : ''}`}>
              <input type="checkbox" checked={formats.has(f.id)} onChange={() => toggleFormat(f.id)} />
              {f.label}
            </label>
          ))}
        </div>

        <div className="actions">
          <button className="btn btn-primary" disabled={!canGenerate} onClick={generateZip}>
            {job.running ? 'Generating…' : `Generate & download ZIP (${activeRows.length} certificates)`}
          </button>
          {!excel || !template ? <span className="status">Upload the sheet and template to continue.</span> : null}
          {excel && template && !isWord && !hasTextColumns && (
            <span className="error-text">None of the text fields were found in the sheet.</span>
          )}
          {excel && isWord && !hasWordFields && (
            <span className="error-text">None of the Word placeholders match a column in the sheet.</span>
          )}
        </div>

        {job.running && (
          <>
            <div className="progress"><div style={{ width: isWord ? '100%' : `${progressPercent}%` }} /></div>
            <p className="status">
              {job.phase}
              {isWord ? '…' : `… ${job.done} / ${job.total} (${progressPercent}%)`}
              {job.phase === 'Packing ZIP' ? ` · ${zipPercent}%` : ''}
            </p>
            <button type="button" className="btn btn-cancel" onClick={cancelGeneration}>
              Cancel
            </button>
          </>
        )}

        {notice && <p className="status">{notice}</p>}
        {finished && (
          <p className="status" style={{ color: 'var(--ok)' }}>
            Done: {finished.count} certificate(s) packed into {finished.zipName}.
          </p>
        )}
        {errors.length > 0 && (
          <div className="error-text">
            {errors.map((msg) => <div key={msg}>{msg}</div>)}
          </div>
        )}
      </section>

      {/* Individual downloads */}
      {excel && template && selectedFormats.length > 0 && (
        <section className="card">
          <h2>Download individual files</h2>
          <p className="hint">Download a single certificate in any of the selected formats.</p>
          <div className="table-wrap">
            <table className="preview result-table">
              <thead>
                <tr>
                  <th>#</th>
                  {previewColumns.map((d) => <th key={d.key}>{d.label}</th>)}
                  <th>Files</th>
                </tr>
              </thead>
              <tbody>
                {activeRows.map(({ row, index }, i) => (
                  <tr key={index}>
                    <td>{i + 1}</td>
                    {previewColumns.map((d) => <td key={d.key}>{String(row[columnMap[d.key]] ?? '')}</td>)}
                    <td>
                      {selectedFormats.map((f) => (
                        <button key={f.id} className="btn btn-small" onClick={() => downloadSingle(index, f)}>
                          {f.label}
                        </button>
                      ))}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
      )}
    </>
  );
}
