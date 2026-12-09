import JSZip from 'jszip';
import { generateFromDocx, EXT, mimeFor } from '../../../lib/server/generateDocx';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

const ALLOWED = Object.keys(EXT);

function jsonError(message, status = 400) {
  return Response.json({ error: message }, { status });
}

// Request (multipart/form-data):
//   template  – the .docx file
//   formats   – JSON array, e.g. ["png","pdf","doc"]
//   rows      – JSON array: [{ fileBase, values: { "Name": "Ravi", ... }, hasPhoto: true }]
//   photo0.. – one image file per row whose hasPhoto is true
//   single    – "1" to return one file instead of a ZIP (used for individual downloads)
export async function POST(request) {
  let form;
  try {
    form = await request.formData();
  } catch {
    return jsonError('The request could not be read.');
  }

  const template = form.get('template');
  if (!template || typeof template === 'string') return jsonError('No Word template was received.');

  let formats;
  let rowsInput;
  try {
    formats = JSON.parse(String(form.get('formats') || '[]'));
    rowsInput = JSON.parse(String(form.get('rows') || '[]'));
  } catch {
    return jsonError('The certificate data is not valid.');
  }

  formats = formats.filter((f) => ALLOWED.includes(f));
  if (!formats.length) return jsonError('Choose at least one format.');
  if (!rowsInput.length) return jsonError('There are no rows to generate.');

  const rows = [];
  for (let i = 0; i < rowsInput.length; i++) {
    const row = rowsInput[i];
    let photo = null;
    if (row.hasPhoto) {
      const file = form.get(`photo${i}`);
      if (file && typeof file !== 'string') photo = Buffer.from(await file.arrayBuffer());
    }
    rows.push({ fileBase: String(row.fileBase || `certificate_${i + 1}`), values: row.values || {}, photo });
  }

  const templateBuf = Buffer.from(await template.arrayBuffer());
  const single = form.get('single') === '1';

  let results;
  try {
    results = await generateFromDocx({ templateBuf, rows, formats });
  } catch (err) {
    return jsonError(err.message || 'Generation failed.', 500);
  }

  if (single) {
    const format = formats[0];
    const file = results[0].files[format];
    const name = `${results[0].fileBase}.${EXT[format]}`;
    return new Response(file, {
      headers: {
        'Content-Type': mimeFor(format),
        'Content-Disposition': `attachment; filename*=UTF-8''${encodeURIComponent(name)}`,
      },
    });
  }

  const zip = new JSZip();
  const folder = zip.folder('certificates');
  for (const result of results) {
    for (const [format, buffer] of Object.entries(result.files)) {
      folder.file(`${result.fileBase}.${EXT[format]}`, buffer);
    }
  }
  const zipBuf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  const zipName = `certificates_${new Date().toISOString().slice(0, 10)}.zip`;

  return new Response(zipBuf, {
    headers: {
      'Content-Type': 'application/zip',
      'Content-Disposition': `attachment; filename="${zipName}"`,
    },
  });
}
