import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { mkdtemp, mkdir, writeFile, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import sharp from 'sharp';
import PptxGenJS from 'pptxgenjs';
import { fillDocx } from './fillDocx';

const run = promisify(execFile);

// LibreOffice command. On Windows this is often "C:\\Program Files\\LibreOffice\\program\\soffice.exe".
const SOFFICE = process.env.SOFFICE_PATH || 'soffice';
const PDFTOPPM = process.env.PDFTOPPM_PATH || 'pdftoppm';
const RASTER_DPI = 300;
const BATCH = 40;

// Output file extension for each format id the page can request.
export const EXT = {
  jpeg: 'jpeg',
  jpg: 'jpg',
  png: 'png',
  webp: 'webp',
  pdf: 'pdf',
  doc: 'docx',
  ppt: 'pptx',
};

const MIME = {
  jpeg: 'image/jpeg',
  jpg: 'image/jpeg',
  png: 'image/png',
  webp: 'image/webp',
  pdf: 'application/pdf',
  doc: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  ppt: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
};
export const mimeFor = (format) => MIME[format] || 'application/octet-stream';

function missingToolError(name, err) {
  if (err.code === 'ENOENT') {
    return new Error(`${name} was not found on this computer. Install it, or set its path in an environment variable.`);
  }
  return err;
}

async function convertWithLibreOffice(files, filter, outDir, profileDir) {
  for (let i = 0; i < files.length; i += BATCH) {
    const chunk = files.slice(i, i + BATCH);
    try {
      await run(
        SOFFICE,
        [`-env:UserInstallation=file://${profileDir}`, '--headless', '--convert-to', filter, '--outdir', outDir, ...chunk],
        { timeout: 15 * 60 * 1000 },
      );
    } catch (err) {
      throw missingToolError('LibreOffice (soffice)', err);
    }
  }
}

let pdftoppmAvailable = null;
async function hasPdftoppm() {
  if (pdftoppmAvailable === null) {
    try {
      await run(PDFTOPPM, ['-v']);
      pdftoppmAvailable = true;
    } catch {
      pdftoppmAvailable = false;
    }
  }
  return pdftoppmAvailable;
}

// Renders each PDF page 1 to a high-resolution PNG (pdftoppm), or with LibreOffice if pdftoppm is missing.
async function rasterize(pdfPaths, pngDir, profileDir) {
  if (await hasPdftoppm()) {
    for (const pdf of pdfPaths) {
      const name = pdf.split(/[\\/]/).pop().replace(/\.pdf$/i, '');
      await run(PDFTOPPM, ['-r', String(RASTER_DPI), '-png', '-singlefile', pdf, join(pngDir, name)]);
    }
  } else {
    await convertWithLibreOffice(pdfPaths, 'png', pngDir, profileDir);
  }
}

async function singleSlidePptx(pngBuffer) {
  const meta = await sharp(pngBuffer).metadata();
  const widthIn = 10;
  const heightIn = (widthIn * meta.height) / meta.width;
  const pptx = new PptxGenJS();
  pptx.defineLayout({ name: 'CERTIFICATE', width: widthIn, height: heightIn });
  pptx.layout = 'CERTIFICATE';
  pptx.addSlide().addImage({
    data: `data:image/png;base64,${pngBuffer.toString('base64')}`,
    x: 0, y: 0, w: widthIn, h: heightIn,
  });
  return pptx.write({ outputType: 'nodebuffer' });
}

// Creates every requested file for every row.
// rows: [{ fileBase, values, photo: Buffer|null }]
// formats: ['png', 'pdf', 'doc', ...]
// Returns [{ fileBase, files: { [format]: Buffer } }]
export async function generateFromDocx({ templateBuf, rows, formats }) {
  const tmp = await mkdtemp(join(tmpdir(), 'certificates-'));
  const profileDir = join(tmp, 'lo-profile');
  const docxDir = join(tmp, 'docx');
  const pdfDir = join(tmp, 'pdf');
  const pngDir = join(tmp, 'png');
  try {
    await Promise.all([mkdir(docxDir), mkdir(pdfDir), mkdir(pngDir)]);

    // 1. Fill the Word template for every row.
    const docxPaths = [];
    for (let i = 0; i < rows.length; i++) {
      const filled = await fillDocx(templateBuf, rows[i].values, rows[i].photo);
      const path = join(docxDir, `row${i}.docx`);
      await writeFile(path, filled);
      docxPaths.push(path);
    }

    const needsPdf = formats.some((f) => f !== 'doc');
    const needsPng = formats.some((f) => ['png', 'jpeg', 'jpg', 'webp', 'ppt'].includes(f));

    // 2. Word -> PDF (one LibreOffice run for all rows).
    let pdfPaths = [];
    if (needsPdf) {
      await convertWithLibreOffice(docxPaths, 'pdf', pdfDir, profileDir);
      pdfPaths = docxPaths.map((p) => join(pdfDir, p.split(/[\\/]/).pop().replace(/\.docx$/, '.pdf')));
    }

    // 3. PDF -> PNG (high resolution), used for PNG, JPEG, WebP and PowerPoint.
    if (needsPng) await rasterize(pdfPaths, pngDir, profileDir);

    // 4. Build each requested format for each row.
    const results = [];
    for (let i = 0; i < rows.length; i++) {
      const files = {};
      const pngPath = join(pngDir, `row${i}.png`);
      for (const format of formats) {
        if (format === 'doc') files.doc = await readFile(docxPaths[i]);
        else if (format === 'pdf') files.pdf = await readFile(pdfPaths[i]);
        else if (format === 'png') files.png = await readFile(pngPath);
        else if (format === 'jpeg' || format === 'jpg') files[format] = await sharp(pngPath).jpeg({ quality: 92 }).toBuffer();
        else if (format === 'webp') files.webp = await sharp(pngPath).webp({ quality: 92 }).toBuffer();
        else if (format === 'ppt') files.ppt = await singleSlidePptx(await readFile(pngPath));
      }
      results.push({ fileBase: rows[i].fileBase, files });
    }
    return results;
  } finally {
    await rm(tmp, { recursive: true, force: true });
  }
}
