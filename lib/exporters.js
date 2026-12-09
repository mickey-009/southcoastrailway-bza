import { PDFDocument } from 'pdf-lib';
import { Document, Packer, Paragraph, ImageRun } from 'docx';
import PptxGenJS from 'pptxgenjs';

export const FORMATS = [
  { id: 'jpeg', label: 'JPEG', ext: 'jpeg', kind: 'canvas', mime: 'image/jpeg' },
  { id: 'jpg', label: 'JPG', ext: 'jpg', kind: 'canvas', mime: 'image/jpeg' },
  { id: 'png', label: 'PNG', ext: 'png', kind: 'canvas', mime: 'image/png' },
  { id: 'webp', label: 'WebP', ext: 'webp', kind: 'canvas', mime: 'image/webp' },
  { id: 'pdf', label: 'PDF', ext: 'pdf', kind: 'pdf' },
  { id: 'doc', label: 'DOC (Word)', ext: 'docx', kind: 'docx' },
  { id: 'ppt', label: 'PPT (PowerPoint)', ext: 'pptx', kind: 'pptx' },
];

function canvasToBlob(canvas, mime, quality = 0.95) {
  return new Promise((resolve, reject) => {
    canvas.toBlob(
      (blob) => {
        if (!blob) return reject(new Error(`Could not encode ${mime}`));
        // Some browsers (e.g. older Safari) silently fall back to PNG for WebP.
        if (blob.type !== mime) return reject(new Error(`Browser cannot export ${mime}`));
        resolve(blob);
      },
      mime,
      quality,
    );
  });
}

function dataUrlToBytes(dataUrl) {
  const binary = atob(dataUrl.split(',')[1]);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

// 1 px at 96 dpi = 0.75 pt (PDF) and 15 twips (Word).
async function toPdf(canvas) {
  const pdf = await PDFDocument.create();
  const png = await pdf.embedPng(dataUrlToBytes(canvas.toDataURL('image/png')));
  const pageWidth = canvas.width * 0.75;
  const pageHeight = canvas.height * 0.75;
  const page = pdf.addPage([pageWidth, pageHeight]);
  page.drawImage(png, { x: 0, y: 0, width: pageWidth, height: pageHeight });
  return new Blob([await pdf.save()], { type: 'application/pdf' });
}

async function toDocx(canvas) {
  const TWIPS_PER_PX = 15;
  const doc = new Document({
    sections: [
      {
        properties: {
          // Page is exactly the template size, so orientation (portrait/landscape) follows the template.
          page: {
            size: { width: canvas.width * TWIPS_PER_PX, height: canvas.height * TWIPS_PER_PX },
            margin: { top: 0, bottom: 0, left: 0, right: 0 },
          },
        },
        children: [
          new Paragraph({
            spacing: { before: 0, after: 0, line: 20, lineRule: 'exact' },
            children: [
              new ImageRun({
                type: 'png',
                data: dataUrlToBytes(canvas.toDataURL('image/png')),
                transformation: { width: canvas.width, height: canvas.height },
                floating: {
                  horizontalPosition: { relative: 'page', offset: 0 },
                  verticalPosition: { relative: 'page', offset: 0 },
                  behindDocument: true,
                  allowOverlap: true,
                  wrap: { type: 'none' },
                },
              }),
            ],
          }),
        ],
      },
    ],
  });
  return Packer.toBlob(doc);
}

async function toPptx(canvas) {
  const pptx = new PptxGenJS();
  let widthIn = canvas.width / 96;
  let heightIn = canvas.height / 96;
  // PowerPoint slides can be at most 56 inches; keep the aspect ratio if needed.
  const scale = Math.min(1, 50 / Math.max(widthIn, heightIn));
  widthIn *= scale;
  heightIn *= scale;

  pptx.defineLayout({ name: 'CERTIFICATE', width: widthIn, height: heightIn });
  pptx.layout = 'CERTIFICATE';
  const slide = pptx.addSlide();
  slide.addImage({ data: canvas.toDataURL('image/png'), x: 0, y: 0, w: widthIn, h: heightIn });
  return pptx.write({ outputType: 'blob' });
}

// Turns one rendered certificate into a file of the given format.
export async function encodeFormat(canvas, format) {
  switch (format.kind) {
    case 'canvas':
      return canvasToBlob(canvas, format.mime);
    case 'pdf':
      return toPdf(canvas);
    case 'docx':
      return toDocx(canvas);
    case 'pptx':
      return toPptx(canvas);
    default:
      throw new Error(`Unknown format: ${format.id}`);
  }
}
