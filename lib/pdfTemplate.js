// Turns the first page of an uploaded PDF template into a PNG, so the rest of the
// app can treat a PDF exactly like an image template (same orientation and layout logic).

// Long side of the rendered template, in pixels. Large enough to print sharply.
const TARGET_LONG_SIDE = 2400;

export async function pdfFirstPageToPng(file) {
  // Loaded only in the browser, when a PDF is actually uploaded.
  const pdfjs = await import('pdfjs-dist');
  // The worker is served from /public (copied there by scripts/copy-pdf-worker.mjs).
  pdfjs.GlobalWorkerOptions.workerSrc = '/pdf.worker.min.mjs';

  const data = new Uint8Array(await file.arrayBuffer());
  const pdf = await pdfjs.getDocument({ data }).promise;

  try {
    const page = await pdf.getPage(1);
    const base = page.getViewport({ scale: 1 });
    const scale = TARGET_LONG_SIDE / Math.max(base.width, base.height);
    const viewport = page.getViewport({ scale });

    const canvas = document.createElement('canvas');
    canvas.width = Math.round(viewport.width);
    canvas.height = Math.round(viewport.height);

    const ctx = canvas.getContext('2d');
    // White behind the page, so transparent PDF areas don't become black in exports.
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport }).promise;

    const blob = await new Promise((resolve, reject) =>
      canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('Could not convert the PDF page.'))), 'image/png'),
    );
    return blob;
  } finally {
    await pdf.destroy();
  }
}
