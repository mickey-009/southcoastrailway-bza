import { FIELD_DEFS } from './fields';
import { loadImage, drawCover } from './imaging';

function drawText(ctx, text, field, width, height) {
  const maxPx = field.size * height;
  let px = maxPx;
  const fontFor = (size) => `${field.bold ? 'bold ' : ''}${size}px "${field.font}"`;

  ctx.font = fontFor(px);
  if (field.maxW) {
    const maxWidth = field.maxW * width;
    // Shrink long values so they fit inside the allowed width (min 40% of size).
    while (px > maxPx * 0.4 && ctx.measureText(text).width > maxWidth) {
      px -= 1;
      ctx.font = fontFor(px);
    }
  }

  ctx.fillStyle = field.color;
  ctx.textAlign = field.align;
  ctx.textBaseline = 'middle';
  ctx.fillText(text, field.x * width, field.y * height);
}

// Renders one row of the sheet on top of the template and returns a canvas.
// photoUrl is the row's photo (an object URL from the Excel file, or an http(s) URL), or null.
export async function renderCertificate({ templateImg, layout, columnMap, row, photoUrl }) {
  const width = templateImg.naturalWidth;
  const height = templateImg.naturalHeight;

  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext('2d');
  ctx.drawImage(templateImg, 0, 0, width, height);

  for (const def of FIELD_DEFS) {
    const field = layout[def.key];
    const column = columnMap[def.key];
    if (!field || !column) continue; // field not in the sheet -> not drawn

    if (def.type === 'image') {
      if (!photoUrl) continue;
      const img = await loadImage(photoUrl).catch(() => null);
      if (!img) continue;
      const w = field.w * width;
      const h = field.h * height;
      drawCover(ctx, img, field.x * width - w / 2, field.y * height - h / 2, w, h);
    } else {
      const text = String(row[column] ?? '').trim();
      if (!text) continue;
      drawText(ctx, text, field, width, height);
    }
  }

  return canvas;
}
