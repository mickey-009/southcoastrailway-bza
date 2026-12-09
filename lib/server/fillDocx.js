import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';
import ImageModule from 'docxtemplater-image-module-free';
import sharp from 'sharp';

// Photo width in the Word file: 3.5 cm at 96 dpi. Height keeps the photo's proportions.
const PHOTO_WIDTH_PX = 132;
const PHOTO_TAGS = ['photo', 'image', 'picture', 'photograph', 'photourl'];
// Used when a row has no photo: a transparent square, so the photo space stays blank.
const BLANK_PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=',
  'base64',
);

// Tag names are compared ignoring case and extra spaces: "certificate  No" == "Certificate No".
export const normalizeTag = (s) => String(s ?? '').replace(/\s+/g, ' ').trim().toLowerCase();
const isPhotoTag = (tag) => PHOTO_TAGS.includes(normalizeTag(tag).replace(/[^a-z]/g, ''));

// Lists the {{tags}} that appear in the template, as they are written in it.
export function templateTags(templateBuf) {
  const xml = new PizZip(templateBuf).file('word/document.xml')?.asText() || '';
  const text = xml.replace(/<\/w:p>/g, '\n').replace(/<[^>]+>/g, '');
  const tags = [];
  for (const m of text.matchAll(/\{\{\s*([^{}]+?)\s*\}\}/g)) {
    if (!tags.includes(m[1].trim())) tags.push(m[1].trim());
  }
  return tags;
}

// Fills every {{placeholder}} in a Word template with one row's values.
// values: { 'certificate No': 'C-001', Name: 'Ravi', ... }  (any spacing or case)
// photo:  Buffer (PNG or JPEG) or null.
export async function fillDocx(templateBuf, values, photo) {
  const lookup = {};
  for (const [key, value] of Object.entries(values)) lookup[normalizeTag(key)] = value;

  // Build the data using the exact tag text from the template, so each tag finds its value.
  const data = { Photo: photo ?? BLANK_PNG };
  for (const tag of templateTags(templateBuf)) {
    if (isPhotoTag(tag)) continue;
    const value = lookup[normalizeTag(tag)];
    data[tag] = value === undefined || value === null ? '' : String(value);
  }

  const imageModule = new ImageModule({
    centered: false,
    getImage: (buffer) => buffer,
    getSize: async (buffer) => {
      const dims = await sharp(buffer).metadata();
      return [PHOTO_WIDTH_PX, Math.round((PHOTO_WIDTH_PX * dims.height) / dims.width)];
    },
    // Only photo tags go to the image module; everything else is text.
    setParser: (tag) =>
      isPhotoTag(tag)
        ? { type: 'placeholder', value: 'Photo', module: 'open-xml-templating/docxtemplater-image-module', centered: false }
        : null,
  });

  const doc = new Docxtemplater(new PizZip(templateBuf), {
    modules: [imageModule],
    delimiters: { start: '{{', end: '}}' },
    paragraphLoop: true,
    linebreaks: true,
    parser: (tag) => ({
      get: (scope) => {
        const value = scope[tag.trim()];
        if (Buffer.isBuffer(value)) return value; // the photo itself must stay binary
        return value === undefined || value === null ? '' : String(value);
      },
    }),
  });

  try {
    // The image module loads images asynchronously, so use renderAsync.
    await doc.renderAsync(data);
  } catch (err) {
    const first = err.properties?.errors?.[0]?.properties?.explanation || err.message;
    throw new Error(`Template problem: ${first}`);
  }

  return doc.getZip().generate({ type: 'nodebuffer', compression: 'DEFLATE' });
}
