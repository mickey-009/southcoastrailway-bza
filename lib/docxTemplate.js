import JSZip from 'jszip';

export const DOCX_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

export const isDocxFile = (file) => file.type === DOCX_TYPE || /\.docx$/i.test(file.name);

const decodeXml = (s) =>
  s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');

// Lists the {{placeholders}} in a Word file, in the order they first appear.
// Word often splits text into several runs, so the text is joined before searching.
export async function readDocxPlaceholders(file) {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const xml = await zip.file('word/document.xml')?.async('string');
  if (!xml) throw new Error('This does not look like a Word (.docx) file.');

  const text = decodeXml(
    xml
      .replace(/<w:tab\/>/g, '\t')
      .replace(/<\/w:p>/g, '\n')
      .replace(/<[^>]+>/g, ''),
  );

  const found = [];
  for (const match of text.matchAll(/\{\{\s*([^{}]+?)\s*\}\}/g)) {
    const tag = match[1].trim();
    if (!found.includes(tag)) found.push(tag);
  }
  return found;
}
