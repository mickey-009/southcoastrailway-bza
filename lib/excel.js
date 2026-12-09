import * as XLSX from 'xlsx';
import { extractSheetPictures } from './xlsxImages';
import { matchColumns } from './fields';

// Reads the first sheet of an .xlsx / .xls / .csv file in the browser.
// Photos embedded in the Photo column are attached to their row (photos[i] is the
// photo for rows[i], or null when there is none).
export async function parseSpreadsheet(file) {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array' });
  const sheetName = workbook.SheetNames[0];
  if (!sheetName) throw new Error('The file has no sheets.');

  const sheet = workbook.Sheets[sheetName];
  // blankrows keeps row i of the output aligned with sheet row i + 1 (after the header).
  const rows = XLSX.utils.sheet_to_json(sheet, { defval: '', raw: false, blankrows: true });
  const headers = rows.length ? Object.keys(rows[0]) : [];

  const photos = await extractRowPhotos(buffer, sheet, headers, rows.length);
  return { sheetName, headers, rows, photos: photos.urls, photoUrls: photos.allUrls };
}

async function extractRowPhotos(buffer, sheet, headers, rowCount) {
  const empty = { urls: Array(rowCount).fill(null), allUrls: [] };
  const photoHeader = matchColumns(headers).photo;
  if (!photoHeader || !sheet['!ref']) return empty;

  const range = XLSX.utils.decode_range(sheet['!ref']);
  let photoCol = -1;
  for (let c = range.s.c; c <= range.e.c; c++) {
    const cell = sheet[XLSX.utils.encode_cell({ r: range.s.r, c })];
    if (cell && String(cell.v).trim() === photoHeader) {
      photoCol = c;
      break;
    }
  }
  if (photoCol < 0) return empty;

  const pictures = await extractSheetPictures(buffer);
  const allUrls = [];
  const toUrl = ({ bytes, mime }) => {
    const url = URL.createObjectURL(new Blob([bytes], { type: mime }));
    allUrls.push(url);
    return url;
  };

  const urls = Array(rowCount).fill(null);
  for (let i = 0; i < rowCount; i++) {
    const sheetRow = range.s.r + 1 + i; // 0-based row of this data row
    const inCell = pictures.cells.get(XLSX.utils.encode_cell({ r: sheetRow, c: photoCol }));
    if (inCell) {
      urls[i] = toUrl(inCell);
      continue;
    }
    // Floating picture anchored to this row; prefer the Photo column, else the nearest column.
    const onRow = pictures.floating.filter((p) => p.row === sheetRow);
    if (!onRow.length) continue;
    const best = onRow.reduce((a, b) => (Math.abs(b.col - photoCol) < Math.abs(a.col - photoCol) ? b : a));
    urls[i] = toUrl(best);
  }

  return { urls, allUrls };
}
