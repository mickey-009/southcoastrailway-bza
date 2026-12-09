// Reads pictures embedded in an .xlsx file.
// SheetJS (the community build) cannot read images, so the .xlsx zip is opened directly.
// Two kinds are supported:
//  1. Floating pictures ("Insert > Picture"), anchored to a cell.
//  2. Pictures placed inside a cell (Excel 365 "Place in cell").

import JSZip from 'jszip';

const MIME_BY_EXT = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp' };

function parseXml(text) {
  return new DOMParser().parseFromString(text, 'application/xml');
}

function byLocal(root, localName) {
  return Array.from(root.getElementsByTagName('*')).filter((el) => el.localName === localName);
}

function resolvePath(baseDir, target) {
  if (target.startsWith('/')) return target.slice(1);
  const out = [];
  for (const part of (baseDir + target).split('/')) {
    if (part === '..') out.pop();
    else if (part && part !== '.') out.push(part);
  }
  return out.join('/');
}

function dirOf(path) {
  return path.slice(0, path.lastIndexOf('/') + 1);
}

function relsPathFor(path) {
  const dir = dirOf(path);
  return `${dir}_rels/${path.slice(dir.length)}.rels`;
}

async function readText(zip, path) {
  const file = zip.file(path);
  return file ? file.async('string') : null;
}

async function readBytes(zip, path) {
  const file = zip.file(path);
  return file ? file.async('uint8array') : null;
}

function relationships(xmlText) {
  const map = {};
  if (!xmlText) return map;
  for (const rel of byLocal(parseXml(xmlText), 'Relationship')) {
    map[rel.getAttribute('Id')] = rel.getAttribute('Target');
  }
  return map;
}

function mimeFor(path) {
  return MIME_BY_EXT[path.split('.').pop().toLowerCase()] || 'image/png';
}

function textOf(el, localName) {
  const child = byLocal(el, localName)[0];
  return child ? child.textContent.trim() : '';
}

async function readFloatingPictures(zip, sheetPath, sheetDoc) {
  const pictures = [];
  const drawingRef = byLocal(sheetDoc, 'drawing')[0];
  if (!drawingRef) return pictures;

  const sheetRels = relationships(await readText(zip, relsPathFor(sheetPath)));
  const drawingPath = resolvePath(dirOf(sheetPath), sheetRels[drawingRef.getAttribute('r:id')] || '');
  const drawingXml = await readText(zip, drawingPath);
  if (!drawingXml) return pictures;

  const drawingDoc = parseXml(drawingXml);
  const drawingRels = relationships(await readText(zip, relsPathFor(drawingPath)));
  const anchors = [...byLocal(drawingDoc, 'twoCellAnchor'), ...byLocal(drawingDoc, 'oneCellAnchor')];

  for (const anchor of anchors) {
    const from = byLocal(anchor, 'from')[0];
    const blip = byLocal(anchor, 'blip')[0];
    if (!from || !blip) continue;

    const target = drawingRels[blip.getAttribute('r:embed')];
    if (!target) continue;
    const mediaPath = resolvePath(dirOf(drawingPath), target);
    const bytes = await readBytes(zip, mediaPath);
    if (!bytes) continue;

    pictures.push({
      row: Number(textOf(from, 'row')),
      col: Number(textOf(from, 'col')),
      bytes,
      mime: mimeFor(mediaPath),
    });
  }
  return pictures;
}

// In-cell pictures are stored as "rich values" referenced from cells through the vm attribute.
async function readInCellPictures(zip, sheetDoc) {
  const cells = new Map(); // "B2" -> { bytes, mime }
  const cellsWithMeta = byLocal(sheetDoc, 'c').filter((c) => c.getAttribute('vm'));
  if (!cellsWithMeta.length) return cells;

  const metadataXml = await readText(zip, 'xl/metadata.xml');
  const rvXml = await readText(zip, 'xl/richData/rdrichvalue.xml');
  const structXml = await readText(zip, 'xl/richData/rdrichvaluestructure.xml');
  const relXml = await readText(zip, 'xl/richData/richValueRel.xml');
  if (!metadataXml || !rvXml || !structXml || !relXml) return cells;

  // cell vm (1-based) -> valueMetadata bk -> futureMetadata bk -> rich value index
  const meta = parseXml(metadataXml);
  const valueBks = byLocal(byLocal(meta, 'valueMetadata')[0] || meta, 'bk');
  const futureEl = byLocal(meta, 'futureMetadata').find((f) => f.getAttribute('name') === 'XLRICHVALUE');
  const futureBks = futureEl ? byLocal(futureEl, 'bk') : [];

  const rvDoc = parseXml(rvXml);
  const structDoc = parseXml(structXml);
  const rvs = byLocal(rvDoc, 'rv');
  const structs = byLocal(structDoc, 's');
  const rels = byLocal(parseXml(relXml), 'rel');
  const relMap = relationships(await readText(zip, 'xl/richData/_rels/richValueRel.xml.rels'));

  for (const cell of cellsWithMeta) {
    const vm = Number(cell.getAttribute('vm'));
    const valueBk = valueBks[vm - 1];
    const rc = valueBk && byLocal(valueBk, 'rc')[0];
    const futureBk = rc && futureBks[Number(rc.getAttribute('v'))];
    const rvb = futureBk && byLocal(futureBk, 'rvb')[0];
    const rv = rvb && rvs[Number(rvb.getAttribute('i'))];
    if (!rv) continue;

    // Find which value in this rich value holds the image reference.
    const struct = structs[Number(rv.getAttribute('s'))];
    const keys = struct ? byLocal(struct, 'k') : [];
    const keyIndex = keys.findIndex((k) => k.getAttribute('n') === '_rvRel:LocalImageIdentifier');
    const values = byLocal(rv, 'v');
    if (keyIndex < 0 || !values[keyIndex]) continue;

    const rel = rels[Number(values[keyIndex].textContent)];
    const target = rel && relMap[rel.getAttribute('r:id')];
    if (!target) continue;

    const mediaPath = resolvePath('xl/richData/', target);
    const bytes = await readBytes(zip, mediaPath);
    if (bytes) cells.set(cell.getAttribute('r'), { bytes, mime: mimeFor(mediaPath) });
  }
  return cells;
}

// Returns the first sheet's pictures: { floating: [{row, col, bytes, mime}], cells: Map }.
// Rows and columns are 0-based, matching SheetJS' internal indexes.
export async function extractSheetPictures(arrayBuffer) {
  const empty = { floating: [], cells: new Map() };
  try {
    const zip = await JSZip.loadAsync(arrayBuffer);
    const workbookDoc = parseXml(await readText(zip, 'xl/workbook.xml'));
    const firstSheet = byLocal(workbookDoc, 'sheet')[0];
    if (!firstSheet) return empty;

    const wbRels = relationships(await readText(zip, 'xl/_rels/workbook.xml.rels'));
    const sheetPath = resolvePath('xl/', wbRels[firstSheet.getAttribute('r:id')] || '');
    const sheetXml = await readText(zip, sheetPath);
    if (!sheetXml) return empty;

    const sheetDoc = parseXml(sheetXml);
    return {
      floating: await readFloatingPictures(zip, sheetPath, sheetDoc),
      cells: await readInCellPictures(zip, sheetDoc),
    };
  } catch {
    // Not an .xlsx (e.g. a .csv) or an unexpected layout: simply no pictures.
    return empty;
  }
}
