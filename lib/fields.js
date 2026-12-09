// The five certificate fields. Each one is matched to an Excel column by name,
// so the sheet header "certificate No", "{{certificate No}}" or "Certificate_No"
// all resolve to the same field.

export const FIELD_DEFS = [
  {
    key: 'certificateNo',
    label: 'Certificate No',
    placeholder: '{{certificate No}}',
    aliases: ['certificateno', 'certno', 'certificatenumber', 'certificate'],
    type: 'text',
    defaults: { x: 0.5, y: 0.24, size: 0.035, color: '#111111', font: 'Arial', bold: false, align: 'center', maxW: 0.5 },
  },
  {
    key: 'uidNo',
    label: 'UID no',
    placeholder: '{{UID no}}',
    aliases: ['uidno', 'uid', 'uidnumber'],
    type: 'text',
    defaults: { x: 0.5, y: 0.34, size: 0.03, color: '#111111', font: 'Arial', bold: false, align: 'center', maxW: 0.5 },
  },
  {
    key: 'name',
    label: 'Name',
    placeholder: '{{Name}}',
    aliases: ['name', 'studentname', 'candidatename', 'fullname'],
    type: 'text',
    defaults: { x: 0.5, y: 0.5, size: 0.06, color: '#1d1d22', font: 'Georgia', bold: true, align: 'center', maxW: 0.7 },
  },
  {
    key: 'fatherName',
    label: 'father Name',
    placeholder: '{{father Name}}',
    aliases: ['fathername', 'fathersname', 'father', 'guardianname'],
    type: 'text',
    defaults: { x: 0.5, y: 0.6, size: 0.035, color: '#1d1d22', font: 'Georgia', bold: false, align: 'center', maxW: 0.6 },
  },
  {
    key: 'photo',
    label: 'Photo',
    placeholder: '{{Photo}}',
    aliases: ['photo', 'image', 'picture', 'photograph', 'photourl'],
    type: 'image',
    defaults: { x: 0.85, y: 0.3, w: 0.16, h: 0.22 },
  },
];

export const FONT_OPTIONS = ['Arial', 'Georgia', 'Times New Roman', 'Verdana', 'Courier New'];

export function normalizeHeader(value) {
  return String(value ?? '')
    .toLowerCase()
    .replace(/\{\{|\}\}/g, '')
    .replace(/[^a-z0-9]/g, '');
}

// Returns { certificateNo: 'certificate No' | null, ... } using the Excel headers.
export function matchColumns(headers) {
  const normalized = headers.map((h) => ({ header: h, norm: normalizeHeader(h) }));
  const map = {};
  for (const def of FIELD_DEFS) {
    const wanted = [normalizeHeader(def.label), ...def.aliases];
    const hit = normalized.find((h) => wanted.includes(h.norm));
    map[def.key] = hit ? hit.header : null;
  }
  return map;
}

// Positions are fractions of the template (0..1), so one preset works at any resolution.
// Landscape: photo on the left, text block centred on the right-hand side.
// Portrait: photo at the top centre, name block underneath.
const PRESETS = {
  landscape: {
    certificateNo: { x: 0.9, y: 0.08, size: 0.024, align: 'right', maxW: 0.3 },
    uidNo: { x: 0.9, y: 0.12, size: 0.02, align: 'right', maxW: 0.3 },
    photo: { x: 0.18, y: 0.5, w: 0.2, h: 0.36 },
    name: { x: 0.62, y: 0.44, size: 0.065, align: 'center', bold: true, maxW: 0.5 },
    fatherName: { x: 0.62, y: 0.57, size: 0.036, align: 'center', maxW: 0.45 },
  },
  portrait: {
    certificateNo: { x: 0.5, y: 0.06, size: 0.02, align: 'center', maxW: 0.7 },
    uidNo: { x: 0.5, y: 0.09, size: 0.018, align: 'center', maxW: 0.7 },
    photo: { x: 0.5, y: 0.26, w: 0.32, h: 0.2 },
    name: { x: 0.5, y: 0.5, size: 0.05, align: 'center', bold: true, maxW: 0.8 },
    fatherName: { x: 0.5, y: 0.58, size: 0.03, align: 'center', maxW: 0.7 },
  },
};

// orientation: 'landscape' | 'portrait' (taken from the template's width and height).
// Finds the field a Word placeholder belongs to, e.g. "certificate No" -> certificateNo.
export function fieldForTag(tag) {
  const norm = normalizeHeader(tag);
  return FIELD_DEFS.find((def) => normalizeHeader(def.label) === norm || def.aliases.includes(norm)) || null;
}

export function defaultLayout(orientation = 'landscape') {
  const preset = PRESETS[orientation] || PRESETS.landscape;
  const layout = {};
  for (const def of FIELD_DEFS) {
    layout[def.key] = { ...def.defaults, ...preset[def.key] };
  }
  return layout;
}
