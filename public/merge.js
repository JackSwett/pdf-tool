// Everything that reads or writes PDFs. No page or preview code in here, so the
// tests can run it outside a browser.

import {
  PDFArray, PDFDict, PDFDocument, PDFHexString, PDFName, PDFObjectCopier, PDFPage, PDFRef, PDFStream,
  PDFString, degrees,
} from './vendor/pdf-lib/pdf-lib.esm.min.js';

// Portrait width and height in points (72 per inch).
export const SIZES = {
  'ANSI A (8.5 × 11 in)': [612, 792],
  'ANSI B (11 × 17 in)': [792, 1224],
  'ANSI C (17 × 22 in)': [1224, 1584],
  'ISO A4 (210 × 297 mm)': [595.28, 841.89],
  'ISO A3 (297 × 420 mm)': [841.89, 1190.55],
  'ISO A2 (420 × 594 mm)': [1190.55, 1683.78],
};

// Reads a PDF. If it can't be used, the error's message says why, worded to
// follow the file's name.
export async function openPdf(bytes) {
  try {
    // The empty password opens files that only restrict printing or editing.
    const doc = await PDFDocument.load(bytes, { password: '', parseSpeed: 1500 });
    if (!isComplete(doc)) throw new Error('parts are missing');
    await merge([{ doc, turns: [] }]); // some damage only shows up when copying
    return doc;
  } catch (error) {
    throw new Error(/password/i.test(error.message)
      ? 'is password-protected. Save a copy without the password, then add that.'
      : 'is damaged or isn’t a PDF.', { cause: error });
  }
}

// A file that was cut short can still open, but with pages, fonts, images or
// comments missing. This follows everything the pages show and checks that it's there.
function isComplete(doc) {
  const seen = new Set();
  const intact = (item) => {
    if (item instanceof PDFRef) {
      if (seen.has(item)) return true;
      seen.add(item);
      item = doc.context.lookup(item);
      if (!item) return false;
    }
    if (item instanceof PDFStream) item = item.dict;
    if (item instanceof PDFDict) return item.values().every(intact);
    return !(item instanceof PDFArray) || item.asArray().every(intact);
  };
  const pages = doc.getPages();
  const expected = doc.catalog.Pages().lookup(PDFName.of('Count'))?.asNumber();
  return pages.length > 0 && pages.length === expected
    && pages.every(({ node }) => intact(node.get(PDFName.of('Contents')))
      && intact(node.Resources())
      && (node.Annots()?.asArray() ?? []).every((ref) => {
        const comment = doc.context.lookup(ref);
        return comment && intact(comment.get(PDFName.of('AP'))); // how it looks
      }));
}

// Joins files into one PDF and returns its bytes.
//   files: [{ doc, turns }], where turns[i] is how far to turn page i clockwise,
//          in degrees, on top of any rotation the page already has
//   size:  [width, height] to fit every page to, or null to leave them alone
export async function merge(files, size = null) {
  const output = await PDFDocument.create();
  for (const { doc, turns } of files) {
    // One copier per file, given references instead of pages, so links from
    // page to page still work and shared fonts and images are copied once.
    const copier = PDFObjectCopier.for(doc.context, output.context);
    for (const [i, source] of doc.getPages().entries()) {
      const ref = copier.copy(source.ref);
      const page = output.addPage(PDFPage.of(output.context.lookup(ref), ref, output));
      const angle = page.getRotation().angle + (turns[i] ?? 0);
      page.setRotation(degrees(((Math.round(angle / 90) % 4) + 4) % 4 * 90));
      if (size) await fitPage(page, size);
    }
    copyForm(doc, output, copier);
    copyLayers(doc, output, copier);
  }
  // The default of 50 objects between pauses makes big files several times slower.
  return output.save({ updateFieldAppearances: false, objectsPerTick: 2000 });
}

// Scales a page to fit the size and centres it. The old page is drawn whole onto
// the new one, so text and lines stay sharp.
async function fitPage(page, [width, height]) {
  // Rotation is applied when a page is shown, so a sideways page is stored sideways.
  if (page.getRotation().angle % 180) [width, height] = [height, width];

  const box = page.getCropBox();
  const scale = Math.min(width / box.width, height / box.height);

  if (page.node.Contents()) {
    const drawing = await page.doc.embedPage(
      page,
      { left: box.x, bottom: box.y, right: box.x + box.width, top: box.y + box.height },
      [scale, 0, 0, scale, 0, 0],
    );
    await drawing.embed();
    const { context } = page.doc;
    const transparency = page.node.get(PDFName.of('Group'));
    if (transparency) context.lookup(drawing.ref).dict.set(PDFName.of('Group'), transparency);
    page.node.set(PDFName.of('Resources'), context.obj({ XObject: { Page: drawing.ref } }));
    page.node.set(PDFName.of('Contents'), context.register(context.flateStream('/Page Do')));
  }
  page.scaleAnnotations(scale, scale); // links, comments and form fields
  scaleStyles(page, scale);

  for (const key of ['CropBox', 'BleedBox', 'TrimBox', 'ArtBox', 'UserUnit']) {
    page.node.delete(PDFName.of(key));
  }
  page.setMediaBox(
    box.x * scale - (width - box.width * scale) / 2,
    box.y * scale - (height - box.height * scale) / 2,
    width,
    height,
  );
}

// Comments and form fields also store their line widths and font sizes. PDF apps
// use those to redraw one after an edit, so they need to match the new size.
function scaleStyles(page, scale) {
  const { context } = page.doc;
  const scaled = (number) => String(Number((number * scale).toFixed(3)));

  for (const ref of page.node.Annots()?.asArray() ?? []) {
    const comment = context.lookup(ref);
    const get = (key) => comment.lookup(PDFName.of(key));
    const set = (key, value) => comment.set(PDFName.of(key), value);

    const width = get('BS')?.lookup?.(PDFName.of('W'));
    if (width) {
      const style = get('BS').clone(context); // it may be shared with other comments
      style.set(PDFName.of('W'), context.obj(width.asNumber() * scale));
      set('BS', style);
    }
    const border = get('Border')?.asArray?.().slice();
    if (border?.[2]) {
      border[2] = context.obj(context.lookup(border[2]).asNumber() * scale);
      set('Border', context.obj(border));
    }

    // Plain style, such as "/Helv 12 Tf"
    const plain = get('DA')?.decodeText?.();
    if (plain) set('DA', PDFString.of(plain.replace(/[\d.]+(?=\s+Tf)/, scaled)));
    // Rich text styles, such as "font-size:12pt"
    for (const key of ['DS', 'RC']) {
      const rich = get(key)?.decodeText?.();
      if (rich) set(key, PDFHexString.fromText(rich.replace(/(font(?:-size)?\s*:[^;"<>]*?)([\d.]+)(?=pt)/g, (_, start, size) => start + scaled(size))));
    }
  }
}

// Form fields are listed once for the whole file. Without the list, what people
// typed into a form can go missing.
function copyForm(doc, output, copier) {
  const form = doc.catalog.lookupMaybe(PDFName.of('AcroForm'), PDFDict);
  if (!form) return;
  form.delete(PDFName.of('XFA')); // a second copy of the form, which few apps read
  const copy = copier.copy(form);

  // Fields with the same name share one value, so two files can't use the same names.
  const names = new Set(fieldsOf(output.catalog.lookup(PDFName.of('AcroForm'))).map(nameOf));
  for (const field of fieldsOf(copy)) {
    const name = nameOf(field);
    let unique = name;
    for (let n = 2; names.has(unique); n++) unique = `${name} (${n})`;
    if (unique !== name) field.set(PDFName.of('T'), PDFHexString.fromText(unique));
  }
  addToCatalog(output, 'AcroForm', copy);
}

const nameOf = (field) => field.lookup(PDFName.of('T'))?.decodeText() ?? '';

function fieldsOf(form) {
  const fields = form?.lookup(PDFName.of('Fields'));
  return fields ? fields.asArray().map((ref) => fields.context.lookup(ref)).filter(Boolean) : [];
}

// Layers are listed once for the whole file too. Without the list, hidden layers
// in drawings would show.
function copyLayers(doc, output, copier) {
  const layers = doc.catalog.lookupMaybe(PDFName.of('OCProperties'), PDFDict);
  if (layers) addToCatalog(output, 'OCProperties', copier.copy(layers));
}

function addToCatalog(output, key, dict) {
  const existing = output.catalog.lookup(PDFName.of(key));
  if (existing) combine(existing, dict, 2);
  else output.catalog.set(PDFName.of(key), dict);
}

// Joins the lists in two dictionaries, going `depth` dictionaries further down.
function combine(into, from, depth) {
  for (const [key, value] of from.entries()) {
    const ours = into.lookup(key);
    const theirs = from.lookup(key);
    if (!ours) into.set(key, value);
    else if (ours instanceof PDFArray && theirs instanceof PDFArray) theirs.asArray().forEach((item) => ours.push(item));
    else if (depth && ours instanceof PDFDict && theirs instanceof PDFDict) combine(ours, theirs, depth - 1);
  }
}
