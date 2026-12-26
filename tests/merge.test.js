// Run with: node --test

import assert from 'node:assert/strict';
import test from 'node:test';
import { SIZES, merge, openPdf } from '../public/merge.js';
import { PDFArray, PDFDocument, PDFName, PDFRef, PDFString, degrees } from '../public/vendor/pdf-lib/pdf-lib.esm.min.js';

const A4 = SIZES['ISO A4 (210 × 297 mm)'];

// Makes a PDF with one 300 × 200 page for each rotation given.
async function make(rotations, change = () => {}) {
  const doc = await PDFDocument.create();
  for (const rotation of rotations) {
    const page = doc.addPage([300, 200]);
    page.drawText('Hello');
    page.setRotation(degrees(rotation));
  }
  await change(doc);
  return doc.save();
}

const file = async (bytes, turns = []) => ({ doc: await openPdf(bytes), turns });
const read = (bytes) => PDFDocument.load(bytes, { updateMetadata: false });
const rotations = (doc) => doc.getPages().map((page) => page.getRotation().angle);

// Page size as it looks on screen, after rotation.
function shownSize(page) {
  const { width, height } = page.getMediaBox();
  return page.getRotation().angle % 180 ? [height, width] : [width, height];
}

test('merges files in order', async () => {
  const sizes = [[300, 200], [400, 500], [600, 100]];
  const files = await Promise.all(sizes.map(async (size) => file(await make([], (doc) => { doc.addPage(size); }))));
  const output = await read(await merge(files));
  assert.deepEqual(output.getPages().map(shownSize), sizes);
});

test('turns are added to the rotation a page already has', async () => {
  const output = await read(await merge([await file(await make([0, 90, 180, 270]), [90, 0, -90, 90])]));
  assert.deepEqual(rotations(output), [90, 90, 90, 0]);
});

test('every page gets the chosen size, whichever way up it is', async () => {
  for (const size of [A4, [...A4].reverse()]) {
    const output = await read(await merge([await file(await make([0, 90, 180, 270]), [0, 0, 90])], size));
    for (const page of output.getPages()) assert.deepEqual(shownSize(page), size);
  }
});

test('blank pages can be resized', async () => {
  const bytes = await make([], (doc) => { doc.addPage([300, 200]); });
  const output = await read(await merge([await file(bytes)], A4));
  assert.deepEqual(shownSize(output.getPage(0)), A4);
});

test('links between pages still work', async () => {
  const bytes = await make([0, 0], (doc) => {
    const link = { Type: 'Annot', Subtype: 'Link', Rect: [0, 0, 50, 50], Dest: [doc.getPage(1).ref, 'Fit'] };
    doc.getPage(0).node.set(PDFName.of('Annots'), doc.context.obj([link]));
  });
  const output = await read(await merge([await file(bytes)]));
  const link = output.getPage(0).node.Annots().lookup(0);
  assert.equal(link.lookup(PDFName.of('Dest'), PDFArray).get(0), output.getPage(1).ref);
});

test('filled-in forms keep their values, even when two files use the same field name', async () => {
  const form = (value) => make([0], (doc) => {
    const field = doc.getForm().createTextField('person.name');
    field.setText(value);
    field.addToPage(doc.getPage(0));
  });
  const output = await read(await merge([await file(await form('Ann')), await file(await form('Bob'))]));
  const values = output.getForm().getFields().map((field) => [field.getName(), field.getText()]);
  assert.deepEqual(values, [['person.name', 'Ann'], ['person (2).name', 'Bob']]);
});

// One of each kind of comment, with every way a comment stores where it is.
const comments = {
  Highlight: { QuadPoints: [40, 70, 90, 70, 40, 50, 90, 50] },
  Underline: { QuadPoints: [40, 70, 90, 70, 40, 50, 90, 50] },
  StrikeOut: { QuadPoints: [40, 70, 90, 70, 40, 50, 90, 50] },
  Squiggly: { QuadPoints: [40, 70, 90, 70, 40, 50, 90, 50] },
  FreeText: { CL: [10, 10, 30, 60, 40, 60], RD: [2, 2, 2, 2] },
  Line: { L: [40, 50, 90, 70] },
  Ink: { InkList: [[40, 50, 60, 70], [70, 50, 90, 70]] },
  Polygon: { Vertices: [40, 50, 90, 50, 60, 70] },
  PolyLine: { Vertices: [40, 50, 90, 50, 60, 70] },
  Square: {}, Circle: {}, Stamp: {}, Text: {}, Caret: {}, FileAttachment: {}, Link: {}, Widget: {},
};
const places = ['Rect', 'QuadPoints', 'CL', 'RD', 'L', 'InkList', 'Vertices'];

const withComments = (rotation, extra = {}) => make([rotation], (doc) => {
  const list = Object.entries(comments).map(([Subtype, place]) => (
    doc.context.obj({ Type: 'Annot', Subtype, Rect: [40, 50, 90, 70], ...place, ...extra })));
  doc.getPage(0).node.set(PDFName.of('Annots'), doc.context.obj(list));
});

const numbers = (array) => array.asArray().map((item) => (item instanceof PDFArray ? numbers(item) : item.asNumber()));
const near = (actual, expected, what) => actual.flat().forEach((number, i) => (
  assert.ok(Math.abs(number - expected.flat()[i]) < 0.01, `${what}: ${actual} should be ${expected}`)));

test('highlights, text boxes and other comments stay on the spot they mark', async () => {
  for (const rotation of [0, 90, 180, 270]) {
    for (const turn of [0, 90]) {
      for (const size of [null, A4, [...A4].reverse()]) {
        const output = await read(await merge([await file(await withComments(rotation), [turn])], size));
        const page = output.getPage(0);

        // How far the page's own text and lines were scaled, measured from (0, 0)
        const drawing = page.node.Resources().lookup(PDFName.of('XObject'))?.lookup(PDFName.of('Page'));
        const matrix = drawing ? numbers(drawing.dict.lookup(PDFName.of('Matrix'))) : [1, 0, 0, 1, 0, 0];
        const [scale] = matrix;
        assert.deepEqual(matrix, [scale, 0, 0, scale, 0, 0]);
        assert.equal(scale === 1, !size);

        // The old page's middle is the new page's middle
        const { x, y, width, height } = page.getMediaBox();
        near([x + width / 2, y + height / 2], [150 * scale, 100 * scale], 'middle');

        // Every comment was scaled by the same amount, from the same point
        const list = page.node.Annots().asArray().map((ref) => output.context.lookup(ref));
        assert.equal(list.length, Object.keys(comments).length);
        for (const comment of list) {
          const kind = comment.lookup(PDFName.of('Subtype')).decodeText();
          const original = { Rect: [40, 50, 90, 70], ...comments[kind] };
          for (const key of places.filter((place) => original[place])) {
            const expected = original[key].flat().map((number) => number * scale);
            near(numbers(comment.lookup(PDFName.of(key))), expected, `${kind} ${key}`);
          }
        }
      }
    }
  }
});

test('line widths and font sizes in comments scale with the page', async () => {
  const bytes = await withComments(0, {
    BS: { W: 2 },
    Border: [0, 0, 2],
    DA: PDFString.of('0 0 1 rg /Helv 10 Tf'),
    DS: PDFString.of('font: Helvetica 10pt; color: #0000FF'),
    RC: PDFString.of('<p style="font-size:10pt">Use 10pt</p>'),
  });
  const output = await read(await merge([await file(bytes)], [600, 600])); // exactly twice as big
  for (const ref of output.getPage(0).node.Annots().asArray()) {
    const get = (key) => output.context.lookup(ref).lookup(PDFName.of(key));
    assert.equal(get('BS').lookup(PDFName.of('W')).asNumber(), 4);
    assert.deepEqual(numbers(get('Border')), [0, 0, 4]);
    assert.equal(get('DA').decodeText(), '0 0 1 rg /Helv 20 Tf');
    assert.equal(get('DS').decodeText(), 'font: Helvetica 20pt; color: #0000FF');
    assert.equal(get('RC').decodeText(), '<p style="font-size:20pt">Use 10pt</p>');
  }
});

test('hidden layers from every file stay hidden', async () => {
  const layered = () => make([0], (doc) => {
    const layer = doc.context.register(doc.context.obj({ Type: 'OCG', Name: 'Notes' }));
    doc.catalog.set(PDFName.of('OCProperties'), doc.context.obj({ OCGs: [layer], D: { OFF: [layer] } }));
  });
  const output = await read(await merge([await file(await layered()), await file(await layered())]));
  const layers = output.catalog.lookup(PDFName.of('OCProperties'));
  assert.equal(layers.lookup(PDFName.of('OCGs')).size(), 2);
  assert.equal(layers.lookup(PDFName.of('D')).lookup(PDFName.of('OFF')).size(), 2);
});

test('password-protected files are refused, but restricted ones open', async () => {
  const locked = await make([0], (doc) => doc.encrypt({ userPassword: 'secret', ownerPassword: 'owner' }));
  await assert.rejects(openPdf(locked), /password-protected/);
  const restricted = await make([0], (doc) => doc.encrypt({ userPassword: '', ownerPassword: 'owner' }));
  assert.equal((await openPdf(restricted)).getPageCount(), 1);
});

test('damaged files are refused', async () => {
  const good = await make([0]);
  const bad = [new Uint8Array(), new TextEncoder().encode('Not a PDF'), good.subarray(0, good.length / 2)];
  for (const bytes of bad) await assert.rejects(openPdf(bytes), /damaged or isn’t a PDF/);
});

test('files with parts missing are refused', async () => {
  const good = await make([0, 0], (doc) => {
    doc.getForm().createTextField('name').addToPage(doc.getPage(0));
  });
  await openPdf(good);

  // Each finds the reference to one part of the first page.
  const parts = {
    page: (page) => page.ref,
    text: (page) => page.node.Contents().get(0),
    font: (page) => page.node.Resources().lookup(PDFName.of('Font')).values()[0],
    field: (page) => page.node.Annots().lookup(0).lookup(PDFName.of('AP')).get(PDFName.of('N')),
  };
  for (const [name, part] of Object.entries(parts)) {
    const doc = await read(good);
    const ref = part(doc.getPage(0));
    assert.ok(ref instanceof PDFRef, name);
    doc.context.delete(ref);
    await assert.rejects(openPdf(await doc.save()), /damaged or isn’t a PDF/, name);
  }
});
