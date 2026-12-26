// The page: the file list, the options and the preview. The PDF work is in merge.js.

import * as pdfjs from './vendor/pdfjs/pdf.min.mjs';
import { SIZES, merge, openPdf } from './merge.js';

const vendor = new URL('./vendor/pdfjs/', import.meta.url).href;
pdfjs.GlobalWorkerOptions.workerSrc = `${vendor}pdf.worker.min.mjs`;

const $ = (id) => document.getElementById(id);

let files = [];     // { name, doc, turns }, in merge order. turns has one entry per page.
let current = 0;    // the page being previewed, counted across all files
let merged = null;  // the merged PDF's bytes, or null while there isn't one
let preview = null; // the same PDF, opened by PDF.js
let latest = 0;     // goes up on every change, so slower, older work can be dropped

const pageCount = () => files.reduce((sum, file) => sum + file.turns.length, 0);
const firstPage = (file) => files.slice(0, files.indexOf(file)).reduce((sum, f) => sum + f.turns.length, 0);

// ---- Adding files ----

async function addFiles(list) {
  $('problems').replaceChildren();
  $('add').classList.add('busy');
  for (const file of list) {
    try {
      const doc = await openPdf(await file.arrayBuffer());
      files.push({ name: file.name, doc, turns: Array(doc.getPageCount()).fill(0) });
    } catch (error) {
      console.warn(file.name, error);
      complain(`“${file.name}” ${error.message}`);
    }
  }
  $('add').classList.remove('busy');
  update();
}

function complain(text) {
  const problem = document.createElement('li');
  problem.textContent = text;
  $('problems').append(problem);
}

$('picker').onchange = async () => {
  await addFiles([...$('picker').files]);
  $('picker').value = ''; // so the same file can be picked again
};

const hasFiles = (event) => event.dataTransfer.types.includes('Files');

document.ondragover = (event) => {
  if (!hasFiles(event)) return;
  event.preventDefault();
  document.body.classList.add('dropping');
};
document.ondragleave = (event) => {
  if (!event.relatedTarget) document.body.classList.remove('dropping');
};
document.ondrop = (event) => {
  if (!hasFiles(event)) return;
  event.preventDefault();
  document.body.classList.remove('dropping');
  addFiles([...event.dataTransfer.files]);
};

// ---- File list ----

let dragged = null;

function move(file, to) {
  files.splice(files.indexOf(file), 1);
  files.splice(to, 0, file);
  current = firstPage(file);
  update();
}

function showFiles() {
  $('files').replaceChildren(...files.map((file, index) => {
    const row = $('row').content.cloneNode(true).firstElementChild;
    const button = (name) => row.querySelector(`.${name}`);

    row.querySelector('span').textContent = file.name;
    row.querySelector('small').textContent = file.turns.length === 1 ? '1 page' : `${file.turns.length} pages`;
    for (const name of ['up', 'down', 'turn', 'remove']) {
      button(name).setAttribute('aria-label', `${button(name).title}: ${file.name}`);
    }
    button('up').disabled = index === 0;
    button('down').disabled = index === files.length - 1;

    button('name').onclick = () => show(firstPage(file));
    button('up').onclick = () => { move(file, index - 1); focus(index - 1, 'up'); };
    button('down').onclick = () => { move(file, index + 1); focus(index + 1, 'down'); };
    button('turn').onclick = () => {
      file.turns = file.turns.map((turn) => turn + 90);
      const start = firstPage(file);
      if (current < start || current >= start + file.turns.length) current = start;
      update();
      focus(index, 'turn');
    };
    button('remove').onclick = () => { files.splice(index, 1); update(); };

    row.ondragstart = () => { dragged = file; };
    row.ondragend = () => { dragged = null; };
    row.ondragover = (event) => {
      if (!dragged) return;
      event.preventDefault();
      row.classList.toggle('target', dragged !== file);
    };
    row.ondragleave = () => row.classList.remove('target');
    row.ondrop = () => { if (dragged && dragged !== file) move(dragged, index); };
    return row;
  }));
}

// The list is redrawn after each change, so put keyboard focus back where it was.
function focus(index, name) {
  const row = $('files').children[index];
  (row.querySelector(`.${name}:enabled`) ?? row.querySelector('.name')).focus();
}

// ---- Options ----

for (const name of Object.keys(SIZES)) $('size').add(new Option(name));
$('options').onchange = update;

function chosenSize() {
  const size = SIZES[$('size').value];
  if (!size) return null;
  return document.querySelector('[name=orientation]:checked').value === 'landscape' ? [...size].reverse() : size;
}

// ---- Merging ----

// Call after any change. The preview shows the actual merged file, so what you
// see is what gets saved.
async function update() {
  const mine = ++latest;
  current = Math.max(0, Math.min(current, pageCount() - 1));
  merged = null;
  $('save').disabled = true;
  $('options').hidden = $('preview').hidden = !files.length;
  $('orientation').hidden = !$('size').value;
  showFiles();
  if (!files.length) return;

  let bytes;
  try {
    bytes = await merge(files, chosenSize());
  } catch (error) {
    console.error(error);
    if (mine === latest) complain('These files couldn’t be merged. Try removing one, or use original sizes.');
    return;
  }
  if (mine !== latest) return;
  merged = bytes;
  $('save').disabled = false;

  const opened = await pdfjs.getDocument({
    data: bytes.slice(), // PDF.js takes over the copy it is given
    standardFontDataUrl: `${vendor}standard_fonts/`,
    wasmUrl: `${vendor}wasm/`,
  }).promise;
  if (mine !== latest) return opened.loadingTask.destroy();
  preview?.loadingTask.destroy();
  preview = opened;
  show(current);
}

$('save').onclick = () => {
  const link = document.createElement('a');
  link.href = URL.createObjectURL(new Blob([merged], { type: 'application/pdf' }));
  link.download = 'merged.pdf';
  link.click();
  setTimeout(() => URL.revokeObjectURL(link.href), 60_000);
};

// ---- Preview ----

let drawing = 0;

async function show(index) {
  current = index;
  const total = pageCount();
  $('position').textContent = `Page ${current + 1} of ${total}`;
  $('previous').disabled = current === 0;
  $('next').disabled = current === total - 1;
  if (!merged || !preview) return; // update() calls this again when it's ready

  const mine = ++drawing;
  const source = preview;
  try {
    const canvas = await draw(await source.getPage(current + 1));
    if (mine === drawing) $('stage').replaceChildren(canvas);
  } catch (error) {
    // Being cut off is fine if a newer preview has replaced this one.
    if (source === preview) throw error;
  }
}

async function draw(page) {
  const { clientWidth, clientHeight } = $('stage');
  const full = page.getViewport({ scale: 1 });
  const fit = Math.min(clientWidth / full.width, clientHeight / full.height);
  const viewport = page.getViewport({ scale: fit * devicePixelRatio });
  const canvas = document.createElement('canvas');
  canvas.width = viewport.width;
  canvas.height = viewport.height;
  canvas.style.width = `${full.width * fit}px`;
  canvas.setAttribute('role', 'img');
  canvas.setAttribute('aria-label', `Page ${page.pageNumber}`);
  await page.render({ canvas, viewport }).promise;
  return canvas;
}

function turnPage(degrees) {
  let page = current;
  const file = files.find((f) => page < f.turns.length || (page -= f.turns.length, false));
  file.turns[page] += degrees;
  update();
}

$('left').onclick = () => turnPage(-90);
$('right').onclick = () => turnPage(90);
$('previous').onclick = () => show(current - 1);
$('next').onclick = () => show(current + 1);

let resizing;
window.onresize = () => {
  clearTimeout(resizing);
  resizing = setTimeout(() => files.length && show(current), 150);
};
