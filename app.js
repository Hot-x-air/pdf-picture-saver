import * as pdfjsLib from "./pdfjs/pdf.min.mjs";
import { openPdf, collectEmbeddedImages } from "./extract-core.js";

const here = (path) => new URL(path, import.meta.url).href;

pdfjsLib.GlobalWorkerOptions.workerSrc = here("./pdfjs/pdf.worker.min.mjs");

const DOC_OPTIONS = {
  cMapUrl: here("./pdfjs/cmaps/"),
  cMapPacked: true,
  standardFontDataUrl: here("./pdfjs/standard_fonts/"),
  wasmUrl: here("./pdfjs/wasm/"),
  iccUrl: here("./pdfjs/iccs/")
};

// Google Slides and Docs refuse pictures over 25 megapixels; stay safely under.
const MAX_PIXELS = 20000000;
const MAX_SIDE = 16000;
const ZOOMS = [1, 1.5, 2, 2.5, 3, 4, 5];

const $ = (id) => document.getElementById(id);
const els = {
  startBox: $("startBox"),
  fileInput: $("fileInput"),
  fileInput2: $("fileInput2"),
  workArea: $("workArea"),
  docName: $("docName"),
  tabSnip: $("tabSnip"),
  tabPictures: $("tabPictures"),
  qualitySelect: $("qualitySelect"),
  snipPanel: $("snipPanel"),
  picturesPanel: $("picturesPanel"),
  prevPage: $("prevPage"),
  nextPage: $("nextPage"),
  pageIndicator: $("pageIndicator"),
  pageInput: $("pageInput"),
  jumpGo: $("jumpGo"),
  zoomIn: $("zoomIn"),
  zoomOut: $("zoomOut"),
  copyButton: $("copyButton"),
  saveButton: $("saveButton"),
  wholePage: $("wholePage"),
  snipHint: $("snipHint"),
  pageScroller: $("pageScroller"),
  stage: $("stage"),
  pageCanvas: $("pageCanvas"),
  snipRect: $("snipRect"),
  findThisPage: $("findThisPage"),
  findPageNum: $("findPageNum"),
  findAll: $("findAll"),
  stopButton: $("stopButton"),
  gallery: $("gallery"),
  status: $("status")
};

const state = {
  pdf: null,
  baseName: "pdf",
  pageLabels: null,
  page: 1,
  zoomIndex: 0,
  cssScale: 1, // screen pixels per PDF point for the page on show
  renderTask: null,
  renderToken: 0,
  box: null, // the snip box, in PDF points: { x, y, w, h }
  drag: null,
  busy: false,
  stopRequested: false,
  tab: "snip"
};

function setStatus(text, isError) {
  els.status.textContent = text || "";
  els.status.classList.toggle("error", Boolean(isError));
}

// Some PDFs carry a scrambled or placeholder title; only trust one that reads as words.
function looksLikeRealTitle(t) {
  if (!t || t.length < 4 || /[\u0000-\u001f\u007f-\u009f\ufffd]/.test(t)) {
    return false;
  }
  if (/^(untitled|microsoft word|document\d*|title)\b/i.test(t)) {
    return false;
  }
  const plain = (t.match(/[A-Za-z0-9 ,.'&()\-:]/g) || []).length;
  return plain / t.length >= 0.85;
}

function sanitizeName(name) {
  return (name || "pdf")
    .replace(/[\u0000-\u001f\u007f-\u009f]+/g, " ")
    .replace(/\.pdf$/i, "")
    .replace(/[\\/:*?"<>|]+/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 80) || "pdf";
}

function rememberKey() {
  return "pps:" + state.baseName + ":" + (state.pdf ? state.pdf.numPages : 0);
}

function rememberPage() {
  try {
    localStorage.setItem(rememberKey(), String(state.page));
  } catch (err) {
    // Private windows can refuse storage; remembering is only a nicety.
  }
}

function recalledPage() {
  try {
    const n = Number(localStorage.getItem(rememberKey()));
    return Number.isInteger(n) && n >= 1 && n <= state.pdf.numPages ? n : 1;
  } catch (err) {
    return 1;
  }
}

// ---------- Opening a PDF ----------

async function loadFile(file) {
  if (!file) {
    return;
  }
  if (!/\.pdf$/i.test(file.name) && file.type !== "application/pdf") {
    setStatus("That file is not a PDF. Please choose a file ending in .pdf.", true);
    return;
  }
  setStatus("Opening " + file.name + "...");
  try {
    const data = new Uint8Array(await file.arrayBuffer());
    if (state.pdf) {
      try { await state.pdf.destroy(); } catch (err) { /* already closed */ }
    }
    state.pdf = await openPdf(pdfjsLib, data, DOC_OPTIONS);
  } catch (err) {
    state.pdf = null;
    setStatus("That file could not be opened as a PDF (" + err.message + ").", true);
    return;
  }
  let title = null;
  try {
    const md = await state.pdf.getMetadata();
    const t = md && md.info && md.info.Title ? String(md.info.Title).trim() : "";
    title = looksLikeRealTitle(t) ? t : null;
  } catch (err) {
    title = null;
  }
  try {
    state.pageLabels = await state.pdf.getPageLabels();
  } catch (err) {
    state.pageLabels = null;
  }
  state.baseName = sanitizeName(title || file.name);
  els.docName.textContent = (title || file.name) + " (" + state.pdf.numPages + " pages)";
  els.startBox.hidden = true;
  els.workArea.hidden = false;
  els.gallery.textContent = "";
  state.box = null;
  state.zoomIndex = 0;
  state.page = recalledPage();
  selectTab("snip");
  setStatus("");
  await renderPage();
}

// ---------- Showing a page ----------

function printedLabel(pageNum) {
  const label = state.pageLabels && state.pageLabels[pageNum - 1];
  return label && label !== String(pageNum) ? label : null;
}

async function renderPage() {
  if (!state.pdf) {
    return;
  }
  const token = ++state.renderToken;
  if (state.renderTask) {
    state.renderTask.cancel();
    state.renderTask = null;
  }
  const page = await state.pdf.getPage(state.page);
  if (token !== state.renderToken) {
    return;
  }
  const base = page.getViewport({ scale: 1 });
  // Start with the whole page in view; Zoom + enlarges it for small figures.
  const roomW = Math.max(300, els.pageScroller.clientWidth - 40);
  const roomH = Math.max(300, els.pageScroller.clientHeight - 40);
  const fit = Math.min(roomW / base.width, roomH / base.height);
  state.cssScale = fit * ZOOMS[state.zoomIndex];
  const dpr = window.devicePixelRatio || 1;
  const viewport = page.getViewport({ scale: state.cssScale * dpr });
  const canvas = els.pageCanvas;
  canvas.width = Math.floor(viewport.width);
  canvas.height = Math.floor(viewport.height);
  canvas.style.width = Math.floor(base.width * state.cssScale) + "px";
  canvas.style.height = Math.floor(base.height * state.cssScale) + "px";
  const task = page.render({ canvas, canvasContext: canvas.getContext("2d"), viewport });
  state.renderTask = task;
  try {
    await task.promise;
  } catch (err) {
    if (err && err.name === "RenderingCancelledException") {
      return;
    }
    setStatus("This page could not be drawn (" + err.message + ").", true);
  } finally {
    if (state.renderTask === task) {
      state.renderTask = null;
    }
  }
  if (token !== state.renderToken) {
    return;
  }
  const printed = printedLabel(state.page);
  els.pageIndicator.textContent = "Page " + state.page + " of " + state.pdf.numPages +
    (printed ? " (printed page " + printed + ")" : "");
  els.findPageNum.textContent = String(state.page);
  els.prevPage.disabled = state.page <= 1;
  els.nextPage.disabled = state.page >= state.pdf.numPages;
  els.zoomOut.disabled = state.zoomIndex <= 0;
  els.zoomIn.disabled = state.zoomIndex >= ZOOMS.length - 1;
  drawBox();
  rememberPage();
}

function goToPage(n) {
  if (!state.pdf || n < 1 || n > state.pdf.numPages || n === state.page) {
    return;
  }
  state.page = n;
  state.box = null;
  updateButtons();
  els.pageScroller.scrollTop = 0;
  renderPage();
}

// "Go to page" takes the number printed on the page first, then the PDF's own number.
function resolvePageInput(text) {
  const t = String(text).trim();
  if (!t || !state.pdf) {
    return null;
  }
  if (state.pageLabels) {
    const i = state.pageLabels.indexOf(t);
    if (i >= 0) {
      return i + 1;
    }
  }
  const n = Number(t);
  return Number.isInteger(n) && n >= 1 && n <= state.pdf.numPages ? n : null;
}

function goToTypedPage() {
  const n = resolvePageInput(els.pageInput.value);
  if (!n) {
    setStatus("There is no page '" + els.pageInput.value + "' in this PDF. Try the number printed on the page, or the PDF page number.", true);
    return;
  }
  setStatus("");
  goToPage(n);
}

function changeZoom(step) {
  const next = Math.min(ZOOMS.length - 1, Math.max(0, state.zoomIndex + step));
  if (next !== state.zoomIndex) {
    state.zoomIndex = next;
    renderPage();
  }
}

// ---------- The snip box ----------

function drawBox() {
  const b = state.box;
  if (!b) {
    els.snipRect.hidden = true;
    return;
  }
  const s = state.cssScale;
  els.snipRect.hidden = false;
  els.snipRect.style.left = b.x * s + "px";
  els.snipRect.style.top = b.y * s + "px";
  els.snipRect.style.width = b.w * s + "px";
  els.snipRect.style.height = b.h * s + "px";
}

function updateButtons() {
  const ok = Boolean(state.box);
  els.copyButton.disabled = !ok;
  els.saveButton.disabled = !ok;
  els.snipHint.textContent = ok
    ? "Press Copy, then Ctrl+V in your slide or document."
    : "Drag a box round what you want.";
}

function pointInPoints(ev) {
  const r = els.pageCanvas.getBoundingClientRect();
  const x = Math.min(Math.max(ev.clientX - r.left, 0), r.width);
  const y = Math.min(Math.max(ev.clientY - r.top, 0), r.height);
  return { x: x / state.cssScale, y: y / state.cssScale };
}

els.pageCanvas.addEventListener("pointerdown", (ev) => {
  if (!state.pdf || ev.button !== 0) {
    return;
  }
  ev.preventDefault();
  state.drag = pointInPoints(ev);
  els.pageCanvas.setPointerCapture(ev.pointerId);
});

els.pageCanvas.addEventListener("pointermove", (ev) => {
  if (!state.drag) {
    return;
  }
  const p = pointInPoints(ev);
  state.box = {
    x: Math.min(state.drag.x, p.x),
    y: Math.min(state.drag.y, p.y),
    w: Math.abs(p.x - state.drag.x),
    h: Math.abs(p.y - state.drag.y)
  };
  drawBox();
});

els.pageCanvas.addEventListener("pointerup", () => {
  if (!state.drag) {
    return;
  }
  state.drag = null;
  // Ignore accidental clicks: a box must be at least a few millimetres across.
  if (state.box && (state.box.w < 6 || state.box.h < 6)) {
    state.box = null;
    drawBox();
  }
  updateButtons();
});

function selectWholePage() {
  if (!state.pdf) {
    return;
  }
  const s = state.cssScale;
  const r = els.pageCanvas.getBoundingClientRect();
  state.box = { x: 0, y: 0, w: r.width / s, h: r.height / s };
  drawBox();
  updateButtons();
}

// Draw only the boxed part of the page, freshly, at the chosen quality.
// This is sharper than enlarging what is on screen.
async function renderBox() {
  const b = state.box;
  const page = await state.pdf.getPage(state.page);
  const dpi = Number(els.qualitySelect.value) || 300;
  let scale = dpi / 72;
  let reduced = false;
  if (b.w * scale * b.h * scale > MAX_PIXELS) {
    scale = Math.sqrt(MAX_PIXELS / (b.w * b.h));
    reduced = true;
  }
  if (Math.max(b.w, b.h) * scale > MAX_SIDE) {
    scale = MAX_SIDE / Math.max(b.w, b.h);
    reduced = true;
  }
  const viewport = page.getViewport({ scale, offsetX: -b.x * scale, offsetY: -b.y * scale });
  const canvas = document.createElement("canvas");
  canvas.width = Math.max(1, Math.round(b.w * scale));
  canvas.height = Math.max(1, Math.round(b.h * scale));
  const ctx = canvas.getContext("2d");
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvas, canvasContext: ctx, viewport }).promise;
  return { canvas, reduced, dpi: Math.round(scale * 72) };
}

function canvasToBlob(canvas) {
  return new Promise((resolve, reject) => {
    canvas.toBlob((blob) => {
      if (blob) {
        resolve(blob);
      } else {
        reject(new Error("the picture could not be made"));
      }
    }, "image/png");
  });
}

function sizeNote(canvas, reduced, dpi) {
  let note = "The picture is " + canvas.width + " x " + canvas.height + " pixels";
  if (reduced) {
    note += " (" + dpi + " DPI: a very large area, so the quality was lowered just enough for Slides and Docs to accept it)";
  }
  return note + ".";
}

// Clipboard writes must start inside the click itself, so the picture is
// handed over as a promise that finishes once it has been drawn.
function copyPicture(makeCanvas, doneMessage) {
  if (!navigator.clipboard || typeof ClipboardItem === "undefined") {
    setStatus("This browser will not let web pages copy pictures. Use Save instead, then insert the saved picture.", true);
    return;
  }
  setStatus("Copying...");
  let info = null;
  const blobPromise = makeCanvas().then((r) => {
    info = r;
    return canvasToBlob(r.canvas);
  });
  navigator.clipboard.write([new ClipboardItem({ "image/png": blobPromise })])
    .then(() => {
      setStatus("Copied. " + sizeNote(info.canvas, info.reduced, info.dpi) + " " + doneMessage);
    })
    .catch((err) => {
      setStatus("Copying was blocked on this computer (" + err.message + "). Use Save instead, then insert the saved picture.", true);
    });
}

async function savePicture(makeCanvas, filename) {
  setStatus("Saving...");
  try {
    const r = await makeCanvas();
    const blob = await canvasToBlob(r.canvas);
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
    setStatus("Saved to your Downloads folder as \"" + filename + "\". " + sizeNote(r.canvas, r.reduced, r.dpi));
  } catch (err) {
    setStatus("Saving failed (" + err.message + ").", true);
  }
}

function snipFilename() {
  const label = printedLabel(state.page) || String(state.page);
  const stamp = new Date().toTimeString().slice(0, 8).replace(/:/g, "");
  return state.baseName + " - page " + label.replace(/[^A-Za-z0-9-]+/g, "") + " - " + stamp + ".png";
}

function copySnip() {
  if (state.box) {
    copyPicture(renderBox, "Now click in your slide or document and press Ctrl+V.");
  }
}

function saveSnip() {
  if (state.box) {
    savePicture(renderBox, snipFilename());
  }
}

// ---------- Pictures stored in the PDF ----------

function canvasFromRGBA(width, height, rgba) {
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  canvas.getContext("2d").putImageData(new ImageData(rgba, width, height), 0, 0);
  return canvas;
}

function addCard(img, n) {
  const canvas = canvasFromRGBA(img.width, img.height, img.rgba);
  const card = document.createElement("div");
  card.className = "card";
  const wrap = document.createElement("div");
  wrap.className = "thumbWrap";
  wrap.appendChild(canvas);
  const cap = document.createElement("div");
  cap.className = "caption";
  const printed = printedLabel(img.page);
  cap.textContent = "Page " + img.page + (printed ? " (printed " + printed + ")" : "") +
    ": " + img.width + " x " + img.height + " pixels";
  const buttons = document.createElement("div");
  buttons.className = "cardButtons";
  const make = () => Promise.resolve({ canvas, reduced: false, dpi: 0 });
  const copyBtn = document.createElement("button");
  copyBtn.type = "button";
  copyBtn.className = "primary";
  copyBtn.textContent = "Copy";
  copyBtn.addEventListener("click", () => copyPicture(make, "Now click in your slide or document and press Ctrl+V."));
  const saveBtn = document.createElement("button");
  saveBtn.type = "button";
  saveBtn.textContent = "Save";
  const filename = state.baseName + " - page " + (printed || img.page) + " - picture " + n + ".png";
  saveBtn.addEventListener("click", () => savePicture(make, filename));
  buttons.append(copyBtn, saveBtn);
  card.append(wrap, cap, buttons);
  els.gallery.appendChild(card);
}

async function findPictures(fromPage, toPage) {
  if (!state.pdf || state.busy) {
    return;
  }
  state.busy = true;
  state.stopRequested = false;
  els.stopButton.hidden = false;
  els.findThisPage.disabled = true;
  els.findAll.disabled = true;
  els.gallery.textContent = "";
  try {
    const images = await collectEmbeddedImages(pdfjsLib, state.pdf, {
      fromPage,
      toPage,
      onProgress: (p, last) => setStatus("Looking at page " + p + " of " + last + "..."),
      shouldStop: () => state.stopRequested
    });
    images.forEach((img, i) => addCard(img, i + 1));
    if (images.length) {
      setStatus("Found " + images.length + " picture" + (images.length === 1 ? "" : "s") +
        (state.stopRequested ? " before you stopped." : "."));
    } else {
      setStatus((state.stopRequested ? "Stopped. " : "") +
        "No stored pictures found. Charts, tables and drawn diagrams are not stored as pictures: use \"Snip part of a page\" for those.", true);
    }
  } catch (err) {
    setStatus("Something went wrong while looking (" + err.message + ").", true);
  } finally {
    state.busy = false;
    els.stopButton.hidden = true;
    els.findThisPage.disabled = false;
    els.findAll.disabled = false;
  }
}

// ---------- Tabs, buttons and keys ----------

function selectTab(tab) {
  if (tab !== state.tab) {
    setStatus("");
  }
  state.tab = tab;
  const snip = tab === "snip";
  els.tabSnip.classList.toggle("selected", snip);
  els.tabPictures.classList.toggle("selected", !snip);
  els.tabSnip.setAttribute("aria-selected", String(snip));
  els.tabPictures.setAttribute("aria-selected", String(!snip));
  els.snipPanel.hidden = !snip;
  els.picturesPanel.hidden = snip;
  els.qualitySelect.parentElement.hidden = !snip;
  updateButtons();
}

els.tabSnip.addEventListener("click", () => selectTab("snip"));
els.tabPictures.addEventListener("click", () => selectTab("pictures"));
els.prevPage.addEventListener("click", () => goToPage(state.page - 1));
els.nextPage.addEventListener("click", () => goToPage(state.page + 1));
els.jumpGo.addEventListener("click", goToTypedPage);
els.pageInput.addEventListener("keydown", (ev) => {
  if (ev.key === "Enter") {
    goToTypedPage();
  }
});
els.zoomIn.addEventListener("click", () => changeZoom(1));
els.zoomOut.addEventListener("click", () => changeZoom(-1));
els.copyButton.addEventListener("click", copySnip);
els.saveButton.addEventListener("click", saveSnip);
els.wholePage.addEventListener("click", selectWholePage);
els.findThisPage.addEventListener("click", () => findPictures(state.page, state.page));
els.findAll.addEventListener("click", () => findPictures(1, state.pdf ? state.pdf.numPages : 1));
els.stopButton.addEventListener("click", () => {
  state.stopRequested = true;
  setStatus("Stopping...");
});

for (const input of [els.fileInput, els.fileInput2]) {
  input.addEventListener("change", () => {
    if (input.files && input.files[0]) {
      loadFile(input.files[0]);
    }
    input.value = "";
  });
}

document.addEventListener("dragover", (ev) => {
  ev.preventDefault();
  els.startBox.classList.add("dragOver");
});
document.addEventListener("dragleave", () => els.startBox.classList.remove("dragOver"));
document.addEventListener("drop", (ev) => {
  ev.preventDefault();
  els.startBox.classList.remove("dragOver");
  const file = ev.dataTransfer && ev.dataTransfer.files && ev.dataTransfer.files[0];
  if (file) {
    loadFile(file);
  }
});

document.addEventListener("keydown", (ev) => {
  if (!state.pdf || state.tab !== "snip") {
    return;
  }
  const tag = ev.target && ev.target.tagName;
  if (tag === "INPUT" || tag === "SELECT" || tag === "TEXTAREA") {
    return;
  }
  if (ev.key === "ArrowLeft") {
    goToPage(state.page - 1);
  } else if (ev.key === "ArrowRight") {
    goToPage(state.page + 1);
  } else if (ev.key === "Escape") {
    state.box = null;
    drawBox();
    updateButtons();
  } else if ((ev.ctrlKey || ev.metaKey) && ev.key.toLowerCase() === "c" && state.box) {
    ev.preventDefault();
    copySnip();
  }
});

let resizeTimer = null;
window.addEventListener("resize", () => {
  clearTimeout(resizeTimer);
  resizeTimer = setTimeout(() => {
    if (state.pdf) {
      renderPage();
    }
  }, 250);
});
