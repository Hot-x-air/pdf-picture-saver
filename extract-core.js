// Core logic for pulling embedded pictures out of a PDF.
// Deliberately free of any browser-page code so the same file runs
// in the web page and in the automated Node test.

export function openPdf(pdfjsLib, data, extra = {}) {
  // isOffscreenCanvasSupported: false makes pdf.js hand back raw pixel data
  // for embedded images instead of opaque bitmaps we could not save.
  return pdfjsLib.getDocument({ data, isOffscreenCanvasSupported: false, ...extra }).promise;
}

// pdf.js hands image objects over asynchronously; the callback form is the
// only safe way to read them. A timeout stops one broken image hanging the lot.
function resolveImageObject(page, objId, timeoutMs = 15000) {
  const store = objId.startsWith("g_") ? page.commonObjs : page.objs;
  return new Promise((resolve) => {
    const timer = setTimeout(() => resolve(null), timeoutMs);
    try {
      store.get(objId, (img) => {
        clearTimeout(timer);
        resolve(img);
      });
    } catch (err) {
      clearTimeout(timer);
      resolve(null);
    }
  });
}

// Embedded image data arrives in one of three raw layouts; normalise all of
// them to the RGBA layout a canvas expects.
export function toRGBA(img, ImageKind) {
  const { width, height, kind, data } = img;
  if (!data || !width || !height) {
    return null;
  }
  const out = new Uint8ClampedArray(width * height * 4);
  if (kind === ImageKind.RGBA_32BPP && data.length >= out.length) {
    out.set(data.subarray(0, out.length));
    return out;
  }
  if (kind === ImageKind.RGB_24BPP && data.length >= width * height * 3) {
    for (let i = 0, j = 0; j < out.length; i += 3, j += 4) {
      out[j] = data[i];
      out[j + 1] = data[i + 1];
      out[j + 2] = data[i + 2];
      out[j + 3] = 255;
    }
    return out;
  }
  if (kind === ImageKind.GRAYSCALE_1BPP) {
    const rowBytes = (width + 7) >> 3;
    if (data.length < rowBytes * height) {
      return null;
    }
    for (let y = 0; y < height; y++) {
      for (let x = 0; x < width; x++) {
        const bit = (data[y * rowBytes + (x >> 3)] >> (7 - (x & 7))) & 1;
        const v = bit ? 255 : 0;
        const j = (y * width + x) * 4;
        out[j] = v;
        out[j + 1] = v;
        out[j + 2] = v;
        out[j + 3] = 255;
      }
    }
    return out;
  }
  return null;
}

// A cheap sampled hash so the same picture repeated on many pages
// (logos, watermarks) is only offered once.
function fingerprint(width, height, rgba) {
  let sum = 0;
  const step = Math.max(4, Math.floor(rgba.length / 512)) & ~3;
  for (let i = 0; i < rgba.length; i += step) {
    sum = ((sum * 31) + rgba[i]) >>> 0;
  }
  return width + "x" + height + ":" + sum;
}

// Walk every page's draw instructions, keep the "paint an image" ones,
// resolve each image and return it as ready-to-use RGBA pixels.
export async function collectEmbeddedImages(pdfjsLib, pdf, options = {}) {
  const { minWidth = 24, minHeight = 24, onProgress, shouldStop } = options;
  const fromPage = Math.max(1, options.fromPage || 1);
  const toPage = Math.min(pdf.numPages, options.toPage || pdf.numPages);
  const { OPS, ImageKind } = pdfjsLib;
  const found = [];
  const fingerprints = new Set();

  for (let pageNum = fromPage; pageNum <= toPage; pageNum++) {
    if (shouldStop && shouldStop()) {
      break;
    }
    if (onProgress) {
      onProgress(pageNum, toPage);
    }
    const page = await pdf.getPage(pageNum);
    const opList = await page.getOperatorList();

    const entries = [];
    for (let i = 0; i < opList.fnArray.length; i++) {
      const fn = opList.fnArray[i];
      if (fn === OPS.paintImageXObject || fn === OPS.paintImageXObjectRepeat) {
        entries.push(opList.argsArray[i][0]); // an object id (string)
      } else if (fn === OPS.paintInlineImageXObject) {
        entries.push(opList.argsArray[i][0]); // the image object itself
      }
    }

    const seenOnPage = new Set();
    for (const entry of entries) {
      let img;
      let label;
      if (typeof entry === "string") {
        if (seenOnPage.has(entry)) {
          continue;
        }
        seenOnPage.add(entry);
        img = await resolveImageObject(page, entry);
        label = entry;
      } else {
        img = entry;
        label = "inline_p" + pageNum + "_" + found.length;
      }
      if (!img || !img.width || !img.height) {
        continue;
      }
      if (img.width < minWidth || img.height < minHeight) {
        continue;
      }
      const rgba = toRGBA(img, ImageKind);
      if (!rgba) {
        continue;
      }
      const fp = fingerprint(img.width, img.height, rgba);
      if (fingerprints.has(fp)) {
        continue;
      }
      fingerprints.add(fp);
      found.push({
        page: pageNum,
        id: label,
        width: img.width,
        height: img.height,
        rgba
      });
    }
  }
  return found;
}
