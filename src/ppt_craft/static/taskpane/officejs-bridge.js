// Office.js bridge - Slide.id-keyed surface for the chat layer.
// Every method takes opaque Slide.id strings (never indices) and base64
// PPTXes (never raw slide XML). Mirrors the contract in plan §Office.js
// ↔ OOXML division of labour.
//
// The 71,680,000-char ceiling on PowerPoint.createPresentation is the
// documented hard limit; on overflow we fall back to a client-side
// `<a download>` save in the user's own browser (per Codex iter-3 Q1).

const CREATE_PRES_MAX_CHARS = 71_680_000;

let _ready = false;
let _hostInfo = null;

function ready() {
  if (_ready) return Promise.resolve(_hostInfo);
  return new Promise((resolve, reject) => {
    if (typeof Office === "undefined") {
      reject(new Error("Office.js not loaded - open this page from inside PowerPoint."));
      return;
    }
    Office.onReady((info) => {
      _hostInfo = info;
      if (info.host !== Office.HostType.PowerPoint) {
        reject(new Error(`unsupported host: ${info.host} (this add-in is PowerPoint-only)`));
        return;
      }
      const supported = Office.context.requirements.isSetSupported("PowerPointApi", "1.8");
      if (!supported) {
        reject(new Error("PowerPointApi 1.8 not supported in this host - please upgrade."));
        return;
      }
      _ready = true;
      resolve(info);
    });
  });
}

function hostInfo() {
  return _hostInfo;
}

// Snapshot the whole deck as base64 (4MB slice loop). Used for theme/master
// rewrites where the backend needs the full OOXML.
function snapshotDeck() {
  return new Promise((resolve, reject) => {
    Office.context.document.getFileAsync(
      Office.FileType.Compressed,
      { sliceSize: 4 * 1024 * 1024 },
      (fileResult) => {
        if (fileResult.status !== Office.AsyncResultStatus.Succeeded) {
          reject(fileResult.error);
          return;
        }
        const file = fileResult.value;
        const slices = [];
        let nextSlice = 0;

        const readNext = () => {
          file.getSliceAsync(nextSlice, (sliceResult) => {
            if (sliceResult.status !== Office.AsyncResultStatus.Succeeded) {
              file.closeAsync(() => reject(sliceResult.error));
              return;
            }
            slices.push(new Uint8Array(sliceResult.value.data));
            nextSlice += 1;
            if (nextSlice < file.sliceCount) {
              readNext();
            } else {
              file.closeAsync(() => {
                const totalLen = slices.reduce((acc, s) => acc + s.length, 0);
                const merged = new Uint8Array(totalLen);
                let offset = 0;
                for (const s of slices) { merged.set(s, offset); offset += s.length; }
                resolve(_uint8ToBase64(merged));
              });
            }
          });
        };
        readNext();
      },
    );
  });
}

function _uint8ToBase64(arr) {
  let s = "";
  for (let i = 0; i < arr.length; i += 0x8000) {
    s += String.fromCharCode.apply(null, arr.subarray(i, i + 0x8000));
  }
  return btoa(s);
}

// Enumerate live slides as [{id, title}]. id is the opaque Slide.id; we
// never use indices because they shift as slides are inserted/deleted.
async function listSlides() {
  return PowerPoint.run(async (ctx) => {
    const slides = ctx.presentation.slides;
    slides.load("items/id, items/title");
    await ctx.sync();
    return slides.items.map((s) => ({ id: s.id, title: s.title || "" }));
  });
}

function getSelectedSlideIds() {
  return new Promise((resolve, reject) => {
    Office.context.document.getSelectedDataAsync(
      Office.CoercionType.SlideRange,
      (res) => {
        if (res.status !== Office.AsyncResultStatus.Succeeded) {
          reject(res.error);
          return;
        }
        // value is { slides: [{id, title, index}, ...] }
        resolve((res.value.slides || []).map((s) => s.id));
      },
    );
  });
}

// Insert OR replace via the documented contract:
// context.presentation.insertSlidesFromBase64(b64, options)
// followed by an optional delete-by-id when mode === "replace".
async function insertOrReplaceSlide({ targetSlideId, oneSlidePptxB64, mode }) {
  return PowerPoint.run(async (ctx) => {
    const options = { formatting: "UseDestinationTheme" };
    if (targetSlideId) options.targetSlideId = targetSlideId;
    ctx.presentation.insertSlidesFromBase64(oneSlidePptxB64, options);
    if (mode === "replace" && targetSlideId) {
      ctx.presentation.slides.getItem(targetSlideId).delete();
    }
    await ctx.sync();
  });
}

// Per-slide screenshot for download / phase-2 visual QA feed.
async function getSlideImage({ slideId }) {
  return PowerPoint.run(async (ctx) => {
    const slide = ctx.presentation.slides.getItem(slideId);
    const result = slide.getImageAsBase64();
    await ctx.sync();
    return result.value;
  });
}

// Open a base64 .pptx as a new file. Honours the createPresentation
// 71,680,000-char ceiling; on overflow falls back to a browser-side
// download so the file lands on the user's own machine.
async function openNewFromBase64({ pptxB64, suggestedFilename = "deck.pptx" }) {
  if (pptxB64.length <= CREATE_PRES_MAX_CHARS) {
    PowerPoint.createPresentation(pptxB64);
    return { path: "createPresentation" };
  }
  // Client-side download fallback
  const bytes = Uint8Array.from(atob(pptxB64), (c) => c.charCodeAt(0));
  const blob = new Blob([bytes], {
    type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = suggestedFilename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 5_000);
  return { path: "download" };
}

window.bridge = {
  ready,
  hostInfo,
  snapshotDeck,
  listSlides,
  getSelectedSlideIds,
  insertOrReplaceSlide,
  getSlideImage,
  openNewFromBase64,
};
