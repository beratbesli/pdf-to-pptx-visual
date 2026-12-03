(() => {
  "use strict";

  const INITIAL_PAGE_LIMIT = 24;
  const PT_PER_INCH = 72.0;
  const MM_PER_INCH = 25.4;
  const PPTX_MIN_SIDE_PT = 72.0;
  const PPTX_MAX_SIDE_PT = 4000.0;
  const PPTX_MIN_LONG_SIDE_PX = 1440;
  const MAX_FILES_PER_SESSION = 50;
  const MAX_PAGES_PER_PDF = 500;
  const MAX_FILE_BYTES = 150 * 1024 * 1024;
  const MAX_CANVAS_SIDE = 4096;
  const MAX_CANVAS_AREA = 16_000_000;
  const SIZE_TOLERANCE_PT = 0.75;
  const HEX_COLOR_RE = /^#[0-9a-fA-F]{6}$/;
  const PPTX_MIME =
    "application/vnd.openxmlformats-officedocument.presentationml.presentation";
  const DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";

  const SLIDE_PRESETS = {
    match_pdf: { label: "Match PDF" },
    "16:9": { w: 960.0, h: 540.0, label: "16:9 Wide" },
    "4:3": { w: 720.0, h: 540.0, label: "4:3 Classic" },
    a4_landscape: { w: 841.89, h: 595.28, label: "A4 Landscape" },
    a4_portrait: { w: 595.28, h: 841.89, label: "A4 Portrait" },
  };

  const WINDOWS_RESERVED_NAMES = new Set([
    "CON",
    "PRN",
    "AUX",
    "NUL",
    "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
    "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9",
  ]);

  if (window.pdfjsLib && window.pdfjsLib.GlobalWorkerOptions) {
    window.pdfjsLib.GlobalWorkerOptions.workerSrc = "./vendor/pdf.worker.min.js";
  }

  const state = {
    session: {
      files: [],
      reference: null,
      target_size: null,
      counts: {
        file_count: 0,
        total_pages: 0,
      },
    },
    uploading: false,
    processing: false,
    lastDownloadUrl: null,
    lastDownloadName: null,
    expandedFiles: new Set(),
    options: {
      slide_preset: "match_pdf",
      mode: "contain",
      bg_mode: "auto",
      bg_color: "#ffffff",
      dpi: 200,
      image_format: "jpeg",
      jpeg_quality: 92,
      lock_images: true,
      auto_trim: false,
      output_mode: "merged",
    },
    modal: {
      open: false,
      fileId: null,
      pageIndex: 0,
      beforeUrl: null,
      afterUrl: null,
      requestSeq: 0,
    },
    refThumbSeq: 0,
  };

  const els = {
    headerSummaryBadge: document.getElementById("header-summary-badge"),
    clearAllBtn: document.getElementById("clear-all-btn"),
    alertBanner: document.getElementById("alert-banner"),
    alertMessage: document.getElementById("alert-message"),
    alertClose: document.getElementById("alert-close"),
    emptyState: document.getElementById("empty-state"),
    mainDropzone: document.getElementById("main-dropzone"),
    pickFilesBtn: document.getElementById("pick-files-btn"),
    fileInput: document.getElementById("file-input"),
    workspace: document.getElementById("workspace"),
    miniDropzone: document.getElementById("mini-dropzone"),
    statTotalSlides: document.getElementById("stat-total-slides"),
    statFileCount: document.getElementById("stat-file-count"),
    statSlidePreset: document.getElementById("stat-slide-preset"),
    statSlideDims: document.getElementById("stat-slide-dims"),
    statSlidePt: document.getElementById("stat-slide-pt"),
    filesList: document.getElementById("files-list"),
    refSectionEyebrow: document.getElementById("ref-section-eyebrow"),
    refThumbImg: document.getElementById("ref-thumb-img"),
    refFileName: document.getElementById("ref-file-name"),
    refPageLabel: document.getElementById("ref-page-label"),
    refDimsMm: document.getElementById("ref-dims-mm"),
    refDimsPt: document.getElementById("ref-dims-pt"),
    quickPreviewBtn: document.getElementById("quick-preview-btn"),
    bgControlGroup: document.getElementById("bg-control-group"),
    customBgRow: document.getElementById("custom-bg-row"),
    bgColorPicker: document.getElementById("bg-color-picker"),
    bgColorHex: document.getElementById("bg-color-hex"),
    optLockImages: document.getElementById("opt-lock-images"),
    optAutoTrim: document.getElementById("opt-auto-trim"),
    outputModeGroup: document.getElementById("output-mode-group"),
    processBtn: document.getElementById("process-btn"),
    jobPanel: document.getElementById("job-panel"),
    jobStatusText: document.getElementById("job-status-text"),
    jobPercent: document.getElementById("job-percent"),
    jobProgressBar: document.getElementById("job-progress-bar"),
    jobDetailText: document.getElementById("job-detail-text"),
    jobDoneActions: document.getElementById("job-done-actions"),
    reDownloadLink: document.getElementById("re-download-link"),
    previewModal: document.getElementById("preview-modal"),
    modalTitle: document.getElementById("modal-title"),
    modalSubtitle: document.getElementById("modal-subtitle"),
    modalPrevBtn: document.getElementById("modal-prev-btn"),
    modalNextBtn: document.getElementById("modal-next-btn"),
    modalCloseBtn: document.getElementById("modal-close-btn"),
    modalBgGroup: document.getElementById("modal-bg-group"),
    modalBgColorPicker: document.getElementById("modal-bg-color-picker"),
    detectedBgBadge: document.getElementById("detected-bg-badge"),
    detectedBgSwatch: document.getElementById("detected-bg-swatch"),
    detectedBgHex: document.getElementById("detected-bg-hex"),
    modalAutoTrim: document.getElementById("modal-auto-trim"),
    modalRotateBtn: document.getElementById("modal-rotate-btn"),
    compareBeforeDims: document.getElementById("compare-before-dims"),
    compareAfterDims: document.getElementById("compare-after-dims"),
    compareBeforeImg: document.getElementById("compare-before-img"),
    compareAfterImg: document.getElementById("compare-after-img"),
    compareLoading: document.getElementById("compare-loading"),
  };

  function showAlert(msg) {
    els.alertMessage.textContent = msg;
    els.alertBanner.classList.remove("hidden");
  }

  function hideAlert() {
    els.alertBanner.classList.add("hidden");
    els.alertMessage.textContent = "";
  }

  function yieldFrame() {
    return new Promise((resolve) => setTimeout(resolve, 0));
  }

  function nextId() {
    if (window.crypto && typeof window.crypto.randomUUID === "function") {
      return window.crypto.randomUUID().replace(/-/g, "").slice(0, 12);
    }
    return `${Date.now().toString(16)}${Math.random().toString(16).slice(2, 8)}`.slice(0, 12);
  }

  function roundPt(val) {
    return Math.round(val * 100) / 100;
  }

  function roundMm(pt) {
    return Math.round(((pt * MM_PER_INCH) / PT_PER_INCH) * 10) / 10;
  }

  function orientationLabel(widthPt, heightPt) {
    if (Math.abs(widthPt - heightPt) <= 1.0) return "Square";
    return widthPt > heightPt ? "Landscape" : "Portrait";
  }

  function sanitizeFilename(rawName, defaultStem = "presentation", ext = ".pptx") {
    const normExt = ext.startsWith(".") ? ext.toLowerCase() : `.${ext.toLowerCase()}`;
    const base = String(rawName || "").replace(/\\/g, "/").split("/").pop() || "";
    const cleaned = base.replace(/[\x00-\x1f\x7f<>:"/\\|?*]/g, "").trim();

    let stem;
    if (cleaned.toLowerCase().endsWith(normExt)) {
      stem = cleaned.slice(0, cleaned.length - normExt.length);
    } else if (cleaned.includes(".")) {
      const idx = cleaned.lastIndexOf(".");
      stem = cleaned.slice(0, idx);
    } else {
      stem = cleaned;
    }

    stem = stem.replace(/^[. ]+|[. ]+$/g, "");
    if (stem.length > 100) {
      stem = stem.slice(0, 100).replace(/^[. ]+|[. ]+$/g, "");
    }
    if (!stem) {
      stem = defaultStem;
    }
    if (WINDOWS_RESERVED_NAMES.has(stem.toUpperCase())) {
      stem = `_${stem}`;
    }
    return `${stem}${normExt}`;
  }

  function parseHexColor(hexStr) {
    if (typeof hexStr !== "string") return [255, 255, 255];
    let cleaned = hexStr.trim().replace(/^#/, "");
    if (cleaned.length === 3) {
      cleaned = cleaned.split("").map((c) => c + c).join("");
    }
    if (!/^[0-9a-fA-F]{6}$/.test(cleaned)) return [255, 255, 255];
    return [
      parseInt(cleaned.slice(0, 2), 16),
      parseInt(cleaned.slice(2, 4), 16),
      parseInt(cleaned.slice(4, 6), 16),
    ];
  }

  function rgbToHex(rgb) {
    const [r, g, b] = rgb.map((c) => Math.max(0, Math.min(255, Math.round(c))));
    return (
      "#" +
      [r, g, b]
        .map((n) => n.toString(16).padStart(2, "0"))
        .join("")
    );
  }

  function isPdfBytes(bytes) {
    if (!bytes || bytes.length < 5) return false;
    return (
      bytes[0] === 0x25 &&
      bytes[1] === 0x50 &&
      bytes[2] === 0x44 &&
      bytes[3] === 0x46 &&
      bytes[4] === 0x2d
    );
  }

  function getEffectiveTarget() {
    const ref = state.session.reference;
    if (!ref) return null;
    for (const file of state.session.files) {
      if (file.file_id === ref.file_id) {
        const page = file.pages[ref.page_index];
        if (!page) return null;
        return [page.raw_eff_w_pt, page.raw_eff_h_pt];
      }
    }
    return null;
  }

  function resolveSlideDimensions(targetSize) {
    const presetKey = state.options.slide_preset;
    const preset = SLIDE_PRESETS[presetKey];
    let wPt = targetSize ? targetSize.raw_width_pt : 960.0;
    let hPt = targetSize ? targetSize.raw_height_pt : 540.0;

    if (preset && preset.w && preset.h) {
      wPt = preset.w;
      hPt = preset.h;
    } else {
      wPt = Math.max(Number(wPt) || 1, 1);
      hPt = Math.max(Number(hPt) || 1, 1);
      if (Math.max(wPt, hPt) > PPTX_MAX_SIDE_PT) {
        const s = PPTX_MAX_SIDE_PT / Math.max(wPt, hPt);
        wPt *= s;
        hPt *= s;
      }
      if (Math.min(wPt, hPt) < PPTX_MIN_SIDE_PT) {
        const s = Math.min(
          PPTX_MIN_SIDE_PT / Math.min(wPt, hPt),
          PPTX_MAX_SIDE_PT / Math.max(wPt, hPt)
        );
        wPt *= s;
        hPt *= s;
      }
      wPt = Math.max(PPTX_MIN_SIDE_PT, Math.min(PPTX_MAX_SIDE_PT, wPt));
      hPt = Math.max(PPTX_MIN_SIDE_PT, Math.min(PPTX_MAX_SIDE_PT, hPt));
    }

    return {
      raw_width_pt: wPt,
      raw_height_pt: hPt,
      width_pt: roundPt(wPt),
      height_pt: roundPt(hPt),
      width_mm: roundMm(wPt),
      height_mm: roundMm(hPt),
      label: preset ? preset.label : "Match PDF",
    };
  }

  function recomputeSessionMetadata() {
    const files = state.session.files;
    if (files.length === 0) {
      state.session.reference = null;
      state.session.target_size = null;
      state.session.counts = {
        file_count: 0,
        total_pages: 0,
      };
      return;
    }

    let ref = state.session.reference;
    const refValid =
      ref &&
      files.some(
        (f) =>
          f.file_id === ref.file_id &&
          ref.page_index >= 0 &&
          ref.page_index < f.pages.length
      );
    if (!refValid) {
      ref = { file_id: files[0].file_id, page_index: 0 };
      state.session.reference = ref;
    }

    for (const file of files) {
      for (const page of file.pages) {
        const rot = ((page.user_rotation % 360) + 360) % 360;
        page.user_rotation = rot;
        const swap = rot === 90 || rot === 270;
        const effW = swap ? page.raw_height_pt : page.raw_width_pt;
        const effH = swap ? page.raw_width_pt : page.raw_height_pt;
        page.width_pt = roundPt(effW);
        page.height_pt = roundPt(effH);
        page.raw_eff_w_pt = effW;
        page.raw_eff_h_pt = effH;
        page.width_mm = roundMm(effW);
        page.height_mm = roundMm(effH);
      }
    }

    const refLoc = findPageLocation(ref.file_id, ref.page_index);
    const targetW = refLoc ? refLoc.page.raw_eff_w_pt : files[0].pages[0].raw_eff_w_pt;
    const targetH = refLoc ? refLoc.page.raw_eff_h_pt : files[0].pages[0].raw_eff_h_pt;

    state.session.target_size = {
      raw_width_pt: targetW,
      raw_height_pt: targetH,
      width_pt: roundPt(targetW),
      height_pt: roundPt(targetH),
      width_mm: roundMm(targetW),
      height_mm: roundMm(targetH),
      orientation: orientationLabel(targetW, targetH),
    };

    let totalPages = 0;
    for (const file of files) {
      for (const page of file.pages) {
        totalPages += 1;
        const isRef =
          ref.file_id === file.file_id && ref.page_index === page.index;
        const dimMatch =
          Math.abs(page.raw_eff_w_pt - targetW) <= SIZE_TOLERANCE_PT &&
          Math.abs(page.raw_eff_h_pt - targetH) <= SIZE_TOLERANCE_PT;
        page.is_reference = isRef;
        page.matches_target = dimMatch && page.user_rotation === 0;
      }
    }

    state.session.counts = {
      file_count: files.length,
      total_pages: totalPages,
    };
  }

  function findPageLocation(fileId, pageIndex) {
    for (let fi = 0; fi < state.session.files.length; fi++) {
      const file = state.session.files[fi];
      if (file.file_id === fileId) {
        const page = file.pages[pageIndex];
        if (page) return { file, fileIdx: fi, page };
      }
    }
    return null;
  }

  function getFlatPagesList() {
    const items = [];
    for (const file of state.session.files) {
      for (const page of file.pages) {
        items.push({ fileId: file.file_id, fileName: file.name, page });
      }
    }
    return items;
  }

  // Bounded concurrency queue for thumbnails so many-page galleries stay smooth
  const thumbQueue = [];
  let thumbActive = 0;
  const THUMB_CONCURRENCY = 2;

  function pumpThumbQueue() {
    while (thumbActive < THUMB_CONCURRENCY && thumbQueue.length > 0) {
      const task = thumbQueue.shift();
      thumbActive += 1;
      Promise.resolve()
        .then(task.run)
        .then(task.resolve, task.reject)
        .finally(() => {
          thumbActive -= 1;
          pumpThumbQueue();
        });
    }
  }

  function enqueueThumbTask(run) {
    return new Promise((resolve, reject) => {
      thumbQueue.push({ run, resolve, reject });
      pumpThumbQueue();
    });
  }

  function releaseCanvas(canvas) {
    if (!canvas) return;
    canvas.width = 0;
    canvas.height = 0;
  }

  function canvasToBlob(canvas, mime, quality) {
    return new Promise((resolve, reject) => {
      if (canvas.toBlob) {
        canvas.toBlob(
          (blob) => {
            if (blob) resolve(blob);
            else reject(new Error("Canvas image encoding failed."));
          },
          mime,
          quality
        );
      } else {
        reject(new Error("Browser does not support canvas.toBlob."));
      }
    });
  }

  async function renderPageToCanvas(pdfjsPage, desiredW, desiredH, extraRot = 0) {
    const normRot = ((extraRot % 360) + 360) % 360;
    const totalRot = (((pdfjsPage.rotate || 0) + normRot) % 360 + 360) % 360;
    const baseVp = pdfjsPage.getViewport({ scale: 1.0, rotation: totalRot });
    const srcW = Math.max(baseVp.width, 1.0);
    const srcH = Math.max(baseVp.height, 1.0);

    let scale = Math.max(desiredW / srcW, desiredH / srcH);
    if (scale < 1.0) {
      scale = Math.min(1.0, scale * 1.35);
    }

    const maxDimScale = Math.min(MAX_CANVAS_SIDE / srcW, MAX_CANVAS_SIDE / srcH);
    const maxAreaScale = Math.sqrt(MAX_CANVAS_AREA / (srcW * srcH));
    const maxAllowedScale = Math.min(maxDimScale, maxAreaScale);

    if (maxAllowedScale >= 0.05) {
      scale = Math.max(0.05, Math.min(scale, maxAllowedScale));
    } else {
      scale = maxAllowedScale;
    }

    const vp = pdfjsPage.getViewport({ scale, rotation: totalRot });
    const cw = Math.max(1, Math.min(MAX_CANVAS_SIDE, Math.round(vp.width)));
    const ch = Math.max(1, Math.min(MAX_CANVAS_SIDE, Math.round(vp.height)));

    const canvas = document.createElement("canvas");
    canvas.width = cw;
    canvas.height = ch;

    const ctx = canvas.getContext("2d", { alpha: false }) || canvas.getContext("2d");
    // Fill solid white before PDF rendering so transparent regions never turn black in JPEG
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, cw, ch);

    await pdfjsPage.render({ canvasContext: ctx, viewport: vp }).promise;
    return canvas;
  }

  function detectEdgeColor(canvas) {
    const w = canvas.width;
    const h = canvas.height;
    if (w <= 0 || h <= 0) return [255, 255, 255];

    const ctx = canvas.getContext("2d", { willReadFrequently: true });
    const data = ctx.getImageData(0, 0, w, h).data;

    const insetX = w > 8 ? 2 : 0;
    const insetY = h > 8 ? 2 : 0;
    const spanX = Math.max(1, w - 2 * insetX);
    const spanY = Math.max(1, h - 2 * insetY);
    const stepX = Math.max(1, Math.floor(spanX / 250));
    const stepY = Math.max(1, Math.floor(spanY / 250));

    const topY = insetY;
    const botY = h - 1 - insetY;
    const leftX = insetX;
    const rightX = w - 1 - insetX;

    const samples = [];
    const pushPixel = (x, y) => {
      const idx = (y * w + x) * 4;
      samples.push([data[idx], data[idx + 1], data[idx + 2]]);
    };

    for (let x = leftX; x <= rightX; x += stepX) {
      pushPixel(x, topY);
      if (botY !== topY) pushPixel(x, botY);
    }
    for (let y = topY + stepY; y < botY; y += stepY) {
      pushPixel(leftX, y);
      if (rightX !== leftX) pushPixel(rightX, y);
    }
    if (samples.length === 0) {
      pushPixel(0, 0);
    }

    const counts = new Map();
    const groups = new Map();
    let bestKey = null;
    let bestCount = -1;

    for (const color of samples) {
      const key = `${color[0] >> 3},${color[1] >> 3},${color[2] >> 3}`;
      const nextCount = (counts.get(key) || 0) + 1;
      counts.set(key, nextCount);
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(color);
      if (nextCount > bestCount) {
        bestCount = nextCount;
        bestKey = key;
      }
    }

    const modalPixels = groups.get(bestKey);
    const count = modalPixels.length;
    let sumR = 0;
    let sumG = 0;
    let sumB = 0;
    for (const p of modalPixels) {
      sumR += p[0];
      sumG += p[1];
      sumB += p[2];
    }
    return [
      Math.round(sumR / count),
      Math.round(sumG / count),
      Math.round(sumB / count),
    ];
  }

  function autoTrimCanvas(srcCanvas, tolerance = 14) {
    const w = srcCanvas.width;
    const h = srcCanvas.height;
    if (w <= 4 || h <= 4) return srcCanvas;

    const [br, bg, bb] = detectEdgeColor(srcCanvas);
    const ctx = srcCanvas.getContext("2d", { willReadFrequently: true });
    const data = ctx.getImageData(0, 0, w, h).data;

    let minX = w;
    let minY = h;
    let maxX = -1;
    let maxY = -1;

    for (let y = 0; y < h; y++) {
      const rowOffset = y * w * 4;
      for (let x = 0; x < w; x++) {
        const idx = rowOffset + x * 4;
        if (
          Math.abs(data[idx] - br) > tolerance ||
          Math.abs(data[idx + 1] - bg) > tolerance ||
          Math.abs(data[idx + 2] - bb) > tolerance
        ) {
          if (x < minX) minX = x;
          if (x > maxX) maxX = x;
          if (y < minY) minY = y;
          if (y > maxY) maxY = y;
        }
      }
    }

    if (maxX < minX || maxY < minY) {
      return srcCanvas;
    }

    const left = Math.max(0, minX - 2);
    const top = Math.max(0, minY - 2);
    const right = Math.min(w, maxX + 3);
    const bottom = Math.min(h, maxY + 3);

    const cropW = right - left;
    const cropH = bottom - top;
    const origArea = w * h;
    if (origArea <= 0 || cropW * cropH < 0.15 * origArea) {
      return srcCanvas;
    }

    const trimmed = document.createElement("canvas");
    trimmed.width = cropW;
    trimmed.height = cropH;
    const tCtx = trimmed.getContext("2d", { alpha: false }) || trimmed.getContext("2d");
    tCtx.drawImage(srcCanvas, left, top, cropW, cropH, 0, 0, cropW, cropH);
    releaseCanvas(srcCanvas);
    return trimmed;
  }

  function computeSlideCanvasPx(slideWPt, slideHPt, dpi, previewMaxSide = null) {
    const safeW = Math.max(slideWPt, 1.0);
    const safeH = Math.max(slideHPt, 1.0);

    if (previewMaxSide !== null) {
      const scale = Math.max(1, previewMaxSide) / Math.max(safeW, safeH);
      return [
        Math.max(1, Math.round(safeW * scale)),
        Math.max(1, Math.round(safeH * scale)),
      ];
    }

    let effDpi = Math.max(72, Math.min(400, Math.round(dpi)));
    const longSidePt = Math.max(safeW, safeH);
    if (
      effDpi >= 150 &&
      (longSidePt * effDpi) / PT_PER_INCH < PPTX_MIN_LONG_SIDE_PX
    ) {
      effDpi = Math.min(
        400,
        Math.ceil((PPTX_MIN_LONG_SIDE_PX * PT_PER_INCH) / longSidePt)
      );
    }

    let wPx = Math.max(1, Math.round((safeW * effDpi) / PT_PER_INCH));
    let hPx = Math.max(1, Math.round((safeH * effDpi) / PT_PER_INCH));

    let ratio = 1.0;
    const maxSide = Math.max(wPx, hPx);
    if (maxSide > MAX_CANVAS_SIDE) {
      ratio = Math.min(ratio, MAX_CANVAS_SIDE / maxSide);
    }
    const area = wPx * hPx;
    if (area * ratio * ratio > MAX_CANVAS_AREA) {
      ratio = Math.min(ratio, Math.sqrt(MAX_CANVAS_AREA / area));
    }

    if (ratio < 1.0) {
      wPx = Math.max(1, Math.round(wPx * ratio));
      hPx = Math.max(1, Math.round(hPx * ratio));
    }

    return [wPx, hPx];
  }

  async function composeSlideCanvas(
    pdfjsPage,
    slideWPt,
    slideHPt,
    options,
    extraRot = 0,
    previewMaxSide = null
  ) {
    const [targetWPx, targetHPx] = computeSlideCanvasPx(
      slideWPt,
      slideHPt,
      options.dpi,
      previewMaxSide
    );

    const normRot = ((extraRot % 360) + 360) % 360;
    const totalRot = (((pdfjsPage.rotate || 0) + normRot) % 360 + 360) % 360;
    const effVp = pdfjsPage.getViewport({ scale: 1.0, rotation: totalRot });
    const effWPt = Math.max(effVp.width, 1.0);
    const effHPt = Math.max(effVp.height, 1.0);

    let desiredW;
    let desiredH;
    if (options.mode === "stretch") {
      desiredW = targetWPx;
      desiredH = targetHPx;
    } else if (options.mode === "cover") {
      const ratio = Math.max(targetWPx / effWPt, targetHPx / effHPt);
      desiredW = Math.max(1, Math.round(effWPt * ratio));
      desiredH = Math.max(1, Math.round(effHPt * ratio));
    } else {
      const ratio = Math.min(targetWPx / effWPt, targetHPx / effHPt);
      desiredW = Math.max(1, Math.round(effWPt * ratio));
      desiredH = Math.max(1, Math.round(effHPt * ratio));
    }

    if (options.auto_trim) {
      const minDim = Math.max(targetWPx, targetHPx);
      desiredW = Math.max(desiredW, minDim);
      desiredH = Math.max(desiredH, minDim);
    }

    let srcCanvas = await renderPageToCanvas(pdfjsPage, desiredW, desiredH, normRot);
    if (options.auto_trim) {
      srcCanvas = autoTrimCanvas(srcCanvas);
    }

    let detectedBgHex = null;
    let detectedBgRgb = null;
    if (options.bg_mode === "auto") {
      detectedBgRgb = detectEdgeColor(srcCanvas);
      detectedBgHex = rgbToHex(detectedBgRgb);
    }

    const outCanvas = document.createElement("canvas");
    outCanvas.width = targetWPx;
    outCanvas.height = targetHPx;
    const outCtx = outCanvas.getContext("2d", { alpha: false }) || outCanvas.getContext("2d");
    outCtx.imageSmoothingEnabled = true;
    outCtx.imageSmoothingQuality = "high";

    try {
      if (options.mode === "stretch") {
        outCtx.drawImage(srcCanvas, 0, 0, targetWPx, targetHPx);
        return { canvas: outCanvas, detectedBgHex };
      }

      if (options.mode === "cover") {
        const ratio = Math.max(
          targetWPx / Math.max(srcCanvas.width, 1),
          targetHPx / Math.max(srcCanvas.height, 1)
        );
        const drawW = Math.max(targetWPx, Math.round(srcCanvas.width * ratio));
        const drawH = Math.max(targetHPx, Math.round(srcCanvas.height * ratio));
        const offsetX = Math.floor((targetWPx - drawW) / 2);
        const offsetY = Math.floor((targetHPx - drawH) / 2);
        outCtx.fillStyle = "#ffffff";
        outCtx.fillRect(0, 0, targetWPx, targetHPx);
        outCtx.drawImage(srcCanvas, offsetX, offsetY, drawW, drawH);
        return { canvas: outCanvas, detectedBgHex };
      }

      // Default: "contain"
      let bgRgb;
      if (options.bg_mode === "auto") {
        bgRgb = detectedBgRgb || [255, 255, 255];
      } else if (options.bg_mode === "black") {
        bgRgb = [0, 0, 0];
      } else if (options.bg_mode === "custom") {
        bgRgb = parseHexColor(options.bg_color);
      } else {
        bgRgb = [255, 255, 255];
      }

      outCtx.fillStyle = rgbToHex(bgRgb);
      outCtx.fillRect(0, 0, targetWPx, targetHPx);

      const ratio = Math.min(
        targetWPx / Math.max(srcCanvas.width, 1),
        targetHPx / Math.max(srcCanvas.height, 1)
      );
      const drawW = Math.max(1, Math.min(targetWPx, Math.round(srcCanvas.width * ratio)));
      const drawH = Math.max(1, Math.min(targetHPx, Math.round(srcCanvas.height * ratio)));
      const pasteX = Math.floor((targetWPx - drawW) / 2);
      const pasteY = Math.floor((targetHPx - drawH) / 2);
      outCtx.drawImage(srcCanvas, pasteX, pasteY, drawW, drawH);

      return { canvas: outCanvas, detectedBgHex };
    } finally {
      releaseCanvas(srcCanvas);
    }
  }

  async function ensureThumbUrl(fileEntry, pageIndex, rot) {
    const normRot = ((rot % 360) + 360) % 360;
    const key = `${pageIndex}:${normRot}`;
    if (fileEntry.thumbCache.has(key)) {
      return fileEntry.thumbCache.get(key);
    }
    if (fileEntry.thumbPending.has(key)) {
      return fileEntry.thumbPending.get(key);
    }

    const promise = enqueueThumbTask(async () => {
      if (!fileEntry.pdfDoc) return null;
      const maxWidth = 260;
      const pdfjsPage = await fileEntry.pdfDoc.getPage(pageIndex + 1);
      const totalRot = (((pdfjsPage.rotate || 0) + normRot) % 360 + 360) % 360;
      const vp1 = pdfjsPage.getViewport({ scale: 1.0, rotation: totalRot });
      const targetH = Math.max(
        1,
        Math.min(520, Math.round((maxWidth * vp1.height) / Math.max(vp1.width, 1)))
      );
      const canvas = await renderPageToCanvas(pdfjsPage, maxWidth, targetH, normRot);
      try {
        const blob = await canvasToBlob(canvas, "image/jpeg", 0.82);
        const url = URL.createObjectURL(blob);
        fileEntry.thumbCache.set(key, url);
        return url;
      } finally {
        releaseCanvas(canvas);
      }
    }).finally(() => {
      fileEntry.thumbPending.delete(key);
    });

    fileEntry.thumbPending.set(key, promise);
    return promise;
  }

  function applyThumbToImg(imgEl, fileEntry, pageIndex, rot) {
    const normRot = ((rot % 360) + 360) % 360;
    const key = `${pageIndex}:${normRot}`;
    const cached = fileEntry.thumbCache.get(key);
    if (cached) {
      imgEl.src = cached;
      return;
    }
    ensureThumbUrl(fileEntry, pageIndex, normRot)
      .then((url) => {
        if (url && imgEl.isConnected && fileEntry.thumbCache.has(key)) {
          imgEl.src = url;
        }
      })
      .catch(() => {
        /* ignore thumbnail failure on removed file */
      });
  }

  function revokeFileResources(fileEntry) {
    for (const url of fileEntry.thumbCache.values()) {
      URL.revokeObjectURL(url);
    }
    fileEntry.thumbCache.clear();
    fileEntry.thumbPending.clear();
    if (fileEntry.pdfDoc) {
      fileEntry.pdfDoc.destroy().catch(() => {});
      fileEntry.pdfDoc = null;
    }
  }

  function revokeLastDownload() {
    if (state.lastDownloadUrl) {
      URL.revokeObjectURL(state.lastDownloadUrl);
      state.lastDownloadUrl = null;
    }
    state.lastDownloadName = null;
  }

  function renderSession() {
    const sess = state.session;
    const hasFiles = sess.files.length > 0;

    els.emptyState.classList.toggle("hidden", hasFiles);
    els.workspace.classList.toggle("hidden", !hasFiles);
    els.clearAllBtn.classList.toggle("hidden", !hasFiles);
    els.headerSummaryBadge.classList.toggle("hidden", !hasFiles);

    if (!hasFiles) {
      els.filesList.replaceChildren();
      els.refThumbImg.removeAttribute("src");
      syncControlsUI();
      return;
    }

    const { counts, target_size: targetSize, reference } = sess;
    const slideDims = resolveSlideDimensions(targetSize);
    const slideText = `${slideDims.width_mm} × ${slideDims.height_mm} mm`;

    els.headerSummaryBadge.textContent = `${counts.file_count} PDF · ${counts.total_pages} Slides · ${slideDims.label} (${slideText})`;
    els.statTotalSlides.textContent = String(counts.total_pages);
    els.statFileCount.textContent = String(counts.file_count);
    els.statSlidePreset.textContent = slideDims.label;
    els.statSlideDims.textContent = slideText;
    els.statSlidePt.textContent = `${slideDims.width_pt} × ${slideDims.height_pt} pt`;

    els.refSectionEyebrow.textContent =
      state.options.slide_preset === "match_pdf"
        ? "REFERENCE & SLIDE SIZE"
        : "TARGET SLIDE SIZE";

    if (reference) {
      const loc = findPageLocation(reference.file_id, reference.page_index);
      if (loc) {
        const seq = ++state.refThumbSeq;
        const cached = loc.file.thumbCache.get(
          `${loc.page.index}:${loc.page.user_rotation}`
        );
        if (cached) {
          els.refThumbImg.src = cached;
        } else {
          ensureThumbUrl(loc.file, loc.page.index, loc.page.user_rotation)
            .then((url) => {
              if (url && seq === state.refThumbSeq) {
                els.refThumbImg.src = url;
              }
            })
            .catch(() => {});
        }
        els.refFileName.textContent = loc.file.name;
        els.refFileName.title = loc.file.name;
        if (state.options.slide_preset !== "match_pdf") {
          els.refPageLabel.textContent = `Page ${loc.page.index + 1} · ${slideDims.label}`;
          els.refDimsMm.textContent = slideText;
          els.refDimsPt.textContent = `${slideDims.width_pt} × ${slideDims.height_pt} pt (PowerPoint)`;
        } else {
          els.refPageLabel.textContent = `Page ${loc.page.index + 1}`;
          els.refDimsMm.textContent = `${loc.page.width_mm} × ${loc.page.height_mm} mm`;
          els.refDimsPt.textContent = `${loc.page.width_pt} × ${loc.page.height_pt} pt · ${targetSize ? targetSize.orientation : ""}`;
        }
      }
    }

    els.outputModeGroup.classList.toggle("hidden", sess.files.length < 2);

    const frag = document.createDocumentFragment();
    sess.files.forEach((file, fIdx) => {
      const card = document.createElement("article");
      card.className = "file-card";

      const header = document.createElement("div");
      header.className = "file-card-header";

      const titleGroup = document.createElement("div");
      titleGroup.className = "file-title-group";

      const orderBadge = document.createElement("span");
      orderBadge.className = "order-badge";
      orderBadge.textContent = `#${fIdx + 1}`;
      titleGroup.appendChild(orderBadge);

      const hasRefPage = Boolean(reference && reference.file_id === file.file_id);
      if (hasRefPage) {
        const refBadge = document.createElement("span");
        refBadge.className = "ref-file-badge";
        refBadge.textContent = "REFERENCE";
        titleGroup.appendChild(refBadge);
      }

      const nameEl = document.createElement("span");
      nameEl.className = "file-name";
      nameEl.textContent = file.name;
      nameEl.title = file.name;
      titleGroup.appendChild(nameEl);

      const countEl = document.createElement("span");
      countEl.className = "file-meta-count";
      countEl.textContent = `${file.page_count} pages`;
      titleGroup.appendChild(countEl);

      const actions = document.createElement("div");
      actions.className = "file-card-actions";

      const upBtn = document.createElement("button");
      upBtn.type = "button";
      upBtn.className = "btn btn-xs btn-ghost";
      upBtn.textContent = "↑";
      upBtn.title = "Move up";
      upBtn.disabled = fIdx === 0 || state.processing;
      upBtn.addEventListener("click", () => moveFile(fIdx, -1));

      const downBtn = document.createElement("button");
      downBtn.type = "button";
      downBtn.className = "btn btn-xs btn-ghost";
      downBtn.textContent = "↓";
      downBtn.title = "Move down";
      downBtn.disabled = fIdx === sess.files.length - 1 || state.processing;
      downBtn.addEventListener("click", () => moveFile(fIdx, 1));

      const removeBtn = document.createElement("button");
      removeBtn.type = "button";
      removeBtn.className = "btn btn-xs btn-danger-ghost";
      removeBtn.textContent = "Remove";
      removeBtn.disabled = state.processing;
      removeBtn.addEventListener("click", () => removeFile(file.file_id));

      if (sess.files.length > 1) {
        actions.appendChild(upBtn);
        actions.appendChild(downBtn);
      }
      actions.appendChild(removeBtn);

      header.appendChild(titleGroup);
      header.appendChild(actions);
      card.appendChild(header);

      const grid = document.createElement("div");
      grid.className = "pages-grid";

      const isExpanded = state.expandedFiles.has(file.file_id);
      const visiblePages = isExpanded
        ? file.pages
        : file.pages.slice(0, INITIAL_PAGE_LIMIT);

      visiblePages.forEach((page) => {
        const pCard = document.createElement("div");
        pCard.className = `page-card${page.is_reference ? " is-ref" : ""}`;

        const thumbBox = document.createElement("div");
        thumbBox.className = "page-thumb-box";
        thumbBox.title = "Open slide preview";
        thumbBox.addEventListener("click", () => openModal(file.file_id, page.index));

        const img = document.createElement("img");
        img.alt = `${file.name} Page ${page.index + 1}`;
        thumbBox.appendChild(img);
        applyThumbToImg(img, file, page.index, page.user_rotation);

        if (page.user_rotation !== 0) {
          const rotPill = document.createElement("span");
          rotPill.className = "rot-pill";
          rotPill.textContent = `${page.user_rotation}°`;
          thumbBox.appendChild(rotPill);
        }

        const infoRow = document.createElement("div");
        infoRow.className = "page-info-row";

        const pNum = document.createElement("span");
        pNum.className = "page-num";
        pNum.textContent = `Page ${page.index + 1}`;

        const pDims = document.createElement("span");
        pDims.className = "page-dims";
        pDims.textContent = `${page.width_mm}×${page.height_mm} mm`;

        infoRow.appendChild(pNum);
        infoRow.appendChild(pDims);

        const badge = document.createElement("span");
        if (page.is_reference) {
          badge.className = "status-badge status-ref";
          badge.textContent = "★ Reference";
        } else if (state.options.slide_preset === "match_pdf" && page.matches_target) {
          badge.className = "status-badge status-match";
          badge.textContent = "✓ Exact Slide Size";
        } else {
          badge.className = "status-badge status-slide";
          badge.textContent = "▣ Slide Output";
        }

        const pActions = document.createElement("div");
        pActions.className = "page-actions";

        const previewBtn = document.createElement("button");
        previewBtn.type = "button";
        previewBtn.className = "btn btn-xs btn-secondary";
        previewBtn.textContent = "Preview";
        previewBtn.addEventListener("click", () => openModal(file.file_id, page.index));

        const rotateBtn = document.createElement("button");
        rotateBtn.type = "button";
        rotateBtn.className = "btn btn-xs btn-ghost";
        rotateBtn.textContent = "↻ 90°";
        rotateBtn.title = "Rotate page 90° clockwise";
        rotateBtn.disabled = state.processing;
        rotateBtn.addEventListener("click", () => rotatePage(file.file_id, page.index, 90));

        pActions.appendChild(previewBtn);
        pActions.appendChild(rotateBtn);

        if (!page.is_reference) {
          const setRefBtn = document.createElement("button");
          setRefBtn.type = "button";
          setRefBtn.className = "btn btn-xs btn-ghost";
          setRefBtn.textContent = "Set Reference";
          setRefBtn.disabled = state.processing;
          setRefBtn.addEventListener("click", () => setReference(file.file_id, page.index));
          pActions.appendChild(setRefBtn);
        }

        pCard.appendChild(thumbBox);
        pCard.appendChild(infoRow);
        pCard.appendChild(badge);
        pCard.appendChild(pActions);
        grid.appendChild(pCard);
      });

      card.appendChild(grid);

      if (!isExpanded && file.pages.length > INITIAL_PAGE_LIMIT) {
        const showMoreBar = document.createElement("div");
        showMoreBar.className = "show-more-bar";
        const showMoreBtn = document.createElement("button");
        showMoreBtn.type = "button";
        showMoreBtn.className = "btn btn-sm btn-secondary";
        showMoreBtn.textContent = `Show all pages (${file.pages.length})`;
        showMoreBtn.addEventListener("click", () => {
          state.expandedFiles.add(file.file_id);
          renderSession();
        });
        showMoreBar.appendChild(showMoreBtn);
        card.appendChild(showMoreBar);
      }

      frag.appendChild(card);
    });

    els.filesList.replaceChildren(frag);
    syncControlsUI();
  }

  function syncControlsUI() {
    const opts = state.options;

    document.querySelectorAll("[data-slide-preset]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.slidePreset === opts.slide_preset);
    });

    document.querySelectorAll("[data-modal-preset]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.modalPreset === opts.slide_preset);
    });

    document.querySelectorAll("[data-mode]").forEach((btn) => {
      const active = btn.dataset.mode === opts.mode;
      btn.classList.toggle("active", active);
      btn.setAttribute("aria-pressed", String(active));
    });

    document.querySelectorAll("[data-modal-mode]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.modalMode === opts.mode);
    });

    const showBg = opts.mode === "contain";
    els.bgControlGroup.classList.toggle("hidden", !showBg);
    els.modalBgGroup.classList.toggle("hidden", !showBg);

    document.querySelectorAll("[data-bg]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.bg === opts.bg_mode);
    });

    document.querySelectorAll("[data-modal-bg]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.modalBg === opts.bg_mode);
    });

    const isCustomBg = showBg && opts.bg_mode === "custom";
    els.customBgRow.classList.toggle("hidden", !isCustomBg);
    els.modalBgColorPicker.classList.toggle("hidden", !isCustomBg);

    els.bgColorPicker.value = opts.bg_color;
    els.bgColorHex.textContent = opts.bg_color.toLowerCase();
    els.modalBgColorPicker.value = opts.bg_color;

    document.querySelectorAll("[data-dpi]").forEach((btn) => {
      btn.classList.toggle("active", Number(btn.dataset.dpi) === opts.dpi);
    });

    document.querySelectorAll("[data-format]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.format === opts.image_format);
    });

    document.querySelectorAll("[data-output]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.output === opts.output_mode);
    });

    els.optLockImages.checked = opts.lock_images;
    els.optAutoTrim.checked = opts.auto_trim;
    els.modalAutoTrim.checked = opts.auto_trim;

    const busy = state.uploading || state.processing;
    els.processBtn.disabled = busy || state.session.files.length === 0;
  }

  async function uploadPdfFiles(fileList) {
    const incoming = Array.from(fileList || []);
    if (!incoming.length || state.processing) return;

    if (!window.pdfjsLib || !window.PptxGenJS || !window.JSZip) {
      showAlert("Required PDF/PowerPoint libraries failed to load. Please refresh the page.");
      return;
    }

    hideAlert();
    state.uploading = true;
    syncControlsUI();

    try {
      for (const fileObj of incoming) {
        if (state.session.files.length >= MAX_FILES_PER_SESSION) {
          throw new Error(
            `Maximum limit of ${MAX_FILES_PER_SESSION} PDFs reached.`
          );
        }

        if (fileObj.size > MAX_FILE_BYTES) {
          throw new Error(
            `${fileObj.name} exceeds the 150 MB file size limit.`
          );
        }

        const safeName = sanitizeFilename(fileObj.name, "document", ".pdf");
        const buf = await fileObj.arrayBuffer();
        const bytes = new Uint8Array(buf);

        const hasPdfName = String(fileObj.name || "").toLowerCase().endsWith(".pdf");
        if (!hasPdfName && !isPdfBytes(bytes)) {
          throw new Error(`Invalid PDF file: ${fileObj.name}`);
        }
        if (!isPdfBytes(bytes)) {
          throw new Error(`Invalid or corrupted PDF file: ${safeName}`);
        }

        let pdfDoc;
        try {
          pdfDoc = await window.pdfjsLib.getDocument({
            data: bytes.slice(),
            isEvalSupported: false,
          }).promise;
        } catch (err) {
          if (err && err.name === "PasswordException") {
            throw new Error(
              `This PDF is password-protected (${safeName}). Please upload an unlocked PDF.`
            );
          }
          throw new Error(`Could not read PDF file (${safeName}).`);
        }

        if (!pdfDoc || pdfDoc.numPages === 0) {
          if (pdfDoc) await pdfDoc.destroy().catch(() => {});
          throw new Error(`The PDF file is empty (${safeName}).`);
        }
        if (pdfDoc.numPages > MAX_PAGES_PER_PDF) {
          await pdfDoc.destroy().catch(() => {});
          throw new Error(
            `${safeName} exceeds the maximum limit of ${MAX_PAGES_PER_PDF} pages.`
          );
        }

        const pages = [];
        for (let i = 0; i < pdfDoc.numPages; i++) {
          const pdfjsPage = await pdfDoc.getPage(i + 1);
          const vp = pdfjsPage.getViewport({ scale: 1.0 });
          const wPt = Number(vp.width) || 1;
          const hPt = Number(vp.height) || 1;
          pages.push({
            index: i,
            raw_width_pt: wPt,
            raw_height_pt: hPt,
            raw_eff_w_pt: wPt,
            raw_eff_h_pt: hPt,
            width_pt: roundPt(wPt),
            height_pt: roundPt(hPt),
            width_mm: roundMm(wPt),
            height_mm: roundMm(hPt),
            pdf_rotation: pdfjsPage.rotate || 0,
            user_rotation: 0,
            is_reference: false,
            matches_target: true,
          });
        }

        state.session.files.push({
          file_id: nextId(),
          name: safeName,
          pdfDoc,
          page_count: pages.length,
          pages,
          thumbCache: new Map(),
          thumbPending: new Map(),
        });
      }

      recomputeSessionMetadata();
      renderSession();
    } catch (err) {
      showAlert(err.message || "Failed to load PDF.");
    } finally {
      state.uploading = false;
      els.fileInput.value = "";
      syncControlsUI();
    }
  }

  function moveFile(index, direction) {
    if (state.processing) return;
    const files = state.session.files;
    const targetIdx = index + direction;
    if (targetIdx < 0 || targetIdx >= files.length) return;

    const tmp = files[index];
    files[index] = files[targetIdx];
    files[targetIdx] = tmp;

    state.session.reference = { file_id: files[0].file_id, page_index: 0 };
    recomputeSessionMetadata();
    renderSession();
    if (state.modal.open) {
      refreshModalImages();
    }
  }

  async function setReference(fileId, pageIndex) {
    if (state.processing) return;
    const loc = findPageLocation(fileId, pageIndex);
    if (!loc) return;
    state.session.reference = { file_id: fileId, page_index: pageIndex };
    recomputeSessionMetadata();
    renderSession();
    if (state.modal.open) {
      await refreshModalImages();
    }
  }

  async function rotatePage(fileId, pageIndex, delta) {
    if (state.processing) return;
    const loc = findPageLocation(fileId, pageIndex);
    if (!loc) return;
    loc.page.user_rotation = (((loc.page.user_rotation + delta) % 360) + 360) % 360;
    recomputeSessionMetadata();
    renderSession();
    if (
      state.modal.open &&
      state.modal.fileId === fileId &&
      state.modal.pageIndex === pageIndex
    ) {
      await refreshModalImages();
    }
  }

  function removeFile(fileId) {
    if (state.processing) return;
    const idx = state.session.files.findIndex((f) => f.file_id === fileId);
    if (idx === -1) return;
    const [removed] = state.session.files.splice(idx, 1);
    revokeFileResources(removed);
    state.expandedFiles.delete(fileId);

    if (state.modal.open && state.modal.fileId === fileId) {
      closeModal();
    }
    recomputeSessionMetadata();
    renderSession();
  }

  function clearAllFiles() {
    if (state.processing) return;
    hideAlert();
    closeModal();
    for (const file of state.session.files) {
      revokeFileResources(file);
    }
    state.session.files = [];
    state.expandedFiles.clear();
    revokeLastDownload();
    els.jobPanel.classList.add("hidden");
    recomputeSessionMetadata();
    renderSession();
  }

  function revokeModalUrls() {
    if (state.modal.beforeUrl) {
      URL.revokeObjectURL(state.modal.beforeUrl);
      state.modal.beforeUrl = null;
    }
    if (state.modal.afterUrl) {
      URL.revokeObjectURL(state.modal.afterUrl);
      state.modal.afterUrl = null;
    }
  }

  async function openModal(fileId, pageIndex) {
    state.modal.open = true;
    state.modal.fileId = fileId;
    state.modal.pageIndex = pageIndex;
    els.previewModal.classList.remove("hidden");
    syncControlsUI();
    await refreshModalImages();
  }

  function closeModal() {
    state.modal.open = false;
    state.modal.requestSeq += 1;
    els.previewModal.classList.add("hidden");
    revokeModalUrls();
    els.compareBeforeImg.removeAttribute("src");
    els.compareAfterImg.removeAttribute("src");
  }

  async function refreshModalImages() {
    if (!state.modal.open) return;

    const { fileId, pageIndex } = state.modal;
    const loc = findPageLocation(fileId, pageIndex);
    if (!loc || !loc.file.pdfDoc) {
      closeModal();
      return;
    }

    const flat = getFlatPagesList();
    const flatIdx = flat.findIndex(
      (item) => item.fileId === fileId && item.page.index === pageIndex
    );
    els.modalPrevBtn.disabled = flatIdx <= 0;
    els.modalNextBtn.disabled = flatIdx < 0 || flatIdx >= flat.length - 1;

    const slideDims = resolveSlideDimensions(state.session.target_size);
    els.modalTitle.textContent = `${loc.file.name} — Page ${pageIndex + 1}`;
    els.modalSubtitle.textContent = `PowerPoint Slide Preview (${slideDims.label})`;
    els.compareBeforeDims.textContent = `${loc.page.width_mm} × ${loc.page.height_mm} mm (${loc.page.width_pt}×${loc.page.height_pt} pt)`;

    const seq = ++state.modal.requestSeq;
    els.compareLoading.classList.remove("hidden");
    els.detectedBgBadge.classList.add("hidden");

    try {
      const pdfjsPage = await loc.file.pdfDoc.getPage(pageIndex + 1);
      if (seq !== state.modal.requestSeq) return;

      const beforeScale = 900 / Math.max(loc.page.raw_width_pt, loc.page.raw_height_pt, 1);
      const beforeCanvas = await renderPageToCanvas(
        pdfjsPage,
        Math.max(1, Math.round(loc.page.raw_width_pt * beforeScale)),
        Math.max(1, Math.round(loc.page.raw_height_pt * beforeScale)),
        0
      );
      let beforeBlob;
      try {
        beforeBlob = await canvasToBlob(beforeCanvas, "image/jpeg", 0.88);
      } finally {
        releaseCanvas(beforeCanvas);
      }
      if (seq !== state.modal.requestSeq) return;

      const { canvas: afterCanvas, detectedBgHex } = await composeSlideCanvas(
        pdfjsPage,
        slideDims.raw_width_pt,
        slideDims.raw_height_pt,
        state.options,
        loc.page.user_rotation,
        900
      );
      let afterBlob;
      try {
        afterBlob = await canvasToBlob(afterCanvas, "image/jpeg", 0.9);
      } finally {
        releaseCanvas(afterCanvas);
      }
      if (seq !== state.modal.requestSeq) return;

      revokeModalUrls();
      state.modal.beforeUrl = URL.createObjectURL(beforeBlob);
      state.modal.afterUrl = URL.createObjectURL(afterBlob);

      els.compareBeforeImg.src = state.modal.beforeUrl;
      els.compareAfterImg.src = state.modal.afterUrl;
      els.compareAfterDims.textContent = `${slideDims.width_mm} × ${slideDims.height_mm} mm`;

      if (
        detectedBgHex &&
        HEX_COLOR_RE.test(detectedBgHex) &&
        state.options.mode === "contain" &&
        state.options.bg_mode === "auto"
      ) {
        els.detectedBgSwatch.style.backgroundColor = detectedBgHex;
        els.detectedBgHex.textContent = `Edge: ${detectedBgHex}`;
        els.detectedBgBadge.classList.remove("hidden");
      }
    } catch (err) {
      if (seq === state.modal.requestSeq) {
        showAlert(err.message || "Error loading preview.");
      }
    } finally {
      if (seq === state.modal.requestSeq) {
        els.compareLoading.classList.add("hidden");
      }
    }
  }

  function stepModalPage(delta) {
    const flat = getFlatPagesList();
    if (!flat.length) return;
    const idx = flat.findIndex(
      (item) =>
        item.fileId === state.modal.fileId &&
        item.page.index === state.modal.pageIndex
    );
    const nextIdx = idx + delta;
    if (nextIdx >= 0 && nextIdx < flat.length) {
      openModal(flat[nextIdx].fileId, flat[nextIdx].page.index);
    }
  }

  function openQuickPreview() {
    const flat = getFlatPagesList();
    if (!flat.length) return;
    openModal(flat[0].fileId, flat[0].page.index);
  }

  function triggerBlobDownload(blob, filename) {
    revokeLastDownload();
    const url = URL.createObjectURL(blob);
    state.lastDownloadUrl = url;
    state.lastDownloadName = filename;

    els.reDownloadLink.href = url;
    els.reDownloadLink.download = filename;

    const link = document.createElement("a");
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    link.remove();
  }

  async function lockSlideImagesInPptx(pptxArrayBuffer) {
    const zip = await window.JSZip.loadAsync(pptxArrayBuffer);
    const parser = new DOMParser();
    const serializer = new XMLSerializer();

    const slideNames = Object.keys(zip.files).filter((name) =>
      /^ppt\/slides\/slide\d+\.xml$/i.test(name)
    );

    for (const name of slideNames) {
      const xmlStr = await zip.files[name].async("string");
      const doc = parser.parseFromString(xmlStr, "application/xml");
      if (doc.getElementsByTagName("parsererror").length > 0) {
        continue;
      }

      const cNvPicPrList = doc.getElementsByTagNameNS("*", "cNvPicPr");
      for (let i = 0; i < cNvPicPrList.length; i++) {
        const cNvPicPr = cNvPicPrList[i];
        let picLocks = cNvPicPr.getElementsByTagNameNS(DRAWING_NS, "picLocks")[0];
        if (!picLocks) {
          picLocks = doc.createElementNS(DRAWING_NS, "a:picLocks");
          cNvPicPr.insertBefore(picLocks, cNvPicPr.firstChild);
        }
        picLocks.setAttribute("noMove", "1");
        picLocks.setAttribute("noResize", "1");
        picLocks.setAttribute("noRot", "1");
        picLocks.setAttribute("noChangeAspect", "1");
      }

      const updatedXml = serializer.serializeToString(doc);
      zip.file(name, updatedXml);
    }

    return await zip.generateAsync({
      type: "arraybuffer",
      compression: "DEFLATE",
    });
  }

  function createPresentationForSize(slideWPt, slideHPt) {
    const pptx = new window.PptxGenJS();
    const wIn = slideWPt / PT_PER_INCH;
    const hIn = slideHPt / PT_PER_INCH;
    pptx.defineLayout({ name: "CUSTOM", width: wIn, height: hIn });
    pptx.layout = "CUSTOM";
    pptx.author = "PDF to PowerPoint Visual Converter";
    pptx.company = "Local In-Browser Studio";
    return { pptx, wIn, hIn };
  }

  async function appendFileToPresentation(fileEntry, pptx, wIn, hIn, slideWPt, slideHPt, onSlideDone) {
    const opts = state.options;
    const isPng = opts.image_format === "png";
    const mime = isPng ? "image/png" : "image/jpeg";
    const quality = isPng ? undefined : opts.jpeg_quality / 100;

    for (const page of fileEntry.pages) {
      const pdfjsPage = await fileEntry.pdfDoc.getPage(page.index + 1);
      const { canvas } = await composeSlideCanvas(
        pdfjsPage,
        slideWPt,
        slideHPt,
        opts,
        page.user_rotation,
        null
      );

      let dataUrl;
      try {
        dataUrl = isPng
          ? canvas.toDataURL(mime)
          : canvas.toDataURL(mime, quality);
      } finally {
        releaseCanvas(canvas);
      }

      const slide = pptx.addSlide();
      slide.addImage({
        data: dataUrl,
        x: 0,
        y: 0,
        w: wIn,
        h: hIn,
      });

      onSlideDone(fileEntry.name, page.index + 1);
      await yieldFrame();
    }
  }

  async function finalizePresentationBytes(pptx) {
    let buf = await pptx.write({ outputType: "arraybuffer" });
    if (state.options.lock_images) {
      buf = await lockSlideImagesInPptx(buf);
    }
    return buf;
  }

  async function startConvert() {
    const files = state.session.files;
    if (!files.length || state.processing || state.uploading) return;
    hideAlert();

    const slideDims = resolveSlideDimensions(state.session.target_size);
    const slideWPt = slideDims.raw_width_pt;
    const slideHPt = slideDims.raw_height_pt;

    state.processing = true;
    syncControlsUI();

    els.jobPanel.classList.remove("hidden");
    els.jobDoneActions.classList.add("hidden");
    els.jobStatusText.textContent = "Starting PowerPoint build...";
    els.jobPercent.textContent = "0%";
    els.jobProgressBar.style.width = "0%";
    els.jobDetailText.textContent = "";

    const totalSlides = Math.max(state.session.counts.total_pages, 1);
    let doneSlides = 0;

    const updateProgress = (fileName, pageNum) => {
      doneSlides += 1;
      const pct = Math.round((doneSlides / totalSlides) * 100);
      els.jobPercent.textContent = `${pct}%`;
      els.jobProgressBar.style.width = `${pct}%`;
      els.jobStatusText.textContent = "Converting pages to visual PowerPoint slides...";
      els.jobDetailText.textContent = `${fileName} — Slide ${doneSlides}/${totalSlides} (Page ${pageNum})`;
    };

    try {
      let outBlob;
      let outFilename;

      if (files.length === 1 || state.options.output_mode === "merged") {
        const { pptx, wIn, hIn } = createPresentationForSize(slideWPt, slideHPt);
        for (const fileEntry of files) {
          await appendFileToPresentation(
            fileEntry,
            pptx,
            wIn,
            hIn,
            slideWPt,
            slideHPt,
            updateProgress
          );
        }
        els.jobStatusText.textContent = state.options.lock_images
          ? "Finalizing & locking slide images..."
          : "Saving PowerPoint presentation...";
        await yieldFrame();
        const pptxBuf = await finalizePresentationBytes(pptx);
        outBlob = new Blob([pptxBuf], { type: PPTX_MIME });
        outFilename =
          files.length === 1
            ? sanitizeFilename(files[0].name, "presentation", ".pptx")
            : "presentation_merged.pptx";
      } else {
        const zip = new window.JSZip();
        const usedNames = new Set();

        for (let idx = 0; idx < files.length; idx++) {
          const fileEntry = files[idx];
          const { pptx, wIn, hIn } = createPresentationForSize(slideWPt, slideHPt);
          await appendFileToPresentation(
            fileEntry,
            pptx,
            wIn,
            hIn,
            slideWPt,
            slideHPt,
            updateProgress
          );
          const pptxBuf = await finalizePresentationBytes(pptx);
          let arcName = sanitizeFilename(
            `${idx + 1}_${fileEntry.name}`,
            `presentation_${idx + 1}`,
            ".pptx"
          );
          let suffix = 2;
          while (usedNames.has(arcName)) {
            arcName = sanitizeFilename(
              `${idx + 1}_${suffix}_${fileEntry.name}`,
              `presentation_${idx + 1}_${suffix}`,
              ".pptx"
            );
            suffix += 1;
          }
          usedNames.add(arcName);
          zip.file(arcName, pptxBuf);
        }

        els.jobStatusText.textContent = "Packaging ZIP archive...";
        await yieldFrame();
        outBlob = await zip.generateAsync({
          type: "blob",
          compression: "DEFLATE",
        });
        outFilename = "presentations_pptx.zip";
      }

      els.jobPercent.textContent = "100%";
      els.jobProgressBar.style.width = "100%";
      els.jobStatusText.textContent = "PowerPoint Ready!";
      els.jobDetailText.textContent = `${doneSlides} slides created · ${slideDims.width_mm} × ${slideDims.height_mm} mm`;
      els.jobDoneActions.classList.remove("hidden");

      triggerBlobDownload(outBlob, outFilename);
    } catch (err) {
      els.jobStatusText.textContent = "Error";
      showAlert(err.message || "PowerPoint conversion failed.");
    } finally {
      state.processing = false;
      renderSession();
      syncControlsUI();
    }
  }

  function wireDropzone(el) {
    el.addEventListener("click", () => {
      if (!state.uploading && !state.processing) els.fileInput.click();
    });

    el.addEventListener("dragover", (e) => {
      e.preventDefault();
      el.classList.add("drag-over");
    });

    el.addEventListener("dragleave", () => {
      el.classList.remove("drag-over");
    });

    el.addEventListener("drop", (e) => {
      e.preventDefault();
      el.classList.remove("drag-over");
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
        uploadPdfFiles(e.dataTransfer.files);
      }
    });

    el.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        if (!state.uploading && !state.processing) els.fileInput.click();
      }
    });
  }

  function bindEvents() {
    wireDropzone(els.mainDropzone);
    wireDropzone(els.miniDropzone);

    els.pickFilesBtn.addEventListener("click", (e) => {
      e.stopPropagation();
      if (!state.uploading && !state.processing) els.fileInput.click();
    });

    els.fileInput.addEventListener("change", () => {
      if (els.fileInput.files && els.fileInput.files.length) {
        uploadPdfFiles(els.fileInput.files);
      }
    });

    els.alertClose.addEventListener("click", hideAlert);
    els.clearAllBtn.addEventListener("click", clearAllFiles);
    els.quickPreviewBtn.addEventListener("click", openQuickPreview);
    els.processBtn.addEventListener("click", startConvert);

    document.querySelectorAll("[data-slide-preset]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.options.slide_preset = btn.dataset.slidePreset;
        renderSession();
      });
    });

    document.querySelectorAll("[data-modal-preset]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.options.slide_preset = btn.dataset.modalPreset;
        renderSession();
        refreshModalImages();
      });
    });

    document.querySelectorAll("[data-mode]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.options.mode = btn.dataset.mode;
        syncControlsUI();
      });
    });

    document.querySelectorAll("[data-modal-mode]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.options.mode = btn.dataset.modalMode;
        syncControlsUI();
        refreshModalImages();
      });
    });

    document.querySelectorAll("[data-bg]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.options.bg_mode = btn.dataset.bg;
        syncControlsUI();
      });
    });

    document.querySelectorAll("[data-modal-bg]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.options.bg_mode = btn.dataset.modalBg;
        syncControlsUI();
        refreshModalImages();
      });
    });

    els.bgColorPicker.addEventListener("input", () => {
      state.options.bg_color = els.bgColorPicker.value;
      syncControlsUI();
    });

    els.modalBgColorPicker.addEventListener("input", () => {
      state.options.bg_color = els.modalBgColorPicker.value;
      syncControlsUI();
      refreshModalImages();
    });

    document.querySelectorAll("[data-dpi]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.options.dpi = Number(btn.dataset.dpi);
        syncControlsUI();
      });
    });

    document.querySelectorAll("[data-format]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.options.image_format = btn.dataset.format;
        syncControlsUI();
      });
    });

    document.querySelectorAll("[data-output]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.options.output_mode = btn.dataset.output;
        syncControlsUI();
      });
    });

    els.optLockImages.addEventListener("change", () => {
      state.options.lock_images = els.optLockImages.checked;
    });

    els.optAutoTrim.addEventListener("change", () => {
      state.options.auto_trim = els.optAutoTrim.checked;
      syncControlsUI();
    });

    els.modalAutoTrim.addEventListener("change", () => {
      state.options.auto_trim = els.modalAutoTrim.checked;
      syncControlsUI();
      refreshModalImages();
    });

    els.modalCloseBtn.addEventListener("click", closeModal);
    els.modalPrevBtn.addEventListener("click", () => stepModalPage(-1));
    els.modalNextBtn.addEventListener("click", () => stepModalPage(1));
    els.modalRotateBtn.addEventListener("click", () => {
      if (state.modal.open) {
        rotatePage(state.modal.fileId, state.modal.pageIndex, 90);
      }
    });

    els.previewModal.addEventListener("click", (e) => {
      if (e.target === els.previewModal) {
        closeModal();
      }
    });

    document.addEventListener("keydown", (e) => {
      if (!state.modal.open) return;
      const tag = document.activeElement ? document.activeElement.tagName : "";
      if (tag === "INPUT" || tag === "TEXTAREA") return;

      if (e.key === "Escape") {
        closeModal();
      } else if (e.key === "ArrowLeft") {
        e.preventDefault();
        stepModalPage(-1);
      } else if (e.key === "ArrowRight") {
        e.preventDefault();
        stepModalPage(1);
      }
    });

    window.addEventListener("dragover", (e) => e.preventDefault());
    window.addEventListener("drop", (e) => {
      if (!e.target.closest("#main-dropzone") && !e.target.closest("#mini-dropzone")) {
        e.preventDefault();
      }
    });
  }

  bindEvents();
  syncControlsUI();
})();
