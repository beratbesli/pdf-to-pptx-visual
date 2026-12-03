(() => {
  "use strict";

  const INITIAL_PAGE_LIMIT = 24;
  const PT_PER_INCH = 72.0;
  const MM_PER_INCH = 25.4;
  const PPTX_MIN_SIDE_PT = 72.0;
  const PPTX_MAX_SIDE_PT = 4000.0;
  const HEX_COLOR_RE = /^#[0-9a-fA-F]{6}$/;

  const SLIDE_PRESETS = {
    match_pdf: { label: "Match PDF" },
    "16:9": { w: 960.0, h: 540.0, label: "16:9 Wide" },
    "4:3": { w: 720.0, h: 540.0, label: "4:3 Classic" },
    a4_landscape: { w: 841.89, h: 595.28, label: "A4 Landscape" },
    a4_portrait: { w: 595.28, h: 841.89, label: "A4 Portrait" },
  };

  const state = {
    sessionId: null,
    session: null,
    uploading: false,
    processing: false,
    pollTimer: null,
    lastCompletedJobId: null,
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

  async function apiJson(url, options = {}) {
    const resp = await fetch(url, options);
    let data = null;
    try {
      data = await resp.json();
    } catch (_err) {
      data = null;
    }
    if (!resp.ok) {
      const detail = data && data.detail ? data.detail : `Request failed (${resp.status})`;
      throw new Error(detail);
    }
    return data;
  }

  async function ensureSession() {
    if (state.sessionId) return state.sessionId;
    const data = await apiJson("/api/sessions", { method: "POST" });
    state.sessionId = data.session_id;
    return state.sessionId;
  }

  function thumbUrl(fileId, pageIndex, rot) {
    return `/api/sessions/${state.sessionId}/files/${fileId}/pages/${pageIndex}/thumb?rot=${rot}`;
  }

  function resolveSlideDimensions(targetSize) {
    const presetKey = state.options.slide_preset;
    const preset = SLIDE_PRESETS[presetKey];
    let wPt = targetSize ? targetSize.width_pt : 960.0;
    let hPt = targetSize ? targetSize.height_pt : 540.0;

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

    const roundPt = (v) => Math.round(v * 100) / 100;
    const roundMm = (v) => Math.round((v * MM_PER_INCH / PT_PER_INCH) * 10) / 10;
    return {
      width_pt: roundPt(wPt),
      height_pt: roundPt(hPt),
      width_mm: roundMm(wPt),
      height_mm: roundMm(hPt),
      label: preset ? preset.label : "Match PDF",
    };
  }

  function findPageLocation(fileId, pageIndex) {
    if (!state.session) return null;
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
    if (!state.session) return [];
    const items = [];
    for (const file of state.session.files) {
      for (const page of file.pages) {
        items.push({ fileId: file.file_id, fileName: file.name, page });
      }
    }
    return items;
  }

  function renderSession() {
    const sess = state.session;
    const hasFiles = Boolean(sess && sess.files && sess.files.length > 0);

    els.emptyState.classList.toggle("hidden", hasFiles);
    els.workspace.classList.toggle("hidden", !hasFiles);
    els.clearAllBtn.classList.toggle("hidden", !hasFiles);
    els.headerSummaryBadge.classList.toggle("hidden", !hasFiles);

    if (!hasFiles) {
      els.filesList.innerHTML = "";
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
        els.refThumbImg.src = thumbUrl(
          loc.file.file_id,
          loc.page.index,
          loc.page.user_rotation
        );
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

    els.filesList.innerHTML = "";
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
        img.loading = "lazy";
        img.alt = `${file.name} Page ${page.index + 1}`;
        img.src = thumbUrl(file.file_id, page.index, page.user_rotation);
        thumbBox.appendChild(img);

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

      els.filesList.appendChild(card);
    });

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
    els.processBtn.disabled = busy || !state.session || state.session.files.length === 0;
  }

  async function uploadPdfFiles(fileList) {
    const files = Array.from(fileList || []);
    if (!files.length) return;

    hideAlert();
    state.uploading = true;
    syncControlsUI();

    try {
      await ensureSession();
      const formData = new FormData();
      files.forEach((f) => formData.append("files", f));

      state.session = await apiJson(`/api/sessions/${state.sessionId}/files`, {
        method: "POST",
        body: formData,
      });
      renderSession();
    } catch (err) {
      showAlert(err.message || "Failed to upload PDF.");
    } finally {
      state.uploading = false;
      els.fileInput.value = "";
      syncControlsUI();
    }
  }

  async function moveFile(index, direction) {
    if (!state.session) return;
    const files = state.session.files;
    const targetIdx = index + direction;
    if (targetIdx < 0 || targetIdx >= files.length) return;

    const ids = files.map((f) => f.file_id);
    const tmp = ids[index];
    ids[index] = ids[targetIdx];
    ids[targetIdx] = tmp;

    try {
      hideAlert();
      state.session = await apiJson(`/api/sessions/${state.sessionId}/reorder`, {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ file_ids: ids, sync_reference_to_first: true }),
      });
      renderSession();
    } catch (err) {
      showAlert(err.message);
    }
  }

  async function setReference(fileId, pageIndex) {
    try {
      hideAlert();
      state.session = await apiJson(`/api/sessions/${state.sessionId}/reference`, {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ file_id: fileId, page_index: pageIndex }),
      });
      renderSession();
      if (state.modal.open) {
        await refreshModalImages();
      }
    } catch (err) {
      showAlert(err.message);
    }
  }

  async function rotatePage(fileId, pageIndex, delta) {
    try {
      hideAlert();
      state.session = await apiJson(
        `/api/sessions/${state.sessionId}/files/${fileId}/pages/${pageIndex}/rotate`,
        {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ delta }),
        }
      );
      renderSession();
      if (
        state.modal.open &&
        state.modal.fileId === fileId &&
        state.modal.pageIndex === pageIndex
      ) {
        await refreshModalImages();
      }
    } catch (err) {
      showAlert(err.message);
    }
  }

  async function removeFile(fileId) {
    try {
      hideAlert();
      state.expandedFiles.delete(fileId);
      state.session = await apiJson(`/api/sessions/${state.sessionId}/files/${fileId}`, {
        method: "DELETE",
      });
      if (state.modal.open && state.modal.fileId === fileId) {
        closeModal();
      }
      renderSession();
    } catch (err) {
      showAlert(err.message);
    }
  }

  async function clearAllFiles() {
    if (!state.sessionId) return;
    try {
      hideAlert();
      state.expandedFiles.clear();
      state.session = await apiJson(`/api/sessions/${state.sessionId}/files`, {
        method: "DELETE",
      });
      els.jobPanel.classList.add("hidden");
      closeModal();
      renderSession();
    } catch (err) {
      showAlert(err.message);
    }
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
    els.previewModal.classList.add("hidden");
    revokeModalUrls();
    els.compareBeforeImg.removeAttribute("src");
    els.compareAfterImg.removeAttribute("src");
  }

  async function refreshModalImages() {
    if (!state.modal.open || !state.session) return;

    const { fileId, pageIndex } = state.modal;
    const loc = findPageLocation(fileId, pageIndex);
    if (!loc) {
      closeModal();
      return;
    }

    const flat = getFlatPagesList();
    const flatIdx = flat.findIndex(
      (item) => item.fileId === fileId && item.page.index === pageIndex
    );
    els.modalPrevBtn.disabled = flatIdx <= 0;
    els.modalNextBtn.disabled = flatIdx < 0 || flatIdx >= flat.length - 1;

    const presetLabel =
      SLIDE_PRESETS[state.options.slide_preset]?.label || "Match PDF";
    els.modalTitle.textContent = `${loc.file.name} — Page ${pageIndex + 1}`;
    els.modalSubtitle.textContent = `PowerPoint Slide Preview (${presetLabel})`;
    els.compareBeforeDims.textContent = `${loc.page.width_mm} × ${loc.page.height_mm} mm (${loc.page.width_pt}×${loc.page.height_pt} pt)`;

    const seq = ++state.modal.requestSeq;
    els.compareLoading.classList.remove("hidden");
    els.detectedBgBadge.classList.add("hidden");

    const paramsCommon = new URLSearchParams({
      slide_preset: state.options.slide_preset,
      mode: state.options.mode,
      bg_mode: state.options.bg_mode,
      bg_color: state.options.bg_color,
      auto_trim: String(state.options.auto_trim),
      rot: String(loc.page.user_rotation),
      _t: String(Date.now()),
    });

    const beforeUrl = `/api/sessions/${state.sessionId}/files/${fileId}/pages/${pageIndex}/preview?which=before&rot=0&_t=${Date.now()}`;
    const afterUrl = `/api/sessions/${state.sessionId}/files/${fileId}/pages/${pageIndex}/preview?which=after&${paramsCommon.toString()}`;

    try {
      const [beforeResp, afterResp] = await Promise.all([
        fetch(beforeUrl),
        fetch(afterUrl),
      ]);

      if (seq !== state.modal.requestSeq) return;
      if (!beforeResp.ok || !afterResp.ok) {
        throw new Error("Could not generate preview.");
      }

      const [beforeBlob, afterBlob] = await Promise.all([
        beforeResp.blob(),
        afterResp.blob(),
      ]);
      if (seq !== state.modal.requestSeq) return;

      revokeModalUrls();
      state.modal.beforeUrl = URL.createObjectURL(beforeBlob);
      state.modal.afterUrl = URL.createObjectURL(afterBlob);

      els.compareBeforeImg.src = state.modal.beforeUrl;
      els.compareAfterImg.src = state.modal.afterUrl;

      const targetW = afterResp.headers.get("X-Target-Width-Mm");
      const targetH = afterResp.headers.get("X-Target-Height-Mm");
      if (targetW && targetH) {
        els.compareAfterDims.textContent = `${targetW} × ${targetH} mm`;
      }

      const detectedBg = afterResp.headers.get("X-Detected-Bg");
      if (
        detectedBg &&
        HEX_COLOR_RE.test(detectedBg) &&
        state.options.mode === "contain" &&
        state.options.bg_mode === "auto"
      ) {
        els.detectedBgSwatch.style.backgroundColor = detectedBg;
        els.detectedBgHex.textContent = `Edge: ${detectedBg}`;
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

  async function startConvert() {
    if (!state.sessionId || state.processing) return;
    hideAlert();

    state.processing = true;
    syncControlsUI();

    els.jobPanel.classList.remove("hidden");
    els.jobDoneActions.classList.add("hidden");
    els.jobStatusText.textContent = "Building PowerPoint...";
    els.jobPercent.textContent = "0%";
    els.jobProgressBar.style.width = "0%";
    els.jobDetailText.textContent = "";

    try {
      const { job_id: jobId } = await apiJson(
        `/api/sessions/${state.sessionId}/convert`,
        {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(state.options),
        }
      );

      pollJob(jobId);
    } catch (err) {
      state.processing = false;
      syncControlsUI();
      els.jobStatusText.textContent = "Error";
      showAlert(err.message || "Failed to start conversion.");
    }
  }

  async function triggerDownload(url, filename, jobId) {
    if (
      jobId &&
      window.pywebview &&
      window.pywebview.api &&
      typeof window.pywebview.api.save_job_output === "function"
    ) {
      try {
        const res = await window.pywebview.api.save_job_output(jobId);
        if (res && res.saved && res.path) {
          els.jobStatusText.textContent = "Saved!";
          els.jobDetailText.textContent = `Saved to: ${res.path}`;
        } else if (res && res.error) {
          showAlert(res.error);
        }
      } catch (err) {
        showAlert(err.message || "Could not save output file.");
      }
      return;
    }

    const link = document.createElement("a");
    link.href = url;
    if (filename) {
      link.download = filename;
    }
    document.body.appendChild(link);
    link.click();
    link.remove();
  }

  function pollJob(jobId) {
    if (state.pollTimer) {
      clearTimeout(state.pollTimer);
      state.pollTimer = null;
    }

    const check = async () => {
      try {
        const job = await apiJson(`/api/jobs/${jobId}`);
        els.jobPercent.textContent = `${job.percent}%`;
        els.jobProgressBar.style.width = `${job.percent}%`;

        if (job.status === "queued" || job.status === "running") {
          els.jobStatusText.textContent = "Creating slides...";
          els.jobDetailText.textContent = `${job.processed_pages} / ${job.total_pages} pages · ${job.current_file || ""}`;
          state.pollTimer = setTimeout(check, 250);
          return;
        }

        state.processing = false;
        syncControlsUI();

        if (job.status === "completed") {
          const downloadUrl = `/api/jobs/${jobId}/download`;
          const stats = job.stats || {};
          state.lastCompletedJobId = jobId;
          state.lastDownloadUrl = downloadUrl;
          state.lastDownloadName = job.download_name || null;
          els.jobStatusText.textContent = "Completed!";
          els.jobDetailText.textContent = `${stats.file_count || 1} file(s) · ${stats.converted_slides || stats.total_pages || 0} slides created`;
          els.reDownloadLink.href = downloadUrl;
          if (job.download_name) {
            els.reDownloadLink.download = job.download_name;
          }
          els.jobDoneActions.classList.remove("hidden");
          await triggerDownload(downloadUrl, job.download_name, jobId);
        } else {
          els.jobStatusText.textContent = "Conversion failed";
          showAlert(job.error || "An error occurred while converting to PowerPoint.");
        }
      } catch (err) {
        state.processing = false;
        syncControlsUI();
        els.jobStatusText.textContent = "Connection error";
        showAlert(err.message || "Could not fetch job status.");
      }
    };

    check();
  }

  function wireDropzone(el) {
    ["dragenter", "dragover"].forEach((evt) => {
      el.addEventListener(evt, (e) => {
        e.preventDefault();
        e.stopPropagation();
        el.classList.add("drag-over");
      });
    });

    ["dragleave", "drop"].forEach((evt) => {
      el.addEventListener(evt, (e) => {
        e.preventDefault();
        e.stopPropagation();
        el.classList.remove("drag-over");
      });
    });

    el.addEventListener("drop", (e) => {
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
        uploadPdfFiles(e.dataTransfer.files);
      }
    });

    el.addEventListener("click", (e) => {
      if (e.target.closest("#pick-files-btn")) return;
      els.fileInput.click();
    });

    el.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        els.fileInput.click();
      }
    });
  }

  function bindEvents() {
    wireDropzone(els.mainDropzone);
    wireDropzone(els.miniDropzone);

    els.pickFilesBtn.addEventListener("click", (e) => {
      e.stopPropagation();
      els.fileInput.click();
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
    els.reDownloadLink.addEventListener("click", (e) => {
      if (
        state.lastCompletedJobId &&
        window.pywebview &&
        window.pywebview.api &&
        typeof window.pywebview.api.save_job_output === "function"
      ) {
        e.preventDefault();
        triggerDownload(
          state.lastDownloadUrl,
          state.lastDownloadName,
          state.lastCompletedJobId
        );
      }
    });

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
  }

  bindEvents();
  syncControlsUI();
})();
