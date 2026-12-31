(() => {
  "use strict";

  const state = {
    files: [],
    baseId: null,
    compareId: null,
    mode: "aligned", // aligned | diffonly | reader
    unified: false,
    filter: "all", // all | modified | only_a | only_b | moved | media
    sbTab: "files", // files | sections
    ignoreWs: true,
    ignoreCase: false,
    showImages: true,
    consecutive: false,
    zoom: 100,
    scores: {},
    diffData: null,
    previewData: null,
    visibleDiffRows: [],
    activeDiffIdx: -1,
    expandedFolds: new Set(),
    searchMatches: [],
    searchCursor: -1,
    isDesktop: true,
  };

  const $ = (id) => document.getElementById(id);

  const els = {
    sidebar: $("sidebar"),
    sbPaneFiles: $("sbPaneFiles"),
    sbPaneSections: $("sbPaneSections"),
    tabFileCount: $("tabFileCount"),
    tabSecDiffCount: $("tabSecDiffCount"),
    fileList: $("fileList"),
    sectionList: $("sectionList"),
    fileFilter: $("fileFilter"),
    emptyState: $("emptyState"),
    compareBar: $("compareBar"),
    readerHeader: $("readerHeader"),
    viewportWrap: $("viewportWrap"),
    docViewport: $("docViewport"),
    diffGrid: $("diffGrid"),
    readerContainer: $("readerContainer"),
    readerSheet: $("readerSheet"),
    readerOutline: $("readerOutline"),
    outlineList: $("outlineList"),
    unifiedContainer: $("unifiedContainer"),
    selectA: $("selectA"),
    selectB: $("selectB"),
    metaA: $("metaA"),
    metaB: $("metaB"),
    simBadge: $("simBadge"),
    fcAll: $("fcAll"),
    fcMod: $("fcMod"),
    fcDel: $("fcDel"),
    fcIns: $("fcIns"),
    fcMov: $("fcMov"),
    fcMed: $("fcMed"),
    chipMoved: $("chipMoved"),
    filterHint: $("filterHint"),
    diffNavGroup: $("diffNavGroup"),
    diffCounter: $("diffCounter"),
    btnPrevDiff: $("btnPrevDiff"),
    btnNextDiff: $("btnNextDiff"),
    readerDocName: $("readerDocName"),
    readerDocMeta: $("readerDocMeta"),
    minimapRail: $("minimapRail"),
    minimapCanvas: $("minimapCanvas"),
    minimapThumb: $("minimapThumb"),
    menuPopover: $("menuPopover"),
    optUnified: $("optUnified"),
    optIgnoreWs: $("optIgnoreWs"),
    optIgnoreCase: $("optIgnoreCase"),
    optShowImages: $("optShowImages"),
    optConsecutive: $("optConsecutive"),
    searchInput: $("searchInput"),
    searchCount: $("searchCount"),
    zoomLabel: $("zoomLabel"),
    statusText: $("statusText"),
    dropOverlay: $("dropOverlay"),
    lightboxModal: $("lightboxModal"),
    lightboxTitle: $("lightboxTitle"),
    lightboxBody: $("lightboxBody"),
    btnAutoScroll: $("btnAutoScroll"),
    autoScrollHud: $("autoScrollHud"),
    btnAsToggle: $("btnAsToggle"),
    btnAsDir: $("btnAsDir"),
    asSpeedRange: $("asSpeedRange"),
    asSpeedLabel: $("asSpeedLabel"),
    panAnchor: $("panAnchor"),
    toast: $("toast"),
  };

  let toastTimer = null;
  function showToast(msg) {
    els.toast.textContent = msg;
    els.toast.classList.remove("hidden");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => els.toast.classList.add("hidden"), 2600);
  }

  function setStatus(msg) {
    els.statusText.textContent = msg;
  }

  async function api(url, opts = {}) {
    const res = await fetch(url, opts);
    if (!res.ok) {
      const txt = await res.text();
      throw new Error(txt || `HTTP ${res.status}`);
    }
    return res.json();
  }

  function formatStats(s) {
    if (!s) return "";
    const parts = [`${(s.words || 0).toLocaleString("vi-VN")} từ`];
    if (s.tables) parts.push(`${s.tables} bảng`);
    if (s.images) parts.push(`${s.images} ảnh`);
    else if (s.zip_media) parts.push(`⚠ ${s.zip_media} media`);
    return parts.join(" · ");
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  /* SIDEBAR TABS */
  function setSidebarTab(tab) {
    state.sbTab = tab;
    document.querySelectorAll(".sb-tab").forEach((b) => {
      b.classList.toggle("active", b.dataset.sbtab === tab);
    });
    els.sbPaneFiles.classList.toggle("hidden", tab !== "files");
    els.sbPaneSections.classList.toggle("hidden", tab !== "sections");
  }

  document.querySelectorAll(".sb-tab").forEach((b) => {
    b.addEventListener("click", () => setSidebarTab(b.dataset.sbtab));
  });

  function syncSelectionDefaults() {
    const ids = new Set(state.files.map((f) => f.id));
    if (!ids.has(state.baseId)) state.baseId = state.files[0]?.id || null;
    if (!ids.has(state.compareId)) {
      state.compareId = state.files[1]?.id || state.files[0]?.id || null;
    }
    if (state.files.length === 1 && state.mode !== "reader") {
      state.mode = "reader";
      updateModeButtons();
    } else if (state.files.length >= 2 && state.baseId === state.compareId) {
      const other = state.files.find((f) => f.id !== state.baseId);
      if (other) state.compareId = other.id;
    }
  }

  function updateModeButtons() {
    document.querySelectorAll(".mode-btn").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.mode === state.mode);
    });
    const isDiff = state.mode !== "reader";
    els.diffNavGroup.style.opacity = isDiff ? "1" : "0.35";
    els.diffNavGroup.style.pointerEvents = isDiff ? "auto" : "none";
  }

  function renderSelectDropdowns() {
    const optsHtml = state.files
      .map((f) => `<option value="${f.id}">${escapeHtml(f.name)}</option>`)
      .join("");
    els.selectA.innerHTML = optsHtml;
    els.selectB.innerHTML = optsHtml;
    if (state.baseId) els.selectA.value = state.baseId;
    if (state.compareId) els.selectB.value = state.compareId;
  }

  function getFilteredFiles() {
    const q = els.fileFilter.value.trim().toLowerCase();
    if (!q) return state.files;
    return state.files.filter((f) => f.name.toLowerCase().includes(q));
  }

  function renderSidebarFiles() {
    els.tabFileCount.textContent = String(state.files.length);
    const list = getFilteredFiles();
    if (list.length === 0) {
      els.fileList.innerHTML =
        '<div style="padding:20px 10px;text-align:center;color:var(--text-muted);font-size:12.2px;line-height:1.5;">Chưa có file Word.<br>Bấm <b>+ Mở file</b> hoặc kéo thả trực tiếp vào cửa sổ.</div>';
      return;
    }

    const frag = document.createDocumentFragment();
    for (const f of list) {
      const div = document.createElement("div");
      const isBase = f.id === state.baseId;
      const isCmp = f.id === state.compareId;
      div.className = "file-item" + (isBase ? " is-base" : "") + (isCmp ? " is-compare" : "");
      div.dataset.id = f.id;
      div.title = f.path;

      const sc = state.scores[f.id];
      let scoreHtml = "";
      if (f.error) {
        scoreHtml = '<span class="score-chip err">Lỗi</span>';
      } else if (isBase && state.files.length > 1) {
        scoreHtml = '<span class="score-chip base">Bản A</span>';
      } else if (sc && typeof sc.similarity === "number") {
        const sim = sc.similarity;
        const cls = sim >= 99.9 ? "perfect" : sim >= 80 ? "close" : "far";
        const label = sc.diff_count === 0 ? "100%" : `${sim.toFixed(1)}%`;
        scoreHtml = `<span class="score-chip ${cls}" title="${sc.diff_count} đoạn khác">${label}</span>`;
      }

      div.innerHTML = `
        <div class="fi-top">
          <div class="fi-name">${escapeHtml(f.name)}</div>
          <div class="fi-actions">
            <button class="pin-btn pin-a ${isBase ? "active" : ""}" data-act="pin-a" title="Đặt làm Bản A (bên trái)">A</button>
            <button class="pin-btn pin-b ${isCmp ? "active" : ""}" data-act="pin-b" title="Đặt làm Bản B (bên phải)">B</button>
            <button class="rm-btn" data-act="rm" title="Gỡ khỏi danh sách">×</button>
          </div>
        </div>
        <div class="fi-bottom">
          <span>${formatStats(f.stats)}</span>
          ${scoreHtml}
        </div>
      `;

      div.addEventListener("click", (e) => {
        const btn = e.target.closest("button");
        if (btn) {
          e.stopPropagation();
          if (btn.dataset.act === "pin-a") pinAsBase(f.id);
          else if (btn.dataset.act === "pin-b") selectCompareFile(f.id);
          else if (btn.dataset.act === "rm") removeFile(f.id);
          return;
        }
        selectCompareFile(f.id);
      });
      frag.appendChild(div);
    }
    els.fileList.innerHTML = "";
    els.fileList.appendChild(frag);
  }

  function renderSectionOutline() {
    const sections = state.diffData?.sections || [];
    if (sections.length === 0) {
      els.tabSecDiffCount.classList.add("hidden");
      els.sectionList.innerHTML =
        '<div style="padding:18px 10px;text-align:center;color:var(--text-muted);font-size:12px;">Chọn 2 file Word để xem mục lục so sánh theo chương/mục.</div>';
      return;
    }

    const diffSecCount = sections.filter((s) => s.diff_count > 0).length;
    els.tabSecDiffCount.textContent = String(diffSecCount);
    els.tabSecDiffCount.classList.toggle("hidden", diffSecCount === 0);

    const frag = document.createDocumentFragment();
    for (const sec of sections) {
      const btn = document.createElement("button");
      btn.className = `sec-item lvl-${Math.min(sec.level || 1, 3)}`;
      btn.title = `${sec.title}\nGiống ${sec.similarity}% · ${sec.diff_count} điểm khác`;
      let badgeCls = "ok";
      let badgeTxt = "✓";
      if (sec.side === "A") {
        badgeCls = "only-a";
        badgeTxt = "Chỉ A";
      } else if (sec.side === "B") {
        badgeCls = "only-b";
        badgeTxt = "Chỉ B";
      } else if (sec.diff_count > 0) {
        badgeCls = "diff";
        badgeTxt = `${sec.diff_count} khác`;
      }
      btn.innerHTML = `<span class="sec-title">${escapeHtml(sec.title)}</span><span class="sec-badge ${badgeCls}">${badgeTxt}</span>`;
      btn.addEventListener("click", () => {
        if (state.mode === "reader") {
          state.mode = "aligned";
          updateModeButtons();
          loadMainView().then(() => jumpToRow(sec.row));
          return;
        }
        if (state.filter !== "all") {
          setFilter("all");
        }
        jumpToRow(sec.row);
      });
      frag.appendChild(btn);
    }
    els.sectionList.innerHTML = "";
    els.sectionList.appendChild(frag);
  }

  async function pinAsBase(docId) {
    const prevBase = state.baseId;
    state.baseId = docId;
    if (state.compareId === docId && state.files.length > 1) {
      state.compareId = prevBase && prevBase !== docId ? prevBase : state.files.find((x) => x.id !== docId)?.id || docId;
    }
    renderSelectDropdowns();
    renderSidebarFiles();
    fetchBatchScores();
    await loadMainView();
  }

  async function selectCompareFile(docId) {
    if (state.consecutive && state.files.length >= 2) {
      const idx = state.files.findIndex((x) => x.id === docId);
      if (idx > 0) {
        state.baseId = state.files[idx - 1].id;
        state.compareId = docId;
      } else {
        state.baseId = docId;
        state.compareId = state.files[1].id;
      }
    } else {
      const prevCmp = state.compareId;
      state.compareId = docId;
      if (state.baseId === docId && state.files.length > 1) {
        state.baseId = prevCmp && prevCmp !== docId ? prevCmp : state.files.find((x) => x.id !== docId)?.id || docId;
        fetchBatchScores();
      }
    }
    renderSelectDropdowns();
    renderSidebarFiles();
    const el = els.fileList.querySelector(`.file-item[data-id="${docId}"]`);
    if (el) el.scrollIntoView({ block: "nearest" });
    await loadMainView();
  }

  async function removeFile(docId) {
    const data = await api("/api/remove-file", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id: docId }),
    });
    state.files = data.files || [];
    delete state.scores[docId];
    syncSelectionDefaults();
    renderSelectDropdowns();
    renderSidebarFiles();
    fetchBatchScores();
    await loadMainView();
  }

  let scoreReqSeq = 0;
  async function fetchBatchScores() {
    if (!state.baseId || state.files.length < 2) {
      state.scores = {};
      renderSidebarFiles();
      return;
    }
    const seq = ++scoreReqSeq;
    try {
      const params = new URLSearchParams({
        base: state.baseId,
        ignore_ws: state.ignoreWs ? "1" : "0",
        ignore_case: state.ignoreCase ? "1" : "0",
      });
      const res = await api(`/api/batch-scores?${params}`);
      if (seq !== scoreReqSeq) return;
      state.scores = res.scores || {};
      renderSidebarFiles();
    } catch (_) {
      // ignore transient error
    }
  }

  async function loadMainView() {
    if (state.files.length === 0) {
      els.emptyState.classList.remove("hidden");
      els.compareBar.classList.add("hidden");
      els.readerHeader.classList.add("hidden");
      els.viewportWrap.classList.add("hidden");
      els.sectionList.innerHTML = "";
      els.tabSecDiffCount.classList.add("hidden");
      updateDiffCounter();
      setStatus("Sẵn sàng — chọn file Word hoặc kéo thả vào cửa sổ");
      return;
    }

    els.emptyState.classList.add("hidden");
    els.viewportWrap.classList.remove("hidden");
    state.expandedFolds.clear();
    state.activeDiffIdx = -1;

    if (state.mode === "reader") {
      els.compareBar.classList.add("hidden");
      els.readerHeader.classList.remove("hidden");
      els.diffGrid.classList.add("hidden");
      els.unifiedContainer.classList.add("hidden");
      els.readerContainer.classList.remove("hidden");
      els.minimapRail.classList.add("hidden");
      await loadReaderView();
      return;
    }

    els.readerHeader.classList.add("hidden");
    els.compareBar.classList.remove("hidden");
    els.readerContainer.classList.add("hidden");
    els.minimapRail.classList.remove("hidden");

    if (state.unified) {
      els.diffGrid.classList.add("hidden");
      els.unifiedContainer.classList.remove("hidden");
    } else {
      els.unifiedContainer.classList.add("hidden");
      els.diffGrid.classList.remove("hidden");
    }

    await loadCompareView();
  }

  async function loadReaderView() {
    const targetId = state.compareId || state.baseId;
    if (!targetId) return;
    const data = await api(`/api/preview?id=${encodeURIComponent(targetId)}`);
    state.previewData = data;
    els.readerDocName.textContent = data.name;
    els.readerDocMeta.textContent = formatStats(data.stats);
    setStatus(`Đang đọc: ${data.name} (${formatStats(data.stats)})`);

    if (data.error) {
      els.readerSheet.innerHTML = `<div class="error-box">${escapeHtml(data.error)}</div>`;
      els.readerOutline.classList.add("hidden");
      return;
    }

    const htmlParts = [];
    for (const b of data.blocks || []) {
      const cls = [
        "reader-block",
        `kind-${b.kind}`,
        b.level ? `lvl-${b.level}` : "",
        `align-${b.align || "left"}`,
      ]
        .filter(Boolean)
        .join(" ");
      htmlParts.push(`<div class="${cls}" id="rb-${b.index}">${b.html || "&nbsp;"}</div>`);
    }
    els.readerSheet.innerHTML =
      htmlParts.join("") || '<div style="color:var(--text-muted);text-align:center;">Tài liệu trống.</div>';

    if (data.headings && data.headings.length > 0) {
      els.readerOutline.classList.remove("hidden");
      els.outlineList.innerHTML = data.headings
        .map(
          (h) =>
            `<button class="outline-item" style="padding-left:${(h.level - 1) * 10 + 6}px" data-idx="${h.index}" title="${escapeHtml(h.text)}">${escapeHtml(h.text)}</button>`
        )
        .join("");
      els.outlineList.querySelectorAll(".outline-item").forEach((btn) => {
        btn.addEventListener("click", () => {
          const target = document.getElementById(`rb-${btn.dataset.idx}`);
          if (target) target.scrollIntoView({ behavior: "smooth", block: "start" });
        });
      });
    } else {
      els.readerOutline.classList.add("hidden");
    }

    els.docViewport.scrollTop = 0;
    runSearchHighlight(false);
  }

  function isMediaRow(r) {
    return (
      r.kind === "table" ||
      r.kind === "image" ||
      r.kind_a === "table" ||
      r.kind_b === "table" ||
      r.kind_a === "image" ||
      r.kind_b === "image"
    );
  }

  function matchesFilter(r) {
    const f = state.filter;
    if (f === "all") return true;
    if (f === "modified") return r.status === "modified";
    if (f === "only_a") return r.status === "delete" || r.status === "paired_diff";
    if (f === "only_b") return r.status === "insert" || r.status === "paired_diff";
    if (f === "moved") return !!(r.moved_a_to || r.moved_b_from);
    if (f === "media") return isMediaRow(r);
    return true;
  }

  function setFilter(f) {
    state.filter = f;
    state.activeDiffIdx = -1;
    document.querySelectorAll(".fchip").forEach((c) => {
      c.classList.toggle("active", c.dataset.filter === f);
    });
    renderDiffBody();
    els.docViewport.scrollTop = 0;
    updateDiffCounter();
    requestAnimationFrame(() => {
      renderMinimap();
      updateMinimapThumb();
    });
  }

  document.querySelectorAll(".fchip").forEach((c) => {
    c.addEventListener("click", () => setFilter(c.dataset.filter));
  });

  async function loadCompareView() {
    if (!state.baseId || !state.compareId) return;
    const params = new URLSearchParams({
      a: state.baseId,
      b: state.compareId,
      ignore_ws: state.ignoreWs ? "1" : "0",
      ignore_case: state.ignoreCase ? "1" : "0",
    });
    const data = await api(`/api/compare?${params}`);
    state.diffData = data;

    els.metaA.textContent = formatStats(data.doc_a.stats);
    els.metaB.textContent = formatStats(data.doc_b.stats);
    const s = data.summary;
    els.simBadge.textContent = `Giống ${s.similarity.toFixed(1)}%`;

    const rows = data.rows || [];
    const mediaCnt = rows.filter(isMediaRow).length;
    els.fcAll.textContent = String(s.total_rows);
    els.fcMod.textContent = String(s.modified);
    els.fcDel.textContent = String(s.deleted);
    els.fcIns.textContent = String(s.inserted);
    els.fcMed.textContent = String(mediaCnt);
    if (s.moved && s.moved > 0) {
      els.fcMov.textContent = String(s.moved);
      els.chipMoved.classList.remove("hidden");
    } else {
      els.chipMoved.classList.add("hidden");
      if (state.filter === "moved") state.filter = "all";
    }

    renderSectionOutline();
    setStatus(
      `Đang so: ${data.doc_a.name} ↔ ${data.doc_b.name}  |  Giống ${s.similarity.toFixed(1)}% · ${s.diff_count} vị trí khác`
    );

    if (data.doc_a.error || data.doc_b.error) {
      const msg = [data.doc_a.error && `A: ${data.doc_a.error}`, data.doc_b.error && `B: ${data.doc_b.error}`]
        .filter(Boolean)
        .join(" | ");
      els.diffGrid.innerHTML = `<div class="error-box">${escapeHtml(msg)}</div>`;
      els.unifiedContainer.innerHTML = `<div class="error-box">${escapeHtml(msg)}</div>`;
      updateDiffCounter();
      renderMinimap();
      return;
    }

    renderDiffBody();
    els.docViewport.scrollTop = 0;
    updateDiffCounter();
    requestAnimationFrame(() => {
      renderMinimap();
      updateMinimapThumb();
      runSearchHighlight(false);
    });
  }

  function renderDiffBody() {
    const data = state.diffData;
    if (!data) return;
    const allRows = data.rows || [];
    const filtered = allRows.filter(matchesFilter);

    const visibleDiffs = filtered.filter((r) => r.status !== "equal").map((r) => r.row);
    state.visibleDiffRows = visibleDiffs;

    if (state.filter !== "all") {
      els.filterHint.textContent = `Đang lọc: ${filtered.length} / ${allRows.length} đoạn`;
    } else {
      els.filterHint.textContent = "";
    }

    if (state.unified) {
      const out = [];
      let lastSec = "";
      for (const r of filtered) {
        if (state.mode === "diffonly" && r.status === "equal") continue;
        if ((state.mode === "diffonly" || state.filter !== "all") && r.section_title && r.section_title !== lastSec) {
          out.push(`<div class="section-banner">📑 ${escapeHtml(r.section_title)}</div>`);
          lastSec = r.section_title;
        }
        const cls = `uni-row status-${r.status}`;
        const cellCls = `uni-cell kind-${r.kind} ${r.level ? "lvl-" + r.level : ""} align-${r.align_b || r.align_a || "left"}`;
        out.push(`<div class="${cls}" data-row="${r.row}"><div class="${cellCls}">${r.html_unified || "&nbsp;"}</div></div>`);
      }
      els.unifiedContainer.innerHTML =
        out.join("") || '<div class="identical-banner">Không có mục nào khớp bộ lọc hiện tại.</div>';
      return;
    }

    if (filtered.length === 0) {
      els.diffGrid.innerHTML = '<div class="identical-banner">Không có đoạn nào thuộc nhóm lọc này.</div>';
      return;
    }

    if (state.mode === "diffonly" && visibleDiffs.length === 0) {
      els.diffGrid.innerHTML =
        '<div class="identical-banner">✓ Hai tài liệu giống hệt nhau 100% trong phạm vi đang chọn!</div>';
      return;
    }

    const parts = [];
    const showSecBanners = state.mode === "diffonly" || state.filter !== "all";
    let lastSection = "";

    let i = 0;
    while (i < filtered.length) {
      const r = filtered[i];
      if (state.mode === "diffonly" && state.filter === "all" && r.status === "equal") {
        let j = i;
        while (j < filtered.length && filtered[j].status === "equal") j++;
        const count = j - i;
        const foldKey = `${filtered[i].row}-${filtered[j - 1].row}`;
        if (count >= 2 && !state.expandedFolds.has(foldKey)) {
          parts.push(
            `<div class="fold-bar" data-fold="${foldKey}">⋯ ${count} đoạn giống nhau (bấm để mở rộng) ⋯</div>`
          );
          i = j;
          continue;
        }
        for (let k = i; k < j; k++) {
          parts.push(renderAlignedRowHtml(filtered[k]));
        }
        i = j;
        continue;
      }

      if (showSecBanners && r.section_title && r.section_title !== lastSection) {
        parts.push(`<div class="section-banner">📑 ${escapeHtml(r.section_title)}</div>`);
        lastSection = r.section_title;
      }
      parts.push(renderAlignedRowHtml(r));
      i++;
    }

    els.diffGrid.innerHTML = parts.join("");

    els.diffGrid.querySelectorAll(".fold-bar").forEach((bar) => {
      bar.addEventListener("click", () => {
        state.expandedFolds.add(bar.dataset.fold);
        renderDiffBody();
        renderMinimap();
      });
    });

    els.diffGrid.querySelectorAll(".moved-chip").forEach((chip) => {
      chip.addEventListener("click", (e) => {
        e.stopPropagation();
        jumpToRow(Number(chip.dataset.jumpRow));
      });
    });

    els.diffGrid.querySelectorAll(".diff-row").forEach((el) => {
      el.addEventListener("click", () => {
        const rIdx = Number(el.dataset.row);
        const pos = state.visibleDiffRows.indexOf(rIdx);
        if (pos !== -1) {
          state.activeDiffIdx = pos;
          highlightActiveDiffRow(false);
        }
      });
    });
  }

  function renderAlignedRowHtml(r) {
    const st = r.status;
    let badge = "";
    if (st === "modified") badge = `<span class="mid-badge mod">~${Math.round(r.sim)}%</span>`;
    else if (st === "paired_diff") badge = '<span class="mid-badge pair">A ≠ B</span>';
    else if (st === "delete") badge = '<span class="mid-badge del">Chỉ A</span>';
    else if (st === "insert") badge = '<span class="mid-badge ins">Chỉ B</span>';

    const idxLine =
      r.idx_a != null && r.idx_b != null
        ? `#${r.idx_a}/${r.idx_b}`
        : r.idx_a != null
        ? `A#${r.idx_a}`
        : r.idx_b != null
        ? `B#${r.idx_b}`
        : "";

    const clsA = st === "insert" ? "status-gap" : st === "paired_diff" ? "status-delete" : `status-${st}`;
    const clsB = st === "delete" ? "status-gap" : st === "paired_diff" ? "status-insert" : `status-${st}`;
    const kindA = r.kind_a || r.kind;
    const kindB = r.kind_b || r.kind;
    const lvlA = r.level_a ?? r.level;
    const lvlB = r.level_b ?? r.level;
    const kindClsA = `kind-${kindA} ${lvlA ? "lvl-" + lvlA : ""}`;
    const kindClsB = `kind-${kindB} ${lvlB ? "lvl-" + lvlB : ""}`;

    const movAChip = r.moved_a_to
      ? `<div><button class="moved-chip" data-jump-row="${r.moved_a_to.row}">⇄ Dời sang đoạn #${r.moved_a_to.idx} ở B</button></div>`
      : "";
    const movBChip = r.moved_b_from
      ? `<div><button class="moved-chip" data-jump-row="${r.moved_b_from.row}">⇄ Dời từ đoạn #${r.moved_b_from.idx} ở A</button></div>`
      : "";

    const contentA = st === "insert" ? '<span class="gap-marker">—</span>' : `${movAChip}${r.html_a || "&nbsp;"}`;
    const contentB = st === "delete" ? '<span class="gap-marker">—</span>' : `${movBChip}${r.html_b || "&nbsp;"}`;

    return (
      `<div class="diff-row status-${st}" data-row="${r.row}">` +
      `<div class="diff-cell ${clsA} ${r.moved_a_to ? "is-moved" : ""} ${kindClsA} align-${r.align_a || "left"}">${contentA}</div>` +
      `<div class="row-mid">${badge}<span class="mid-idx">${idxLine}</span></div>` +
      `<div class="diff-cell ${clsB} ${r.moved_b_from ? "is-moved" : ""} ${kindClsB} align-${r.align_b || "left"}">${contentB}</div>` +
      `</div>`
    );
  }

  function jumpToRow(rowNum) {
    const container = state.unified ? els.unifiedContainer : els.diffGrid;
    let el = container.querySelector(`[data-row="${rowNum}"]`);
    if (!el && state.mode === "diffonly") {
      els.diffGrid.querySelectorAll(".fold-bar").forEach((b) => state.expandedFolds.add(b.dataset.fold));
      renderDiffBody();
      el = container.querySelector(`[data-row="${rowNum}"]`);
    }
    if (el) {
      document.querySelectorAll(".active-diff").forEach((x) => x.classList.remove("active-diff"));
      el.classList.add("active-diff");
      el.scrollIntoView({ behavior: "smooth", block: "center" });
    }
  }

  function updateDiffCounter() {
    const list = state.visibleDiffRows || [];
    const total = list.length;
    const cur = state.activeDiffIdx >= 0 && state.activeDiffIdx < total ? state.activeDiffIdx + 1 : 0;
    els.diffCounter.textContent = `${cur} / ${total}`;
    els.btnPrevDiff.disabled = total === 0;
    els.btnNextDiff.disabled = total === 0;
  }

  function highlightActiveDiffRow(scroll = true) {
    document.querySelectorAll(".active-diff").forEach((el) => el.classList.remove("active-diff"));
    const list = state.visibleDiffRows || [];
    updateDiffCounter();
    if (state.activeDiffIdx < 0 || state.activeDiffIdx >= list.length) return;
    const rowNum = list[state.activeDiffIdx];
    const container = state.unified ? els.unifiedContainer : els.diffGrid;
    const el = container.querySelector(`[data-row="${rowNum}"]`);
    if (el) {
      el.classList.add("active-diff");
      if (scroll) el.scrollIntoView({ behavior: "smooth", block: "center" });
    }
  }

  function jumpDiff(delta) {
    const list = state.visibleDiffRows || [];
    if (list.length === 0) return;
    if (state.activeDiffIdx < 0) state.activeDiffIdx = delta > 0 ? 0 : list.length - 1;
    else state.activeDiffIdx = (state.activeDiffIdx + delta + list.length) % list.length;
    highlightActiveDiffRow(true);
  }

  /* IMAGE LIGHTBOX ZOOM */
  function openLightbox(clickedImg) {
    const rowEl = clickedImg.closest(".diff-row");
    els.lightboxBody.innerHTML = "";
    if (rowEl) {
      const cells = rowEl.querySelectorAll(".diff-cell");
      const imgA = cells[0]?.querySelector("img.inline-img");
      const imgB = cells[1]?.querySelector("img.inline-img");
      els.lightboxTitle.textContent =
        imgA && imgB ? "Đối chiếu ảnh phóng to (Bản A ↔ Bản B)" : "Xem ảnh phóng to";
      if (imgA) {
        els.lightboxBody.innerHTML += `<div class="lb-card"><div class="lb-label">Bản A · ${escapeHtml(state.diffData?.doc_a?.name || "")}</div><img src="${imgA.src}" alt=""></div>`;
      }
      if (imgB) {
        els.lightboxBody.innerHTML += `<div class="lb-card"><div class="lb-label">Bản B · ${escapeHtml(state.diffData?.doc_b?.name || "")}</div><img src="${imgB.src}" alt=""></div>`;
      }
    } else {
      els.lightboxTitle.textContent = "Xem ảnh phóng to";
      els.lightboxBody.innerHTML = `<div class="lb-card"><img src="${clickedImg.src}" alt=""></div>`;
    }
    els.lightboxModal.classList.remove("hidden");
  }

  els.docViewport.addEventListener("click", (e) => {
    const img = e.target.closest("img.inline-img");
    if (img) openLightbox(img);
  });
  $("btnCloseLightbox").addEventListener("click", () => els.lightboxModal.classList.add("hidden"));
  els.lightboxModal.addEventListener("click", (e) => {
    if (e.target === els.lightboxModal) els.lightboxModal.classList.add("hidden");
  });

  /* MINIMAP */
  function renderMinimap() {
    if (state.mode === "reader" || !state.diffData) return;
    const canvas = els.minimapCanvas;
    const rect = els.minimapRail.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) return;
    const dpr = window.devicePixelRatio || 1;
    canvas.width = Math.round(rect.width * dpr);
    canvas.height = Math.round(rect.height * dpr);
    const ctx = canvas.getContext("2d");
    ctx.scale(dpr, dpr);
    ctx.clearRect(0, 0, rect.width, rect.height);

    const rows = (state.diffData.rows || []).filter(matchesFilter);
    const total = rows.length || 1;
    const tickH = Math.max(2.5, rect.height / total);

    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const st = r.status;
      if (st === "equal") continue;
      const y = (i / total) * rect.height;
      if (r.moved_a_to || r.moved_b_from) {
        ctx.fillStyle = "#8b5cf6";
        ctx.fillRect(2, y, rect.width - 4, tickH);
      } else if (st === "paired_diff") {
        const half = (rect.width - 4) / 2;
        ctx.fillStyle = "#f87171";
        ctx.fillRect(2, y, half, tickH);
        ctx.fillStyle = "#34d399";
        ctx.fillRect(2 + half, y, half, tickH);
      } else if (st === "delete") {
        ctx.fillStyle = "#f87171";
        ctx.fillRect(2, y, rect.width - 4, tickH);
      } else if (st === "insert") {
        ctx.fillStyle = "#34d399";
        ctx.fillRect(2, y, rect.width - 4, tickH);
      } else {
        ctx.fillStyle = "#f59e0b";
        ctx.fillRect(2, y, rect.width - 4, tickH);
      }
    }
  }

  function updateMinimapThumb() {
    const vp = els.docViewport;
    const railH = els.minimapRail.clientHeight;
    if (!railH || vp.scrollHeight <= 0) return;
    const ratio = vp.clientHeight / vp.scrollHeight;
    const thumbH = Math.max(22, Math.min(railH, ratio * railH));
    const maxScroll = Math.max(1, vp.scrollHeight - vp.clientHeight);
    const top = (vp.scrollTop / maxScroll) * (railH - thumbH);
    els.minimapThumb.style.height = `${thumbH}px`;
    els.minimapThumb.style.top = `${top}px`;
  }

  function scrubMinimap(clientY) {
    const rect = els.minimapRail.getBoundingClientRect();
    const frac = Math.max(0, Math.min(1, (clientY - rect.top) / rect.height));
    const vp = els.docViewport;
    vp.scrollTop = frac * (vp.scrollHeight - vp.clientHeight);
  }

  /* IN-DOCUMENT SEARCH */
  function clearSearchHighlights() {
    document.querySelectorAll("span.search-hit").forEach((sp) => {
      sp.replaceWith(document.createTextNode(sp.textContent));
    });
    state.searchMatches = [];
    state.searchCursor = -1;
    els.searchCount.textContent = "";
  }

  function runSearchHighlight(jumpToFirst = true) {
    clearSearchHighlights();
    const q = els.searchInput.value.trim();
    if (!q) return;
    const root =
      state.mode === "reader"
        ? els.readerSheet
        : state.unified
        ? els.unifiedContainer
        : els.diffGrid;
    const qLower = q.toLowerCase();
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
    const nodes = [];
    let n;
    while ((n = walker.nextNode())) {
      if (n.nodeValue && n.nodeValue.toLowerCase().includes(qLower)) nodes.push(n);
    }
    const hits = [];
    for (const tn of nodes) {
      const text = tn.nodeValue;
      const lower = text.toLowerCase();
      let start = 0;
      let idx;
      const frag = document.createDocumentFragment();
      while ((idx = lower.indexOf(qLower, start)) !== -1) {
        if (idx > start) frag.appendChild(document.createTextNode(text.slice(start, idx)));
        const span = document.createElement("span");
        span.className = "search-hit";
        span.textContent = text.slice(idx, idx + q.length);
        frag.appendChild(span);
        hits.push(span);
        start = idx + q.length;
      }
      if (start < text.length) frag.appendChild(document.createTextNode(text.slice(start)));
      tn.parentNode.replaceChild(frag, tn);
    }
    state.searchMatches = hits;
    if (hits.length > 0 && jumpToFirst) {
      state.searchCursor = 0;
      focusSearchHit();
    } else {
      els.searchCount.textContent = hits.length ? `0/${hits.length}` : "0";
    }
  }

  function focusSearchHit() {
    state.searchMatches.forEach((el) => el.classList.remove("current"));
    const total = state.searchMatches.length;
    if (!total) {
      els.searchCount.textContent = "0";
      return;
    }
    const cur = state.searchMatches[state.searchCursor];
    cur.classList.add("current");
    cur.scrollIntoView({ behavior: "smooth", block: "center" });
    els.searchCount.textContent = `${state.searchCursor + 1}/${total}`;
  }

  function stepSearch(delta) {
    const total = state.searchMatches.length;
    if (!total) return;
    state.searchCursor = (state.searchCursor + delta + total) % total;
    focusSearchHit();
  }

  /* FILE OPERATIONS */
  async function syncFileList(autoSelectNew = false) {
    const prevCount = state.files.length;
    const data = await api("/api/files");
    state.files = data.files || [];
    syncSelectionDefaults();
    if (autoSelectNew && state.files.length >= 2 && prevCount < 2) {
      state.mode = "aligned";
      updateModeButtons();
    }
    renderSelectDropdowns();
    renderSidebarFiles();
    fetchBatchScores();
    await loadMainView();
  }

  async function pickFiles() {
    try {
      const res = await api("/api/pick-files", { method: "POST" });
      if (res.added && res.added.length) {
        showToast(`Đã nạp ${res.added.length} file Word`);
        await syncFileList(true);
      }
    } catch (e) {
      showToast(`Lỗi chọn file: ${e.message}`);
    }
  }

  async function pickFolder() {
    try {
      const res = await api("/api/pick-folder", { method: "POST" });
      if (res.added && res.added.length) {
        showToast(`Đã quét ${res.added.length} file Word`);
        await syncFileList(true);
      } else if (res.folder) {
        showToast("Không thấy file .docx nào trong thư mục");
      }
    } catch (e) {
      showToast(`Lỗi chọn thư mục: ${e.message}`);
    }
  }

  async function refreshFromDisk() {
    await api("/api/refresh", { method: "POST" });
    await syncFileList(false);
    showToast("Đã đọc lại file từ ổ đĩa");
  }

  async function openExternal(docId, mode) {
    if (!docId) return;
    try {
      await api("/api/open-external", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ id: docId, mode }),
      });
    } catch (e) {
      showToast(`Không mở được: ${e.message}`);
    }
  }

  async function exportHtmlReport() {
    els.menuPopover.classList.add("hidden");
    if (!state.baseId || !state.compareId) {
      showToast("Cần chọn 2 file để xuất báo cáo");
      return;
    }
    try {
      const res = await api("/api/export-html", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          a: state.baseId,
          b: state.compareId,
          ignore_ws: state.ignoreWs,
          ignore_case: state.ignoreCase,
        }),
      });
      if (res.saved) showToast(`Đã lưu báo cáo: ${res.saved}`);
    } catch (e) {
      const params = new URLSearchParams({
        a: state.baseId,
        b: state.compareId,
        ignore_ws: state.ignoreWs ? "1" : "0",
        ignore_case: state.ignoreCase ? "1" : "0",
      });
      window.location.href = `/api/export-html-download?${params}`;
    }
  }

  function stepFile(delta) {
    const list = getFilteredFiles();
    if (list.length === 0) return;
    const curId = state.compareId || state.baseId;
    const idx = list.findIndex((f) => f.id === curId);
    const nextIdx = idx < 0 ? 0 : (idx + delta + list.length) % list.length;
    selectCompareFile(list[nextIdx].id);
  }

  function setZoom(val) {
    state.zoom = Math.max(80, Math.min(150, val));
    els.zoomLabel.textContent = `${state.zoom}%`;
    document.documentElement.style.setProperty("--doc-font-size", `${(15 * state.zoom) / 100}px`);
    requestAnimationFrame(() => updateMinimapThumb());
  }

  /* EVENT WIRING */
  $("btnPickFiles").addEventListener("click", pickFiles);
  $("btnPickFolder").addEventListener("click", pickFolder);
  $("btnEmptyPickFiles").addEventListener("click", pickFiles);
  $("btnEmptyPickFolder").addEventListener("click", pickFolder);

  $("btnClearFiles").addEventListener("click", async () => {
    await api("/api/clear-files", { method: "POST" });
    state.files = [];
    state.scores = {};
    state.baseId = null;
    state.compareId = null;
    state.diffData = null;
    renderSelectDropdowns();
    renderSidebarFiles();
    await loadMainView();
  });

  $("btnToggleSidebar").addEventListener("click", () => {
    els.sidebar.classList.toggle("collapsed");
    requestAnimationFrame(() => renderMinimap());
  });

  $("btnRefresh").addEventListener("click", refreshFromDisk);
  $("btnExport").addEventListener("click", exportHtmlReport);

  $("btnTheme").addEventListener("click", () => {
    const cur = document.documentElement.getAttribute("data-theme") || "light";
    const next = cur === "light" ? "dark" : "light";
    document.documentElement.setAttribute("data-theme", next);
    localStorage.setItem("worddiff_theme", next);
  });

  if (localStorage.getItem("worddiff_theme") === "dark") {
    document.documentElement.setAttribute("data-theme", "dark");
  }

  document.querySelectorAll(".mode-btn").forEach((btn) => {
    btn.addEventListener("click", async () => {
      state.mode = btn.dataset.mode;
      updateModeButtons();
      await loadMainView();
    });
  });

  els.btnPrevDiff.addEventListener("click", () => jumpDiff(-1));
  els.btnNextDiff.addEventListener("click", () => jumpDiff(1));

  els.selectA.addEventListener("change", () => pinAsBase(els.selectA.value));
  els.selectB.addEventListener("change", () => selectCompareFile(els.selectB.value));

  $("btnSwap").addEventListener("click", async () => {
    const tmp = state.baseId;
    state.baseId = state.compareId;
    state.compareId = tmp;
    renderSelectDropdowns();
    renderSidebarFiles();
    fetchBatchScores();
    await loadMainView();
  });

  $("btnOpenWordA").addEventListener("click", () => openExternal(state.baseId, "word"));
  $("btnOpenDirA").addEventListener("click", () => openExternal(state.baseId, "folder"));
  $("btnOpenWordB").addEventListener("click", () => openExternal(state.compareId, "word"));
  $("btnOpenDirB").addEventListener("click", () => openExternal(state.compareId, "folder"));
  $("btnOpenWordReader").addEventListener("click", () => openExternal(state.compareId || state.baseId, "word"));
  $("btnOpenDirReader").addEventListener("click", () => openExternal(state.compareId || state.baseId, "folder"));
  $("btnPrevFile").addEventListener("click", () => stepFile(-1));
  $("btnNextFile").addEventListener("click", () => stepFile(1));

  els.fileFilter.addEventListener("input", renderSidebarFiles);

  $("btnZoomOut").addEventListener("click", () => setZoom(state.zoom - 10));
  $("btnZoomIn").addEventListener("click", () => setZoom(state.zoom + 10));

  $("btnMenu").addEventListener("click", (e) => {
    e.stopPropagation();
    els.menuPopover.classList.toggle("hidden");
  });
  document.addEventListener("click", (e) => {
    if (!els.menuPopover.contains(e.target) && e.target !== $("btnMenu")) {
      els.menuPopover.classList.add("hidden");
    }
  });

  els.optUnified.addEventListener("change", async () => {
    state.unified = els.optUnified.checked;
    await loadMainView();
  });
  els.optIgnoreWs.addEventListener("change", async () => {
    state.ignoreWs = els.optIgnoreWs.checked;
    fetchBatchScores();
    await loadMainView();
  });
  els.optIgnoreCase.addEventListener("change", async () => {
    state.ignoreCase = els.optIgnoreCase.checked;
    fetchBatchScores();
    await loadMainView();
  });
  els.optShowImages.addEventListener("change", () => {
    state.showImages = els.optShowImages.checked;
    document.body.classList.toggle("hide-images", !state.showImages);
  });
  els.optConsecutive.addEventListener("change", () => {
    state.consecutive = els.optConsecutive.checked;
    showToast(state.consecutive ? "Đã bật: So kế tiếp" : "Đã bật: Ghim Bản gốc A");
  });

  let searchDebounce = null;
  els.searchInput.addEventListener("input", () => {
    clearTimeout(searchDebounce);
    searchDebounce = setTimeout(() => runSearchHighlight(true), 160);
  });
  els.searchInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      stepSearch(e.shiftKey ? -1 : 1);
    } else if (e.key === "Escape") {
      els.searchInput.value = "";
      clearSearchHighlights();
      els.searchInput.blur();
    }
  });
  $("btnSearchPrev").addEventListener("click", () => stepSearch(-1));
  $("btnSearchNext").addEventListener("click", () => stepSearch(1));

  els.docViewport.addEventListener("scroll", updateMinimapThumb, { passive: true });
  window.addEventListener("resize", () => {
    renderMinimap();
    updateMinimapThumb();
  });

  let draggingMinimap = false;
  els.minimapRail.addEventListener("mousedown", (e) => {
    draggingMinimap = true;
    scrubMinimap(e.clientY);
  });
  window.addEventListener("mousemove", (e) => {
    if (draggingMinimap) scrubMinimap(e.clientY);
  });
  window.addEventListener("mouseup", () => {
    draggingMinimap = false;
  });

  /* SMOOTH HANDS-FREE AUTO-SCROLL + MIDDLE-CLICK SCROLL-WHEEL PAN */
  const autoScroll = {
    open: false,
    running: false,
    dir: 1, // 1 = down, -1 = up
    speedPx: 110, // pixels per second
    rafId: 0,
    lastTs: 0,
    fracCarry: 0,
    wheelHoldUntil: 0, // yields smoothly while user wheels, then resumes without stopping!
  };

  function updateAutoScrollUi() {
    els.btnAutoScroll.classList.toggle("running", autoScroll.running);
    els.btnAutoScroll.textContent = autoScroll.running ? "⏸ Đang lướt" : "▶ Tự lướt";
    els.autoScrollHud.classList.toggle("hidden", !autoScroll.open);
    els.btnAsToggle.textContent = autoScroll.running ? "⏸ Dừng" : "▶ Tiếp tục";
    els.btnAsDir.textContent = autoScroll.dir > 0 ? "↓ Xuống" : "↑ Lên";
    els.asSpeedRange.value = String(autoScroll.speedPx);
    els.asSpeedLabel.textContent = `${(autoScroll.speedPx / 110).toFixed(1)}×`;
  }

  function autoScrollTick(ts) {
    if (!autoScroll.running) return;
    if (ts < autoScroll.wheelHoldUntil) {
      // Yield immediately to user's mouse wheel, keep running, resume smoothly once wheel settles
      autoScroll.lastTs = ts;
      autoScroll.fracCarry = 0;
      autoScroll.rafId = requestAnimationFrame(autoScrollTick);
      return;
    }
    if (!autoScroll.lastTs) autoScroll.lastTs = ts;
    const dt = Math.min(0.08, (ts - autoScroll.lastTs) / 1000);
    autoScroll.lastTs = ts;

    const vp = els.docViewport;
    const delta = autoScroll.dir * autoScroll.speedPx * dt + autoScroll.fracCarry;
    const intStep = delta >= 0 ? Math.floor(delta) : Math.ceil(delta);
    autoScroll.fracCarry = delta - intStep;
    if (intStep !== 0) {
      vp.scrollTop += intStep;
    }

    const atBottom = autoScroll.dir > 0 && vp.scrollTop + vp.clientHeight >= vp.scrollHeight - 1;
    const atTop = autoScroll.dir < 0 && vp.scrollTop <= 0;
    if (atBottom || atTop) {
      autoScroll.running = false;
      updateAutoScrollUi();
      showToast(atBottom ? "Đã lướt đến cuối tài liệu" : "Đã lướt về đầu tài liệu");
      return;
    }
    autoScroll.rafId = requestAnimationFrame(autoScrollTick);
  }

  function startAutoScroll() {
    if (state.files.length === 0) return;
    stopMiddlePan();
    autoScroll.open = true;
    autoScroll.running = true;
    autoScroll.lastTs = 0;
    autoScroll.fracCarry = 0;
    autoScroll.wheelHoldUntil = 0;
    updateAutoScrollUi();
    cancelAnimationFrame(autoScroll.rafId);
    autoScroll.rafId = requestAnimationFrame(autoScrollTick);
  }

  function pauseAutoScroll(hideHud = false) {
    autoScroll.running = false;
    cancelAnimationFrame(autoScroll.rafId);
    if (hideHud) autoScroll.open = false;
    updateAutoScrollUi();
  }

  function toggleAutoScroll() {
    if (autoScroll.running) pauseAutoScroll(false);
    else startAutoScroll();
  }

  els.btnAutoScroll.addEventListener("click", () => {
    if (autoScroll.open && autoScroll.running) pauseAutoScroll(false);
    else startAutoScroll();
  });
  els.btnAsToggle.addEventListener("click", toggleAutoScroll);
  els.btnAsDir.addEventListener("click", () => {
    autoScroll.dir = -autoScroll.dir;
    updateAutoScrollUi();
  });
  els.asSpeedRange.addEventListener("input", () => {
    autoScroll.speedPx = Number(els.asSpeedRange.value);
    updateAutoScrollUi();
  });
  $("btnAsSlower").addEventListener("click", () => {
    autoScroll.speedPx = Math.max(15, autoScroll.speedPx - 30);
    updateAutoScrollUi();
  });
  $("btnAsFaster").addEventListener("click", () => {
    autoScroll.speedPx = Math.min(600, autoScroll.speedPx + 45);
    updateAutoScrollUi();
  });
  $("btnAsClose").addEventListener("click", () => pauseAutoScroll(true));

  // Mouse wheel takes instant priority while spinning, WITHOUT stopping auto-scroll!
  els.docViewport.addEventListener(
    "wheel",
    () => {
      if (autoScroll.running) {
        autoScroll.wheelHoldUntil = performance.now() + 220;
        autoScroll.fracCarry = 0;
      }
    },
    { passive: true }
  );

  let suppressCtxMenu = false;

  // Right-click stops auto-scroll cleanly (without popping up browser menu; normal right-click copy works when stopped)
  window.addEventListener("contextmenu", (e) => {
    if (suppressCtxMenu || autoScroll.running || pan.active) {
      e.preventDefault();
      suppressCtxMenu = false;
      if (autoScroll.running) pauseAutoScroll(false);
      if (pan.active) stopMiddlePan();
    }
  });

  // Middle-click (con lăn chuột giữa) anchor auto-panning
  const pan = { active: false, originY: 0, curY: 0, rafId: 0, lastTs: 0, carry: 0 };

  function panTick(ts) {
    if (!pan.active) return;
    if (!pan.lastTs) pan.lastTs = ts;
    const dt = Math.min(0.08, (ts - pan.lastTs) / 1000);
    pan.lastTs = ts;
    const dy = pan.curY - pan.originY;
    const dead = 14;
    if (Math.abs(dy) > dead) {
      const sign = dy > 0 ? 1 : -1;
      const mag = Math.abs(dy) - dead;
      const pxPerSec = Math.min(2600, mag * 6.5 + (mag * mag) * 0.055);
      const delta = sign * pxPerSec * dt + pan.carry;
      const step = delta >= 0 ? Math.floor(delta) : Math.ceil(delta);
      pan.carry = delta - step;
      if (step !== 0) els.docViewport.scrollTop += step;
    }
    pan.rafId = requestAnimationFrame(panTick);
  }

  function stopMiddlePan() {
    if (!pan.active) return;
    pan.active = false;
    cancelAnimationFrame(pan.rafId);
    els.panAnchor.classList.add("hidden");
    document.body.classList.remove("pan-scrolling");
  }

  els.docViewport.addEventListener("mousedown", (e) => {
    if (e.button === 1) {
      e.preventDefault();
      if (pan.active) {
        stopMiddlePan();
        return;
      }
      pauseAutoScroll(false);
      pan.active = true;
      pan.originY = e.clientY;
      pan.curY = e.clientY;
      pan.lastTs = 0;
      pan.carry = 0;
      els.panAnchor.style.left = `${e.clientX}px`;
      els.panAnchor.style.top = `${e.clientY}px`;
      els.panAnchor.classList.remove("hidden");
      document.body.classList.add("pan-scrolling");
      pan.rafId = requestAnimationFrame(panTick);
    } else if (pan.active) {
      if (e.button === 2) suppressCtxMenu = true;
      stopMiddlePan();
    }
  });
  window.addEventListener("mousemove", (e) => {
    if (pan.active) pan.curY = e.clientY;
  });
  window.addEventListener("auxclick", (e) => {
    if (e.button === 1) e.preventDefault();
  });

  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") {
      if (pan.active) {
        stopMiddlePan();
        return;
      }
      if (!els.lightboxModal.classList.contains("hidden")) {
        els.lightboxModal.classList.add("hidden");
        return;
      }
      if (autoScroll.open) {
        pauseAutoScroll(true);
        return;
      }
    }
    const tag = (e.target && e.target.tagName) || "";
    const inInput = tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT";

    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "f") {
      e.preventDefault();
      els.searchInput.focus();
      els.searchInput.select();
      return;
    }
    if (e.key === "F5") {
      e.preventDefault();
      refreshFromDisk();
      return;
    }
    if (inInput) return;

    if (e.code === "Space") {
      e.preventDefault();
      toggleAutoScroll();
      return;
    }
    if (e.altKey && e.key === "ArrowDown") {
      e.preventDefault();
      jumpDiff(1);
    } else if (e.altKey && e.key === "ArrowUp") {
      e.preventDefault();
      jumpDiff(-1);
    } else if (e.key === "ArrowDown") {
      e.preventDefault();
      stepFile(1);
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      stepFile(-1);
    } else if (e.key.toLowerCase() === "j") {
      e.preventDefault();
      jumpDiff(1);
    } else if (e.key.toLowerCase() === "k") {
      e.preventDefault();
      jumpDiff(-1);
    }
  });

  // Native Qt drag-and-drop hook (if launched with --qt)
  window.onNativeDropComplete = async () => {
    els.dropOverlay.classList.add("hidden");
    await syncFileList(true);
    showToast("Đã nhận file Word kéo thả!");
  };

  // HTML5 Drag & Drop (works in portable Edge/Chrome App mode & browser)
  let dragDepth = 0;
  window.addEventListener("dragenter", (e) => {
    e.preventDefault();
    dragDepth++;
    els.dropOverlay.classList.remove("hidden");
  });
  window.addEventListener("dragover", (e) => e.preventDefault());
  window.addEventListener("dragleave", () => {
    dragDepth = Math.max(0, dragDepth - 1);
    if (dragDepth === 0) els.dropOverlay.classList.add("hidden");
  });
  window.addEventListener("drop", async (e) => {
    e.preventDefault();
    dragDepth = 0;
    els.dropOverlay.classList.add("hidden");
    const files = Array.from(e.dataTransfer?.files || []).filter((f) => /\.(docx|docm)$/i.test(f.name));
    if (!files.length) return;
    let okCount = 0;
    for (const f of files) {
      const buf = await f.arrayBuffer();
      const res = await fetch("/api/upload", {
        method: "POST",
        headers: { "X-File-Name": encodeURIComponent(f.name) },
        body: buf,
      });
      if (res.ok) okCount++;
    }
    if (okCount > 0) {
      showToast(`Đã nạp ${okCount} file Word`);
      await syncFileList(true);
    }
  });

  // Heartbeat + clean auto-shutdown for portable WordDiff.exe
  setInterval(() => {
    fetch("/api/ping", { method: "POST", keepalive: true }).catch(() => {});
  }, 3000);
  window.addEventListener("beforeunload", () => {
    try {
      navigator.sendBeacon("/api/bye");
    } catch (_) {}
  });

  // Bootstrap
  (async () => {
    try {
      const health = await api("/api/health");
      state.isDesktop = !!health.desktop;
    } catch (_) {
      state.isDesktop = false;
    }
    updateModeButtons();
    await syncFileList(false);
  })();
})();
